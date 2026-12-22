#!/usr/bin/env python3
"""Offline nutrition, top-level ingredient, sub-ingredient, and allergen builder for Jodie's Bakery.

Contract:
- Bake_Recipes:
    * Column A (index 0): Ingredient name (sole source of display Ingredients) + metadata rows.
    * Columns D onward (index 3+): Dynamic recipe columns (ignores non-product trailing columns).
    * Numeric cell > 0 includes that row's Column A ingredient at that gram weight.
- Raw_Ingredients:
    * Column A (index 0): Ingredient lookup key (cross-referenced to Bake_Recipes Col A).
    * Column M (index 12): Sub-ingredients (comma-separated, deduplicated into Sub_Ingredients only).
    * Columns N–U (indices 13–20): Per-100g nutritional data (header-matched with fixed-index fallback).
    * Column V (index 21): Allergens (header-matched with fixed-index fallback).
"""

from __future__ import annotations

import argparse
import csv
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

BASE_DIR = Path("/home/leaandjodie/workspace/jodies-bakery")
DATA_DIR = BASE_DIR / "data"

NON_FOOD_KEYS = {
    "electricity",
    "gas",
    "labour",
    "labor",
    "packaging",
    "water_rate",
    "total",
    "subtotal",
    "batch yield",
    "active time",
    "packaging cost",
    "unit weight",
}

IGNORED_RECIPE_HEADERS = {
    "ingredients",
    "sub ingredients",
    "sub-ingredients",
    "notes",
    "allergens",
    "total",
    "subtotal",
}

PRODUCT_ALIASES = {
    "brownies (blackbean & chickpea)": "brownies (black bean and chickpea)",
    "brownies (blackbean and chickpea)": "brownies (black bean and chickpea)",
}

ALLERGEN_LABELS = {
    "gluten_wheat": "Cereals containing gluten (wheat)",
    "gluten_rye": "Cereals containing gluten (rye)",
    "gluten_barley": "Cereals containing gluten (barley)",
    "gluten_oats": "Cereals containing gluten (oats)",
    "crustaceans": "Crustaceans",
    "eggs": "Eggs",
    "fish": "Fish",
    "peanuts": "Peanuts",
    "soybeans": "Soybeans",
    "milk": "Milk",
    "tree_nuts": "Tree nuts",
    "celery": "Celery",
    "mustard": "Mustard",
    "sesame": "Sesame",
    "sulphites": "Sulphites",
    "lupin": "Lupin",
    "molluscs": "Molluscs",
}

ALLERGEN_ALIASES = {
    "wheat": "gluten_wheat",
    "gluten": "gluten_wheat",
    "rye": "gluten_rye",
    "barley": "gluten_barley",
    "oat": "gluten_oats",
    "oats": "gluten_oats",
    "gulten_oats": "gluten_oats",
    "egg": "eggs",
    "soya": "soybeans",
    "soy": "soybeans",
    "soybean": "soybeans",
    "nuts": "tree_nuts",
    "tree_nut": "tree_nuts",
    "walnut": "tree_nuts",
    "walnuts": "tree_nuts",
    "pecan": "tree_nuts",
    "pecans": "tree_nuts",
    "sulphite": "sulphites",
    "sulfite": "sulphites",
    "sulfites": "sulphites",
    "sulphur_dioxide": "sulphites",
}

# Fixed Excel column index fallbacks (0-based): M=12 (sub-ingredients), N=13..U=20, V=21
FIXED_RAW_INDICES = {
    "sub_ingredients": 12,
    "kcal": 13,
    "fat": 14,
    "saturates": 15,
    "carbs": 16,
    "sugars": 17,
    "fibre": 18,
    "protein": 19,
    "salt": 20,
    "allergens": 21,
}

OUTPUT_COLS = ("Macros", "Ingredients", "Sub_Ingredients", "Allergen_Labels", "Unit_Weight_g")
_NESTED_BRACKETS_RE = re.compile(r"\s*[\(\[][^)\]]*[\)\]]")
_MULTI_SPACE_RE = re.compile(r"\s+")
_NUM_RE = re.compile(r"-?\d+(?:\.\d+)?")


@dataclass
class RecipeAccumulator:
    total_g: float = 0.0
    macro_counted_g: float = 0.0
    fibre_counted_g: float = 0.0
    salt_counted_g: float = 0.0
    totals: dict[str, float] = field(
        default_factory=lambda: {
            "kcal": 0.0,
            "protein": 0.0,
            "carbs": 0.0,
            "fat": 0.0,
            "saturates": 0.0,
            "sugars": 0.0,
            "fibre": 0.0,
            "salt": 0.0,
        }
    )
    missing_items: list[str] = field(default_factory=list)
    partial_ingredients: set[str] = field(default_factory=set)
    display_ingredients: list[str] = field(default_factory=list)
    seen_display: set[str] = field(default_factory=set)
    sub_ingredients: list[str] = field(default_factory=list)
    seen_sub: set[str] = field(default_factory=set)
    allergens: set[str] = field(default_factory=set)


def norm(val: Any) -> str:
    return _MULTI_SPACE_RE.sub(" ", str(val or "").strip()).lower()


def norm_product(val: Any) -> str:
    n = norm(val)
    return PRODUCT_ALIASES.get(n, n)


def norm_allergen_code(val: str) -> str:
    key = norm(val).replace(" ", "_")
    return ALLERGEN_ALIASES.get(key, key)


def clean_display_ingredient(val: Any) -> str:
    """Keep top-level ingredient name only; strip any nested bracketed notes."""
    cleaned = _NESTED_BRACKETS_RE.sub("", str(val or ""))
    return _MULTI_SPACE_RE.sub(" ", cleaned).strip(" ,;")


def format_sub_ingredient(text: str) -> str:
    """Normalise sub-ingredient casing cleanly for UK-style ingredient lists."""
    cleaned = _MULTI_SPACE_RE.sub(" ", str(text or "")).strip(" ,;")
    if not cleaned:
        return ""
    lowered = cleaned.lower()
    return lowered[0].upper() + lowered[1:]


def to_float(val: Any) -> float | None:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if pd.notna(fval) else None
    m = _NUM_RE.search(str(val).replace(",", "."))
    return float(m.group(0)) if m else None


def is_non_food(name: str) -> bool:
    n = norm(name)
    return any(n == k or n.startswith(k) for k in NON_FOOD_KEYS)


def find_sheet(wb: openpyxl.Workbook, preferred: str, fallbacks: list[str]) -> str | None:
    names_lower = {s.lower(): s for s in wb.sheetnames}
    for candidate in (preferred, *fallbacks):
        if candidate.lower() in names_lower:
            return names_lower[candidate.lower()]
    return None


def _get_cell(row: tuple[Any, ...], idx: int | None) -> Any:
    if idx is None or idx >= len(row):
        return None
    return row[idx]


def load_ingredients_tab(wb: openpyxl.Workbook, sheet_name: str) -> dict[str, dict[str, Any]]:
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))

    name_aliases = {
        "ingredient_name", "ingredient name", "ingredient", "name",
        "item", "raw ingredient", "raw_ingredient",
    }

    header_idx = 0
    col: dict[str, int] = {}
    for i, r in enumerate(rows[:15]):
        candidate = {norm(h): idx for idx, h in enumerate(r) if norm(h)}
        has_master = any(a in candidate for a in name_aliases)
        has_macro = any(
            k in candidate
            for k in (
                "energy kcal", "kcal_100g", "protein g", "protein_g_100g",
                "carbohydrate g", "carbs_g_100g", "fat g", "salt g",
            )
        )
        if has_master and has_macro:
            header_idx = i
            col = candidate
            break

    def pick_col(fallback_key: str, *names: str) -> int:
        for n in names:
            key = norm(n)
            if key in col:
                return col[key]
        return FIXED_RAW_INDICES[fallback_key]

    idx_id = col.get("ingredient_id") or col.get("id") or col.get("code")
    idx_sub = pick_col("sub_ingredients", "sub_ingredients", "sub ingredients", "sub-ingredients", "ingredients")
    idx_kcal = pick_col("kcal", "energy kcal", "kcal_100g", "kcal/100g", "calories_100g", "kcal")
    idx_fat = pick_col("fat", "fat g", "fat_g_100g", "fat_100g", "fat")
    idx_sat = pick_col("saturates", "of which saturates g", "saturates_g_100g", "saturates")
    idx_carb = pick_col("carbs", "carbohydrate g", "carbs_g_100g", "carbohydrates_100g", "carbs_100g", "carbs")
    idx_sugars = pick_col("sugars", "of which sugars g", "sugars_g_100g", "sugars")
    idx_fibre = pick_col("fibre", "fibre g", "fiber g", "fibre_g_100g", "fibre")
    idx_pro = pick_col("protein", "protein g", "protein_g_100g", "protein_100g", "protein")
    idx_salt = pick_col("salt", "salt g", "salt_g_100g", "salt")
    idx_allergens = pick_col("allergens", "allergens", "allergen_codes", "allergen")

    lookup: dict[str, dict[str, Any]] = {}
    for r in rows[header_idx + 1:]:
        raw_name = _get_cell(r, 0)
        if not raw_name or is_non_food(str(raw_name)):
            continue
        key = norm(raw_name)
        if key in name_aliases:
            continue

        allergens_raw = str(_get_cell(r, idx_allergens) or "").strip()
        entry = {
            "id": str(_get_cell(r, idx_id) or "").strip() if idx_id is not None else "",
            "raw_name": str(raw_name).strip(),
            "sub_ingredients": str(_get_cell(r, idx_sub) or "").strip(),
            "kcal_100g": to_float(_get_cell(r, idx_kcal)),
            "fat_g_100g": to_float(_get_cell(r, idx_fat)),
            "saturates_g_100g": to_float(_get_cell(r, idx_sat)),
            "carbs_g_100g": to_float(_get_cell(r, idx_carb)),
            "sugars_g_100g": to_float(_get_cell(r, idx_sugars)),
            "fibre_g_100g": to_float(_get_cell(r, idx_fibre)),
            "protein_g_100g": to_float(_get_cell(r, idx_pro)),
            "salt_g_100g": to_float(_get_cell(r, idx_salt)),
            "allergens": {norm_allergen_code(a) for a in re.split(r"[,;|]", allergens_raw) if norm(a)},
        }
        lookup[key] = entry
        if entry["id"]:
            lookup[norm(entry["id"])] = entry

    return lookup


def load_recipes_matrix(wb: openpyxl.Workbook, sheet_name: str) -> dict[str, dict[str, Any]]:
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))

    prod_row_idx = next(
        (i for i, r in enumerate(rows[:15]) if r and norm(r[0]) in {"product name", "product_name"}),
        None,
    )
    if prod_row_idx is None:
        raise ValueError(f"Could not find 'Product Name' row in '{sheet_name}'")

    product_cols: dict[int, str] = {}
    for col_idx, cell in enumerate(rows[prod_row_idx]):
        if col_idx < 3 or not cell:
            continue
        header_text = str(cell).strip()
        if header_text and norm(header_text) not in IGNORED_RECIPE_HEADERS:
            product_cols[col_idx] = header_text

    recipes: dict[str, dict[str, Any]] = {
        norm_product(name): {"product_name": name, "batch_yield": None, "unit_weight_g": None, "items": []}
        for name in product_cols.values()
    }

    for r in rows[prod_row_idx + 1:]:
        if not r or not r[0]:
            continue
        label = str(r[0]).strip()
        label_n = norm(label)

        if "batch yield" in label_n:
            for col_idx, pname in product_cols.items():
                if col_idx < len(r):
                    recipes[norm_product(pname)]["batch_yield"] = to_float(r[col_idx])
            continue
        if "unit weight" in label_n:
            for col_idx, pname in product_cols.items():
                if col_idx < len(r):
                    recipes[norm_product(pname)]["unit_weight_g"] = to_float(r[col_idx])
            continue
        if is_non_food(label) or "cost" in label_n or "time" in label_n:
            continue

        for col_idx, pname in product_cols.items():
            grams = to_float(r[col_idx]) if col_idx < len(r) else None
            if grams is not None and grams > 0:
                recipes[norm_product(pname)]["items"].append((label, grams))

    return recipes


def _accumulate_recipe(
    product_name: str,
    rec: dict[str, Any],
    ing_lookup: dict[str, dict[str, Any]],
    warnings: list[str],
) -> RecipeAccumulator:
    acc = RecipeAccumulator()
    for ing_ref, grams in rec["items"]:
        disp_name = clean_display_ingredient(ing_ref)
        dkey = norm(disp_name)
        if dkey and dkey not in acc.seen_display:
            acc.seen_display.add(dkey)
            acc.display_ingredients.append(disp_name)

        info = ing_lookup.get(norm(ing_ref))
        if not info:
            warnings.append(f"[{product_name}] Missing ingredient in Raw_Ingredients Col A: '{ing_ref}'")
            acc.missing_items.append(f"{ing_ref} (row)")
            acc.partial_ingredients.add(ing_ref)
            continue

        for part in re.split(r"[,;]", info.get("sub_ingredients") or ""):
            clean_part = format_sub_ingredient(part)
            skey = norm(clean_part)
            if skey and skey not in acc.seen_sub:
                acc.seen_sub.add(skey)
                acc.sub_ingredients.append(clean_part)

        acc.allergens.update(info["allergens"])
        acc.total_g += grams

        row_complete = True
        for k, col_k in (("kcal", "kcal_100g"), ("protein", "protein_g_100g"), ("carbs", "carbs_g_100g"), ("fat", "fat_g_100g")):
            val = info[col_k]
            if val is None:
                row_complete = False
                acc.missing_items.append(f"{ing_ref} ({col_k})")
            else:
                acc.totals[k] += (grams / 100.0) * val

        if row_complete:
            acc.macro_counted_g += grams
        else:
            acc.partial_ingredients.add(ing_ref)

        for k, col_k in (("saturates", "saturates_g_100g"), ("sugars", "sugars_g_100g")):
            if info[col_k] is not None:
                acc.totals[k] += (grams / 100.0) * info[col_k]
        if info["fibre_g_100g"] is not None:
            acc.totals["fibre"] += (grams / 100.0) * info["fibre_g_100g"]
            acc.fibre_counted_g += grams
        if info["salt_g_100g"] is not None:
            acc.totals["salt"] += (grams / 100.0) * info["salt_g_100g"]
            acc.salt_counted_g += grams

    return acc


def _format_macros_line(product_name: str, acc: RecipeAccumulator, unit_g: float | None, warnings: list[str]) -> str:
    scale = (unit_g / acc.total_g) if (unit_g and acc.total_g > 0) else 0.0
    if scale > 0 and acc.macro_counted_g > 0:
        kcal_u = acc.totals["kcal"] * scale
        pro_u = acc.totals["protein"] * scale
        carb_u = acc.totals["carbs"] * scale
        fat_u = acc.totals["fat"] * scale
        suffix = f" (partial, excl. {len(acc.partial_ingredients)})" if acc.partial_ingredients else ""

        extras: list[str] = []
        if acc.fibre_counted_g > 0:
            fibre_tag = "" if acc.fibre_counted_g >= acc.total_g * 0.99 else " (est.)"
            extras.append(f"{acc.totals['fibre'] * scale:.1f}g Fibre{fibre_tag}")
        if acc.salt_counted_g > 0:
            salt_tag = "" if acc.salt_counted_g >= acc.total_g * 0.99 else " (est.)"
            extras.append(f"{acc.totals['salt'] * scale:.2f}g Salt{salt_tag}")

        extra_segment = f" | {' | '.join(extras)}" if extras else ""
        if acc.partial_ingredients:
            warnings.append(f"[{product_name}] Partial macros; missing: {', '.join(sorted(set(acc.missing_items)))}")
        return (
            f"~{kcal_u:.0f} kcal{suffix} | {pro_u:.1f}g Protein | "
            f"{carb_u:.1f}g Carbohydrates | {fat_u:.1f}g Fat{extra_segment}"
        )

    reason = "No ingredient rows > 0g found in Bake_Recipes" if not acc.items_present(acc) else f"missing: {', '.join(sorted(set(acc.missing_items)))}"
    warnings.append(f"[{product_name}] {'No macros calculated; ' + reason if acc.total_g or acc.missing_items else reason}")
    return ""


RecipeAccumulator.items_present = staticmethod(lambda acc: bool(acc.total_g or acc.missing_items))


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--xlsx", required=True, type=Path)
    parser.add_argument("--menu-csv", required=True, type=Path)
    parser.add_argument("--ingredients-sheet", default="Raw_Ingredients")
    parser.add_argument("--recipes-sheet", default="Bake_Recipes")
    parser.add_argument("--out-menu", default=DATA_DIR / "menu_enriched.csv", type=Path)
    parser.add_argument("--out-allergens", default=DATA_DIR / "allergens_summary.csv", type=Path)
    parser.add_argument("--apply", action="store_true", help="Write output CSVs (default is dry-run)")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.xlsx, data_only=True, read_only=True)
    try:
        ing_sheet = find_sheet(wb, args.ingredients_sheet, ["Raw_Ingredients", "Ingredients"])
        rec_sheet = find_sheet(wb, args.recipes_sheet, ["Bake_Recipes", "Recipes"])
        if not ing_sheet or not rec_sheet:
            raise ValueError(f"Missing required sheet. Found: {wb.sheetnames}")
        ing_lookup = load_ingredients_tab(wb, ing_sheet)
        recipes = load_recipes_matrix(wb, rec_sheet)
    finally:
        wb.close()

    print(f"Loaded {len(ing_lookup)} ingredients from '{ing_sheet}'")
    print(f"Loaded {len(recipes)} recipes from '{rec_sheet}': {[r['product_name'] for r in recipes.values()]}")

    if not args.menu_csv.exists():
        print(f"WARNING: Menu CSV not found at {args.menu_csv}; skipping menu enrichment.")
        return

    menu_df = pd.read_csv(args.menu_csv)
    for col in OUTPUT_COLS:
        menu_df[col] = ""

    warnings: list[str] = []
    allergen_rows: list[dict[str, str]] = []

    for idx, row in menu_df.iterrows():
        name = str(row.get("Name", "")).strip()
        if not name or name.upper() == "AWAY" or name.upper().startswith("BANNER:"):
            continue

        rec = recipes.get(norm_product(name))
        if rec is None:
            warnings.append(f"Unmatched menu item: '{name}'")
            continue

        acc = _accumulate_recipe(name, rec, ing_lookup, warnings)
        unit_g = rec["unit_weight_g"]
        allergen_codes_str = ", ".join(sorted(acc.allergens))
        allergen_labels_str = ", ".join(ALLERGEN_LABELS.get(a, a) for a in sorted(acc.allergens))

        menu_df.at[idx, "Ingredients"] = ", ".join(acc.display_ingredients)
        menu_df.at[idx, "Sub_Ingredients"] = ", ".join(acc.sub_ingredients)
        menu_df.at[idx, "Unit_Weight_g"] = str(unit_g or "")
        menu_df.at[idx, "Allergen_Labels"] = allergen_labels_str
        menu_df.at[idx, "Macros"] = _format_macros_line(name, acc, unit_g, warnings)

        allergen_rows.append(
            {
                "Name": name,
                "Unit_Weight_g": str(unit_g or ""),
                "Allergen_Codes": allergen_codes_str,
                "Allergen_Labels": allergen_labels_str,
            }
        )

    summary_cols = [c for c in ("Name", "Unit_Note", "Macros", "Allergen_Labels") if c in menu_df.columns]
    print("\n=== SUMMARY ===")
    print(menu_df[summary_cols].to_string(index=False))

    if warnings:
        print("\n=== WARNINGS ===")
        for w in warnings:
            print(" -", w)

    if args.apply:
        args.out_menu.parent.mkdir(parents=True, exist_ok=True)
        args.out_allergens.parent.mkdir(parents=True, exist_ok=True)
        menu_df.to_csv(args.out_menu, index=False)
        with args.out_allergens.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=["Name", "Unit_Weight_g", "Allergen_Codes", "Allergen_Labels"])
            writer.writeheader()
            writer.writerows(allergen_rows)
        print(f"\nWrote {args.out_menu} and {args.out_allergens}")


if __name__ == "__main__":
    main()
