#!/usr/bin/env python3
"""Offline nutrition, friendly-ingredient, and allergen builder for Jodie's Bakery."""

from __future__ import annotations

import argparse
import csv
import re
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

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

_NESTED_BRACKETS_RE = re.compile(r"\s*[\(\[][^)\]]*[\)\]]")
_MULTI_SPACE_RE = re.compile(r"\s+")
_NUM_RE = re.compile(r"-?\d+(?:\.\d+)?")


def norm(val: Any) -> str:
    return _MULTI_SPACE_RE.sub(" ", str(val or "").strip()).lower()


def norm_product(val: Any) -> str:
    n = norm(val)
    return PRODUCT_ALIASES.get(n, n)


def clean_display_ingredient(val: Any) -> str:
    """Keep top-level ingredient name only; strip nested sub-ingredient expansions."""
    cleaned = _NESTED_BRACKETS_RE.sub("", str(val or ""))
    return _MULTI_SPACE_RE.sub(" ", cleaned).strip(" ,;")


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


def load_ingredients_tab(wb: openpyxl.Workbook, sheet_name: str) -> dict[str, dict[str, Any]]:
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))

    name_aliases = {
        "ingredient_name", "ingredient name", "ingredient", "name",
        "item", "raw ingredient", "raw_ingredient",
    }

    header_idx: int | None = None
    col: dict[str, int] = {}
    for i, r in enumerate(rows[:15]):
        headers = [norm(h) for h in r]
        candidate = {h: idx for idx, h in enumerate(headers) if h}
        has_master = any(a in candidate for a in name_aliases)
        has_macro = any(
            k in candidate
            for k in ("energy kcal", "kcal_100g", "protein g", "protein_g_100g", "carbohydrate g", "carbs_g_100g")
        )
        if has_master and has_macro:
            header_idx = i
            col = candidate
            break

    if header_idx is None:
        for i, r in enumerate(rows[:15]):
            headers = [norm(h) for h in r]
            candidate = {h: idx for idx, h in enumerate(headers) if h}
            if any(a in candidate for a in name_aliases):
                header_idx = i
                col = candidate
                break

    if header_idx is None:
        raise ValueError(f"Could not find header row with Ingredient Name in '{sheet_name}'")

    def pick(*names: str) -> int | None:
        for n in names:
            key = norm(n)
            if key in col:
                return col[key]
        return None

    idx_name = pick(*name_aliases)
    idx_id = pick("ingredient_id", "id", "code")
    idx_friendly = pick("ingredients", "friendly_name", "friendly name", "display_name", "customer_name")
    idx_kcal = pick("energy kcal", "kcal_100g", "kcal/100g", "calories_100g", "kcal")
    idx_fat = pick("fat g", "fat_g_100g", "fat_100g", "fat")
    idx_sat = pick("of which saturates g", "saturates_g_100g", "saturates")
    idx_carb = pick("carbohydrate g", "carbs_g_100g", "carbohydrates_100g", "carbs_100g", "carbs")
    idx_sugars = pick("of which sugars g", "sugars_g_100g", "sugars")
    idx_fibre = pick("fibre g", "fiber g", "fibre_g_100g", "fibre")
    idx_pro = pick("protein g", "protein_g_100g", "protein_100g", "protein")
    idx_salt = pick("salt g", "salt_g_100g", "salt")
    idx_allergens = pick("allergens", "allergen_codes", "allergen")

    lookup: dict[str, dict[str, Any]] = {}
    for r in rows[header_idx + 1:]:
        raw_name = r[idx_name] if idx_name is not None and idx_name < len(r) else None
        if not raw_name or is_non_food(str(raw_name)):
            continue

        key = norm(raw_name)
        raw_friendly = (
            r[idx_friendly]
            if idx_friendly is not None and idx_friendly < len(r) and r[idx_friendly]
            else raw_name
        )
        friendly = clean_display_ingredient(raw_friendly) or str(raw_name).strip()

        allergens_raw = (
            str(r[idx_allergens]).strip()
            if idx_allergens is not None and idx_allergens < len(r) and r[idx_allergens]
            else ""
        )
        allergens = {
            norm(a).replace(" ", "_")
            for a in re.split(r"[,;|]", allergens_raw)
            if norm(a)
        }

        entry = {
            "id": str(r[idx_id]).strip() if idx_id is not None and idx_id < len(r) and r[idx_id] else "",
            "raw_name": str(raw_name).strip(),
            "friendly_name": friendly,
            "kcal_100g": to_float(r[idx_kcal]) if idx_kcal is not None and idx_kcal < len(r) else None,
            "fat_g_100g": to_float(r[idx_fat]) if idx_fat is not None and idx_fat < len(r) else None,
            "saturates_g_100g": to_float(r[idx_sat]) if idx_sat is not None and idx_sat < len(r) else None,
            "carbs_g_100g": to_float(r[idx_carb]) if idx_carb is not None and idx_carb < len(r) else None,
            "sugars_g_100g": to_float(r[idx_sugars]) if idx_sugars is not None and idx_sugars < len(r) else None,
            "fibre_g_100g": to_float(r[idx_fibre]) if idx_fibre is not None and idx_fibre < len(r) else None,
            "protein_g_100g": to_float(r[idx_pro]) if idx_pro is not None and idx_pro < len(r) else None,
            "salt_g_100g": to_float(r[idx_salt]) if idx_salt is not None and idx_salt < len(r) else None,
            "allergens": allergens,
        }
        lookup[key] = entry
        if entry["id"]:
            lookup[norm(entry["id"])] = entry

    return lookup


def load_recipes_matrix(wb: openpyxl.Workbook, sheet_name: str) -> dict[str, dict[str, Any]]:
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))

    prod_row_idx: int | None = None
    for i, r in enumerate(rows[:15]):
        if r and norm(r[0]) in {"product name", "product_name"}:
            prod_row_idx = i
            break

    if prod_row_idx is None:
        raise ValueError(f"Could not find 'Product Name' row in '{sheet_name}'")

    prod_row = rows[prod_row_idx]
    product_cols: dict[int, str] = {}
    for col_idx, cell in enumerate(prod_row):
        if col_idx >= 3 and cell and str(cell).strip():
            product_cols[col_idx] = str(cell).strip()

    recipes: dict[str, dict[str, Any]] = {
        norm_product(name): {
            "product_name": name,
            "batch_yield": None,
            "unit_weight_g": None,
            "items": [],
        }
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


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--xlsx", required=True, type=Path)
    parser.add_argument("--menu-csv", required=True, type=Path)
    parser.add_argument("--ingredients-sheet", default="Raw_Ingredients")
    parser.add_argument("--recipes-sheet", default="Bake_Recipes")
    parser.add_argument("--out-menu", default=Path("menu_enriched.csv"), type=Path)
    parser.add_argument("--out-allergens", default=Path("allergens_summary.csv"), type=Path)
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
    warnings: list[str] = []
    allergen_rows: list[dict[str, str]] = []

    for col in ("Macros", "Ingredients", "Allergen_Labels", "Unit_Weight_g"):
        if col not in menu_df.columns:
            menu_df[col] = ""

    menu_df["Macros"] = ""
    menu_df["Ingredients"] = ""
    menu_df["Allergen_Labels"] = ""
    menu_df["Unit_Weight_g"] = ""

    for idx, row in menu_df.iterrows():
        name = str(row.get("Name", "")).strip()
        if not name or name.upper() == "AWAY" or name.upper().startswith("BANNER:"):
            continue

        rec = recipes.get(norm_product(name))
        if rec is None:
            warnings.append(f"Unmatched menu item: '{name}'")
            continue

        total_g = 0.0
        macro_counted_g = 0.0
        fibre_counted_g = 0.0
        salt_counted_g = 0.0
        totals = {
            "kcal": 0.0,
            "protein": 0.0,
            "carbs": 0.0,
            "fat": 0.0,
            "saturates": 0.0,
            "sugars": 0.0,
            "fibre": 0.0,
            "salt": 0.0,
        }
        missing_items: list[str] = []
        partial_ingredients: set[str] = set()
        friendly_list: list[str] = []
        seen_friendly: set[str] = set()
        allergens: set[str] = set()

        for ing_ref, grams in rec["items"]:
            info = ing_lookup.get(norm(ing_ref))
            if not info:
                warnings.append(f"[{name}] Missing ingredient in Raw_Ingredients: '{ing_ref}'")
                missing_items.append(f"{ing_ref} (row)")
                partial_ingredients.add(ing_ref)
                continue

            fname = info["friendly_name"]
            fkey = norm(fname)
            if fkey and fkey not in seen_friendly:
                seen_friendly.add(fkey)
                friendly_list.append(fname)

            allergens.update(info["allergens"])
            total_g += grams

            row_complete = True
            for k, col_k in (
                ("kcal", "kcal_100g"),
                ("protein", "protein_g_100g"),
                ("carbs", "carbs_g_100g"),
                ("fat", "fat_g_100g"),
            ):
                val = info[col_k]
                if val is None:
                    row_complete = False
                    missing_items.append(f"{ing_ref} ({col_k})")
                else:
                    totals[k] += (grams / 100.0) * val

            if row_complete:
                macro_counted_g += grams
            else:
                partial_ingredients.add(ing_ref)

            for k, col_k in (("saturates", "saturates_g_100g"), ("sugars", "sugars_g_100g")):
                val = info[col_k]
                if val is not None:
                    totals[k] += (grams / 100.0) * val

            if info["fibre_g_100g"] is not None:
                totals["fibre"] += (grams / 100.0) * info["fibre_g_100g"]
                fibre_counted_g += grams
            if info["salt_g_100g"] is not None:
                totals["salt"] += (grams / 100.0) * info["salt_g_100g"]
                salt_counted_g += grams

        menu_df.at[idx, "Ingredients"] = ", ".join(friendly_list)

        unit_g = rec["unit_weight_g"]
        menu_df.at[idx, "Unit_Weight_g"] = str(unit_g or "")
        scale = (unit_g / total_g) if (unit_g and total_g > 0) else 0.0

        allergen_codes_str = ", ".join(sorted(allergens))
        allergen_labels_str = ", ".join(ALLERGEN_LABELS.get(a, a) for a in sorted(allergens))
        menu_df.at[idx, "Allergen_Labels"] = allergen_labels_str

        if scale > 0 and macro_counted_g > 0:
            kcal_u = totals["kcal"] * scale
            pro_u = totals["protein"] * scale
            carb_u = totals["carbs"] * scale
            fat_u = totals["fat"] * scale
            suffix = f" (partial, excl. {len(partial_ingredients)})" if partial_ingredients else ""

            extras: list[str] = []
            if fibre_counted_g > 0:
                fibre_u = totals["fibre"] * scale
                fibre_tag = "" if fibre_counted_g >= total_g * 0.99 else " (est.)"
                extras.append(f"{fibre_u:.1f}g Fibre{fibre_tag}")
            if salt_counted_g > 0:
                salt_u = totals["salt"] * scale
                salt_tag = "" if salt_counted_g >= total_g * 0.99 else " (est.)"
                extras.append(f"{salt_u:.2f}g Salt{salt_tag}")

            extra_segment = f" | {' | '.join(extras)}" if extras else ""
            menu_df.at[idx, "Macros"] = (
                f"~{kcal_u:.0f} kcal{suffix} | {pro_u:.1f}g Protein | "
                f"{carb_u:.1f}g Carbohydrates | {fat_u:.1f}g Fat{extra_segment}"
            )
            if partial_ingredients:
                unique_missing = sorted(set(missing_items))
                warnings.append(f"[{name}] Partial macros; missing: {', '.join(unique_missing)}")
        elif not rec["items"]:
            warnings.append(f"[{name}] No ingredient rows > 0g found in Bake_Recipes")
        else:
            unique_missing = sorted(set(missing_items))
            warnings.append(f"[{name}] No macros calculated; missing: {', '.join(unique_missing)}")

        allergen_rows.append(
            {
                "Name": name,
                "Unit_Weight_g": str(unit_g or ""),
                "Allergen_Codes": allergen_codes_str,
                "Allergen_Labels": allergen_labels_str,
            }
        )

    print("\n=== SUMMARY ===")
    print(menu_df[[c for c in ["Name", "Unit_Note", "Macros"] if c in menu_df.columns]].to_string(index=False))

    if warnings:
        print("\n=== WARNINGS ===")
        for w in warnings:
            print(" -", w)

    if args.apply:
        args.out_menu.parent.mkdir(parents=True, exist_ok=True)
        args.out_allergens.parent.mkdir(parents=True, exist_ok=True)
        menu_df.to_csv(args.out_menu, index=False)
        with args.out_allergens.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f, fieldnames=["Name", "Unit_Weight_g", "Allergen_Codes", "Allergen_Labels"]
            )
            writer.writeheader()
            writer.writerows(allergen_rows)
        print(f"\nWrote {args.out_menu} and {args.out_allergens}")


if __name__ == "__main__":
    main()
