from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd
from rapidfuzz import fuzz, process

from .alias_dictionary import ALIAS_PATH, load_approved_aliases, normalize_alias
from .load_data import STANDARD_UNITS


REPORT_COLUMNS = [
    "farmer_excel_row",
    "farmer_product",
    "farmer_pack_size",
    "farmer_unit",
    "status",
    "rank",
    "item_code",
    "catalogue_product",
    "catalogue_variant",
    "catalogue_pack_size",
    "catalogue_unit",
    "name_score",
    "matched_name_key",
    "pack_status",
]


def name_keys(value: object, aliases: dict[str, str]) -> set[str]:
    if not isinstance(value, str):
        return set()

    keys = {normalize_alias(part) for part in value.split("/")}
    keys.difference_update({"", "null", "natural", "organic"})

    return {aliases.get(key, key) for key in keys}


def pack_key(quantity: object, unit: object) -> tuple[Decimal, str] | None:
    if not isinstance(unit, str) or unit not in STANDARD_UNITS:
        return None

    try:
        size = Decimal(str(quantity))
    except InvalidOperation:
        return None

    if not size.is_finite() or size <= 0:
        return None

    return size, unit


def match_products(
    farmer_df: pd.DataFrame,
    catalogue_df: pd.DataFrame,
    *,
    alias_path: Path = ALIAS_PATH,
    minimum_score: float = 65,
    top_n: int = 5,
) -> pd.DataFrame:
    if not 0 <= minimum_score <= 100 or top_n < 1:
        raise ValueError("Use a score between 0 and 100 and a positive top_n.")

    aliases = load_approved_aliases(alias_path)
    codes_by_name = defaultdict(list)
    products_by_code = {}

    catalogue_columns = [
        "item_code", "parent_product_name", "child_product_name", "quantity", "unit"
    ]

    for code, parent, child, size, unit in catalogue_df[catalogue_columns].itertuples(
        index=False, name=None
    ):
        products_by_code[code] = (parent, child, size, unit, pack_key(size, unit))

        for key in name_keys(parent, aliases):
            codes_by_name[key].append(code)

    catalogue_names = sorted(codes_by_name)
    delivery_columns = ["Product name", "Pack Size", "Unit"]
    pack_order = {"same": 0, "unknown": 1, "different": 2}
    report = []

    for farmer_row, (name, size, unit) in enumerate(
        farmer_df[delivery_columns].itertuples(index=False, name=None),
        start=2,
    ):
        farmer_pack = pack_key(size, unit)
        scores_by_code = {}

        for key in sorted(name_keys(name, aliases)):
            matches = process.extract(
                key,
                catalogue_names,
                scorer=fuzz.token_sort_ratio,
                score_cutoff=minimum_score,
                limit=None,
            )

            for matched_key, score, _ in matches:
                for code in codes_by_name[matched_key]:
                    previous_score, _ = scores_by_code.get(code, (-1, ""))
                    if score > previous_score:
                        scores_by_code[code] = (score, matched_key)

        # Compare unrounded scores so a near match cannot enter the full-match tier.
        full_name_matches = {
            code: match
            for code, match in scores_by_code.items()
            if match[0] == 100.0
        }
        eligible_names = full_name_matches or scores_by_code

        candidates = []

        for code, (score, matched_key) in eligible_names.items():
            parent, child, pack_size, pack_unit, catalogue_pack = products_by_code[code]

            if farmer_pack is None or catalogue_pack is None:
                pack_status = "unknown"
            elif farmer_pack == catalogue_pack:
                pack_status = "same"
            else:
                pack_status = "different"

            candidates.append({
                "item_code": code,
                "catalogue_product": parent,
                "catalogue_variant": child,
                "catalogue_pack_size": pack_size,
                "catalogue_unit": pack_unit,
                "name_score": round(score, 1),
                "matched_name_key": matched_key,
                "pack_status": pack_status,
            })

        candidates.sort(key=lambda candidate: (
            pack_order[candidate["pack_status"]],
            -candidate["name_score"],
            str(candidate["item_code"]),
        ))

        compatible_count = sum(
            candidate["pack_status"] == "same" for candidate in candidates
        )

        if not candidates:
            status = "unmatched"
        elif compatible_count == 0:
            status = "check_pack"
        elif compatible_count > 1:
            status = "ambiguous"
        else:
            status = "review_candidate"

        delivery = {
            "farmer_excel_row": farmer_row,
            "farmer_product": name,
            "farmer_pack_size": size,
            "farmer_unit": unit,
            "status": status,
        }

        if candidates:
            for rank, candidate in enumerate(candidates[:top_n], start=1):
                report.append({**delivery, "rank": rank, **candidate})
        else:
            report.append(delivery)

    result = pd.DataFrame(report, columns=REPORT_COLUMNS)
    result["item_code"] = pd.Series(
        [row.get("item_code", pd.NA) for row in report],
        dtype=object,
    )
    return result