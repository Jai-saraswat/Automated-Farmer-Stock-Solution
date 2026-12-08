from decimal import Decimal, InvalidOperation
from pathlib import Path
from warnings import warn

import pandas as pd


DATA_DIR = Path(__file__).resolve().parents[1] / "data"

PRODUCT_COLUMNS = {
    "product_id", "parent_product_name", "child_product_name", "item_code",
    "price", "mrp_price", "stock", "quantity", "unit", "type",
    "Category", "Sub-category", "Brand", "Status",
}

FARMER_COLUMNS = {
    "Product name", "Product Category", "Ordered Quantity", "Delivered Qnty",
    "Unit", "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP",
}

UNIT_GROUPS = {
    ("g", 1000): ("kg", "kilogram", "kilograms"),
    ("g", 1): ("g", "gm", "gms", "gram", "grams"),
    ("ml", 1000): ("l", "lt", "ltr", "liter", "litre", "liters", "litres"),
    ("ml", 1): ("ml", "milliliter", "millilitre", "milliliters", "millilitres"),
    ("piece", 1): ("pc", "pcs", "piece", "pieces"),
    ("bundle", 1): ("bundle", "bundles"),
    ("punnet", 1): ("punnet", "punnets"),
}

UNIT_CONVERSIONS = {
    alias: conversion
    for conversion, aliases in UNIT_GROUPS.items()
    for alias in aliases
}
STANDARD_UNITS = {unit for unit, _ in UNIT_GROUPS}


def require_columns(frame: pd.DataFrame, required: set[str], sheet: str) -> None:
    missing = required.difference(frame.columns)
    if missing:
        raise ValueError(f"{sheet} is missing columns: {', '.join(sorted(missing))}")


def clean_catalogue(product_df: pd.DataFrame) -> pd.DataFrame:
    catalogue = product_df.copy()

    for column in catalogue.columns:
        values = catalogue[column]
        blank = values.map(lambda value: isinstance(value, str) and not value.strip())
        missing = values.isna() | blank

        if missing.any():
            catalogue[column] = values.astype(object).mask(missing, "NULL")

    codes = catalogue["item_code"].astype("string").str.strip()

    if codes.isna().any() or codes.str.upper().isin(["", "NULL"]).any():
        raise ValueError("Every catalogue row must have a valid item code.")

    repeated = codes.duplicated(keep=False)

    for code, rows in catalogue.loc[repeated].groupby(codes.loc[repeated]):
        details = rows.drop(columns="product_id")
        if len(details.drop_duplicates()) != 1:
            raise ValueError(f"Item code {code!r} has conflicting catalogue rows.")

    catalogue = catalogue.loc[~codes.duplicated(keep="first")]
    return catalogue.set_index("item_code", drop=False, verify_integrity=True)


def standardize_measurements(
    frame: pd.DataFrame,
    *,
    unit_column: str,
    quantity_columns: tuple[str, ...],
    positive_columns: tuple[str, ...],
    sheet: str,
) -> pd.DataFrame:
    result = frame.copy()
    columns = [unit_column, *quantity_columns]
    measurements = frame[columns].astype(object)
    issues = []

    for position, row in enumerate(measurements.itertuples(index=True, name=None)):
        row_key, raw_unit, *raw_quantities = row
        reference = (
            f"item code {row_key}"
            if sheet == "Products"
            else f"Excel row {position + 2}"
        )

        conversion = UNIT_CONVERSIONS.get(str(raw_unit).strip().casefold())
        if conversion is None:
            issues.append(f"{reference}: unsupported unit {raw_unit!r}")
            continue

        try:
            quantities = [Decimal(str(value)) for value in raw_quantities]
        except InvalidOperation:
            issues.append(f"{reference}: missing or nonnumeric quantity")
            continue

        if any(
            not value.is_finite()
            or value < 0
            or (column in positive_columns and value == 0)
            for column, value in zip(quantity_columns, quantities)
        ):
            issues.append(f"{reference}: invalid quantity")
            continue

        unit, multiplier = conversion
        measurements.iloc[position] = [unit, *[q * multiplier for q in quantities]]

    if issues:
        warn(f"{sheet} measurements retained for review: {'; '.join(issues)}",
             stacklevel=2)

    result[columns] = measurements
    return result


def load_data(
    data_dir: str | Path = DATA_DIR,
    *,
    standardize_units: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    data_dir = Path(data_dir)

    # These workbooks contain modern Excel data despite their .xls extensions.
    product_df = pd.read_excel(
        data_dir / "Product Details XL.xls",
        sheet_name="Products",
        engine="openpyxl",
        keep_default_na=False,
    )
    farmer_df = pd.read_excel(
        data_dir / "Farmer Extract XL.xls",
        sheet_name="Product Orders",
        engine="openpyxl",
        keep_default_na=False,
    )

    require_columns(product_df, PRODUCT_COLUMNS, "Products")
    require_columns(farmer_df, FARMER_COLUMNS, "Product Orders")

    catalogue_df = clean_catalogue(product_df)

    if standardize_units:
        catalogue_df = standardize_measurements(
            catalogue_df,
            unit_column="unit",
            quantity_columns=("quantity",),
            positive_columns=("quantity",),
            sheet="Products",
        )
        farmer_df = standardize_measurements(
            farmer_df,
            unit_column="Unit",
            quantity_columns=("Pack Size", "Delivered Qnty", "Ordered Quantity"),
            positive_columns=("Pack Size",),
            sheet="Product Orders",
        )

    return catalogue_df, farmer_df