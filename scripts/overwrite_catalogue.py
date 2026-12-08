import pandas as pd


UPDATE_COLUMNS = ["price", "mrp_price", "stock"]


def overwrite_catalogue(
    catalogue_df: pd.DataFrame,
    approved_updates: pd.DataFrame,
) -> pd.DataFrame:
    """Return a catalogue copy with approved final values applied by item_code."""
    for name, frame in (
        ("catalogue_df", catalogue_df),
        ("approved_updates", approved_updates),
    ):
        if frame.index.name != "item_code":
            raise ValueError(f"{name} must be indexed by item_code.")

        if not frame.index.is_unique or frame.index.hasnans:
            raise ValueError(f"{name} must have unique, nonmissing item codes.")

        missing_columns = set(UPDATE_COLUMNS).difference(frame.columns)
        if missing_columns:
            raise ValueError(f"{name} is missing columns: {sorted(missing_columns)}")

    unknown_codes = approved_updates.index.difference(catalogue_df.index, sort=False)
    if len(unknown_codes):
        raise ValueError(f"Item codes missing from the catalogue: {unknown_codes.tolist()}")

    final_values = approved_updates[UPDATE_COLUMNS]
    if final_values.isna().any().any():
        raise ValueError("Every approved update needs a final price, MRP, and stock.")

    updated = catalogue_df.copy()
    if final_values.empty:
        return updated

    for column in UPDATE_COLUMNS:
        # Accept decimals in an originally integer column without truncating them.
        values = updated[column].astype(object)
        values.loc[final_values.index] = final_values[column]
        updated[column] = values

    return updated