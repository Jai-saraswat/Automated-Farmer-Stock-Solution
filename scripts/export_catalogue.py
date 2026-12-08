# scripts/export_catalogue.py
# Dependency: python -m pip install lxml

from collections import defaultdict
from decimal import Decimal
from pathlib import Path
from posixpath import join, normpath
from zipfile import ZipFile

import pandas as pd
from lxml import etree
from openpyxl import load_workbook


SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
UPDATE_COLUMNS = ("price", "mrp_price", "stock")


def export_catalogue(
    source: Path,
    destination: Path,
    final_values: pd.DataFrame,
) -> None:
    """Write approved numeric values into a copy of the original workbook."""
    if source.resolve() == destination.resolve():
        raise ValueError("The export destination must differ from the source workbook.")

    if final_values.index.name != "item_code" or not final_values.index.is_unique:
        raise ValueError("Final values must have a unique item_code index.")

    with source.open("rb") as stream:
        workbook = load_workbook(stream, read_only=True)
        try:
            rows = workbook["Products"].iter_rows(values_only=True)
            headers = next(rows)

            column_numbers = {
                name: headers.index(name) + 1
                for name in ("item_code", *UPDATE_COLUMNS)
            }

            rows_by_code = defaultdict(list)
            for row_number, values in enumerate(rows, start=2):
                code = values[column_numbers["item_code"] - 1]
                rows_by_code[code].append(row_number)
        finally:
            workbook.close()

    from openpyxl.utils import get_column_letter

    changes = {}

    for code, values in final_values[list(UPDATE_COLUMNS)].iterrows():
        target_rows = rows_by_code.get(code, [])
        if len(target_rows) != 1:
            raise ValueError(
                f"Item code {code!r} resolves to {len(target_rows)} original workbook rows."
            )

        for column in UPDATE_COLUMNS:
            address = f"{get_column_letter(column_numbers[column])}{target_rows[0]}"
            number = Decimal(str(values[column]))
            if not number.is_finite():
                raise ValueError(f"{address} requires a finite number.")
            changes[address] = format(number, "f")

    with ZipFile(source) as original:
        workbook_xml = etree.fromstring(original.read("xl/workbook.xml"))
        sheet = workbook_xml.find(
            f"./{{{SHEET_NS}}}sheets/{{{SHEET_NS}}}sheet[@name='Products']"
        )
        if sheet is None:
            raise ValueError("Could not locate the Products worksheet.")

        relationship_id = sheet.get(f"{{{OFFICE_REL_NS}}}id")
        relationships = etree.fromstring(original.read("xl/_rels/workbook.xml.rels"))
        target = next(
            entry.get("Target")
            for entry in relationships
            if entry.get("Id") == relationship_id
        )
        sheet_path = (
            target.lstrip("/") if target.startswith("/") else normpath(join("xl", target))
        )

        worksheet = etree.fromstring(original.read(sheet_path))
        edited = set()

        for cell in worksheet.iterfind(
            f"./{{{SHEET_NS}}}sheetData/{{{SHEET_NS}}}row/{{{SHEET_NS}}}c"
        ):
            address = cell.get("r")
            if address not in changes:
                continue

            value = cell.find(f"{{{SHEET_NS}}}v")
            formula = cell.find(f"{{{SHEET_NS}}}f")
            if value is None or formula is not None or cell.get("t", "n") != "n":
                raise ValueError(f"Expected an existing numeric value at Products!{address}.")

            value.text = changes[address]
            edited.add(address)

        if edited != changes.keys():
            raise ValueError(f"Missing target cells: {sorted(changes.keys() - edited)}")

        with ZipFile(destination, "x") as output:
            for entry in original.infolist():
                payload = original.read(entry.filename)
                if entry.filename == sheet_path and changes:
                    payload = etree.tostring(worksheet, encoding="UTF-8", xml_declaration=True)
                output.writestr(entry, payload)

    with destination.open("rb") as stream:
        workbook = load_workbook(stream, read_only=True)
        try:
            for address, expected in changes.items():
                actual = workbook["Products"][address].value
                if Decimal(str(actual)) != Decimal(expected):
                    raise ValueError(f"Export verification failed at Products!{address}.")
        finally:
            workbook.close()