# Generates the openpyxl-produced .xlsx files used as regression fixtures.
# Re-run with:  uv run --with openpyxl python generate_openpyxl_fixtures.py
# (run from the TestFixtures folder)
#
# These fixtures pin down the real-world failure mode: a downstream app reading an
# openpyxl-authored xlsx hit a NullReferenceException in the library because the
# read path was not robust to openpyxl's encoding choices. We commit the .xlsx
# outputs so tests don't depend on uv/python at runtime.

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent


def write_basic_strings():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Name", "City"])
    ws.append(["Alice", "Paris"])
    ws.append(["Bob", "Berlin"])
    ws.append(["Charlie", "Tokyo"])
    wb.save(HERE / "openpyxl_basic_strings.xlsx")


def write_mixed_types():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Name", "Score", "When", "Active"])
    ws.append(["alice", 42, datetime(2024, 1, 15), True])
    ws.append(["bob", 7, datetime(2024, 6, 30), False])
    wb.save(HERE / "openpyxl_mixed_types.xlsx")


def write_empty_middle_cells():
    # openpyxl normally writes every cell, but assigning None should leave them
    # represented as empty cells in the resulting xml. This exercises the
    # collapsed-column path on real openpyxl output.
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["A", "B", "C", "D"])
    ws.append(["a1", None, "c1", "d1"])
    ws.append(["a2", "b2", None, "d2"])
    wb.save(HERE / "openpyxl_empty_middle.xlsx")


def write_dates_with_custom_numfmt():
    # openpyxl emits date cells as t="n" with style pointing at a CUSTOM numFmtId
    # (typically 164) whose formatCode is e.g. "yyyy-mm-dd h:mm:ss". Real-world failure
    # mode reported by a downstream user — committing this so the fix doesn't regress.
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Name", "When"])
    ws.append(["alpha", datetime(2024, 3, 15, 9, 30, 0)])
    ws.append(["beta", datetime(2025, 12, 31, 23, 59, 59)])
    wb.save(HERE / "openpyxl_dates_custom_numfmt.xlsx")


def write_header_gap():
    # A header row with a cell that was never filled in. openpyxl writes no <c>
    # element for it, so the header row's xml goes straight from A1 to C1. The
    # reader used to pack the headers together and then count along them, which
    # returned column B's data as "City" and column C's as "Country".
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Name", None, "City", "Country"])
    ws.append(["Ann", "ignored", "Lisbon", "PT"])
    ws.append(["Bo", None, "Oslo", "NO"])
    wb.save(HERE / "openpyxl_header_gap.xlsx")


def write_header_styled_blank():
    # The same sheet, but the whole header row is bold. The styling makes
    # openpyxl write the empty header as a cell element with no value,
    # <c r="B1" s="1"/>, which is also what Excel writes for a formatted cell
    # that holds nothing.
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Name", None, "City", "Country"])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.append(["Ann", "ignored", "Lisbon", "PT"])
    ws.append(["Bo", None, "Oslo", "NO"])
    wb.save(HERE / "openpyxl_header_styled_blank.xlsx")


def write_header_starting_in_column_b():
    # Nothing at all in column A: the table starts in B1.
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["B1"] = "City"
    ws["C1"] = "Country"
    ws["B2"] = "Lisbon"
    ws["C2"] = "PT"
    ws["B3"] = "Oslo"
    ws["C3"] = "NO"
    wb.save(HERE / "openpyxl_header_starts_in_b.xlsx")


if __name__ == "__main__":
    write_basic_strings()
    write_mixed_types()
    write_empty_middle_cells()
    write_dates_with_custom_numfmt()
    write_header_gap()
    write_header_styled_blank()
    write_header_starting_in_column_b()
    print("Generated fixtures in", HERE)
