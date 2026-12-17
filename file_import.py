"""Reading uploaded spreadsheets (Excel, CSV, TSV, TXT) and DRS exports.

The text decoding and separator detection are adapted from the Library
Catalog ISBN Search app.
"""
import codecs
import csv
import io
from collections import Counter
from itertools import islice
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.utils import get_column_letter

EXCEL_EXTENSIONS = {".xlsx", ".xlsm"}
TEXT_EXTENSIONS = {".csv", ".tsv", ".txt"}
UPLOAD_TYPES = ["xlsx", "xlsm", "csv", "tsv", "txt"]
ENCODINGS = {
    "Auto": "Auto", "UTF-8": "utf-8-sig", "UTF-16 (with BOM)": "utf-16",
    "Windows-1252 (Western European)": "cp1252", "Windows-1255 (Hebrew)": "cp1255",
    "Latin-1": "latin-1", "Mac Roman": "mac_roman",
}
SEPARATORS = {"Auto": "Auto", "Comma": ",", "Semicolon": ";", "Tab": "\t", "Pipe": "|"}
MAX_HEADER_ROW = 5

# Column added to newer DRS exports (object rows + file rows): each image's object ID.
OBJECT_OSN_COL = "Object OSN"


class ImportErrorMessage(ValueError):
    """A safe, user-facing input error."""


def decode_text(contents, encoding="Auto"):
    """Decode strictly: never silently replace unrecognized characters."""
    warnings = []
    if encoding != "Auto":
        chosen = encoding
    elif contents.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        chosen = "utf-32"
    elif contents.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        chosen = "utf-16"
    else:
        sample = contents.rstrip(b"\x00")[:4096]
        if b"\x00" in sample:
            raise ImportErrorMessage("Choose UTF-16 under Text file options for this file.")
        try:
            contents.decode("utf-8-sig")
            chosen = "utf-8-sig"
        except UnicodeDecodeError:
            chosen = "cp1252"
            warnings.append("Used Windows-1252 because this file is not UTF-8. Check the preview; "
                            "choose another encoding under Text file options if text looks wrong "
                            "(for Hebrew, try Windows-1255).")
    try:
        text = contents.decode(chosen)
    except (UnicodeError, LookupError):
        raise ImportErrorMessage("Could not decode this file. Choose another encoding under Text file options.") from None
    text = text.lstrip("﻿").rstrip("\x00")
    if any(ord(c) < 32 and c not in "\t\r\n" for c in text):
        raise ImportErrorMessage("The decoded file contains unsupported control characters. "
                                 "Check the encoding, or save the file again as CSV or Excel.")
    return text, chosen, warnings


def detect_delimiter(text):
    """Pick the delimiter that gives the most rows of a consistent width."""
    scores = []
    for delimiter in ("\t", ",", ";", "|"):
        try:
            rows = list(islice(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter), 100))
        except csv.Error:
            continue
        widths = Counter(len(row) for row in rows if len(row) > 1)
        if widths:
            width, count = widths.most_common(1)[0]
            scores.append((count, width, delimiter))
    return max(scores)[2] if scores else ","


def read_sheets(filename, contents, encoding="Auto", delimiter="Auto"):
    """Return ({worksheet name: grid with no header}, warnings).

    Excel files keep every worksheet. Text files become one worksheet whose
    cells all stay text (so leading zeros survive). Empty cells are NaN.
    """
    extension = Path(filename).suffix.lower()
    if extension in EXCEL_EXTENSIONS:
        try:
            sheets = pd.read_excel(io.BytesIO(contents), sheet_name=None, header=None, dtype=object)
        except Exception:
            raise ImportErrorMessage("Could not read this Excel file. Open it in Excel, save it again "
                                     "as .xlsx, and upload it again.") from None
        if not sheets:
            raise ImportErrorMessage("This Excel file has no worksheets.")
        return {str(name): grid for name, grid in sheets.items()}, []
    if extension == ".xls":
        raise ImportErrorMessage("Older Excel (.xls) files are not supported. Open the file in Excel "
                                 "and save it as .xlsx.")
    if extension not in TEXT_EXTENSIONS:
        raise ImportErrorMessage("Upload an Excel (.xlsx) file or a text file (.csv, .tsv, or .txt).")
    text, _, warnings = decode_text(contents, encoding)
    chosen_delimiter = detect_delimiter(text) if delimiter == "Auto" else delimiter
    try:
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=chosen_delimiter, strict=True))
    except csv.Error:
        raise ImportErrorMessage("Could not read this text file. Check the separator under Text file options.") from None
    if not any(any(value.strip() for value in row) for row in rows):
        raise ImportErrorMessage("This file contains no data.")
    width = max(len(row) for row in rows)
    grid = pd.DataFrame([[value if value.strip() else np.nan for value in row] + [np.nan] * (width - len(row))
                         for row in rows], dtype=object)
    return {Path(filename).stem or "Sheet1": grid}, warnings


def _cell_text(value):
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def as_text(series):
    """Cell values as trimmed text; blank cells become "" (never "nan" or NaN).
    Whole-number floats lose their ".0" (Excel stores 1995 as 1995.0 in some files)."""
    return series.map(_cell_text).astype(object)


def row_has_hint(grid, row_number, hints):
    """Whether a row (counted from 1) has a cell whose text is one of the hints."""
    if row_number > len(grid):
        return False
    return any(_cell_text(v).lower() in hints for v in grid.iloc[row_number - 1])


def guess_header_row(grid, hints):
    """The first of the top rows with a hinted column name, else the first nonempty row."""
    rows = range(1, min(MAX_HEADER_ROW, len(grid)) + 1)
    for r in rows:
        if row_has_hint(grid, r, hints):
            return r
    for r in rows:
        if any(_cell_text(v) for v in grid.iloc[r - 1]):
            return r
    return 1


def guess_sheet(sheets, hints):
    """The first worksheet whose top rows have a hinted column name, else the first."""
    names = list(sheets)
    for i, name in enumerate(names):
        grid = sheets[name]
        if any(row_has_hint(grid, r, hints) for r in range(1, min(MAX_HEADER_ROW, len(grid)) + 1)):
            return i
    return 0


def to_table(grid, header_row):
    """Use one row as column names and the nonempty rows below it as data."""
    names, seen = [], Counter()
    for col, value in enumerate(grid.iloc[header_row - 1], 1):
        name = _cell_text(value) or f"Column {get_column_letter(col)}"
        seen[name] += 1
        names.append(name if seen[name] == 1 else f"{name} ({seen[name]})")
    table = grid.iloc[header_row:].copy()
    table.columns = names
    table = table.dropna(how="all")
    blank_header = [n for n, v in zip(names, grid.iloc[header_row - 1]) if not _cell_text(v)]
    table = table.drop(columns=[n for n in blank_header if table[n].isna().all()])
    return table.reset_index(drop=True)


def preview_rows(grid, rows=8, cols=12):
    """The top-left corner of a worksheet, labeled like Excel (Row, A, B, ...)."""
    corner = grid.iloc[:rows, :cols]
    return pd.DataFrame(
        [{"Row": r + 1, **{get_column_letter(c + 1): _cell_text(v) for c, v in enumerate(values)}}
         for r, values in enumerate(corner.itertuples(index=False))]
    )


def prepare_drs_export(table):
    """Newer DRS exports list an object row followed by its file rows.

    Keep the file rows (one per image) and give each its object's ID in an
    "Object OSN" column. Other files are returned unchanged.
    Returns (table, number of objects or None).
    """
    needed = {"Content Type", "Owner Supplied Name", "Object URN"}
    if not needed <= set(table.columns):
        return table, None
    kind = table["Content Type"].map(_cell_text).str.lower()
    objects = table[kind == "object"]
    files = table[kind == "file"].copy()
    object_osn = dict(zip(objects["Object URN"].map(_cell_text), objects["Owner Supplied Name"].map(_cell_text)))
    from_object = files["Object URN"].map(_cell_text).map(object_osn)
    # fallback: the file's own name without its ".0001" image number
    from_name = files["Owner Supplied Name"].map(_cell_text).str.rsplit(".", n=1).str[0]
    files[OBJECT_OSN_COL] = from_object.where(from_object.notna() & (from_object != ""), from_name)
    return files.reset_index(drop=True), files[OBJECT_OSN_COL].nunique()


def first_present(columns, candidates):
    """The first candidate column name that is in columns, else None."""
    return next((c for c in candidates if c in columns), None)
