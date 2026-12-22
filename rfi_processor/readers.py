"""Readers for Airtrack / ASCII inputs: Excel (.xlsx, .xlsm, .xls), CSV and raw ASCII text.

Raw ASCII text (.txt, .asc, .dat, .log) is expected to contain a header line naming the
columns (e.g. ``SOURCE  TIME (CST)  TAN  ICAO  LATITUDE ...``) followed by data lines.
Columns may be separated by whitespace, tab, '|', ',' or ';'. Banners, separator lines,
repeated headers and lines whose field count does not match the header are skipped and
counted, so the report can say how much of the dump was unusable.
"""

import re
from pathlib import Path

import pandas as pd

EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xls"}
CSV_SUFFIXES = {".csv"}
TEXT_SUFFIXES = {".txt", ".asc", ".dat", ".log"}
SUPPORTED_SUFFIXES = EXCEL_SUFFIXES | CSV_SUFFIXES | TEXT_SUFFIXES

# words that mark a header line in an ASCII dump
HEADER_WORDS = {"SOURCE", "TIME", "TAN", "ICAO", "LATITUDE", "LONGITUDE", "HDG", "SPED", "ALT",
                "TIMESTAMP", "TRACKING_ID", "FLIGHT_CODE", "SENSOR_ID", "LAT", "LON"}
DELIMITERS = ("\t", "|", ";", ",")


def read_tables(path):
    """Return {label: DataFrame} for every sheet / table in a file. Values keep their raw types."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix in EXCEL_SUFFIXES:
        sheets = pd.read_excel(path, sheet_name=None, dtype=object)
        return {f"{path.name}:{name}": df for name, df in sheets.items()}
    if suffix in CSV_SUFFIXES:
        return {path.name: pd.read_csv(path, dtype=object, skip_blank_lines=True)}
    if suffix in TEXT_SUFFIXES:
        return {path.name: read_ascii_text(path)}
    raise ValueError(f"Unsupported file type '{path.suffix}' ({path.name}). "
                     f"Use one of: {', '.join(sorted(SUPPORTED_SUFFIXES))}")


def _split_header(line, delimiter):
    if delimiter:
        return [c.strip() for c in line.split(delimiter)]
    tokens = line.split()
    merged = []
    for token in tokens:                      # 'TIME' '(CST)' -> 'TIME (CST)'
        if token.startswith("(") and merged:
            merged[-1] += " " + token
        else:
            merged.append(token)
    return merged


def _is_header(line):
    words = set(re.findall(r"[A-Z_]+", line.upper()))
    return len(words & HEADER_WORDS) >= 3


def read_ascii_text(path):
    """Parse a raw ASCII dump into a DataFrame. df.attrs['skipped_lines'] counts dropped lines."""
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("latin-1")

    header, delimiter, rows, skipped = None, None, [], 0
    for line in text.splitlines():
        if not line.strip():
            continue
        if _is_header(line):
            delimiter = next((d for d in DELIMITERS if d in line), None)
            columns = _split_header(line, delimiter)
            if header is None:
                header = columns
            elif columns != header:
                raise ValueError(f"{Path(path).name}: header changes part-way through the file "
                                 f"({' '.join(header)} -> {' '.join(columns)})")
            continue
        if header is None:                    # banner before the first header
            skipped += 1
            continue
        fields = ([f.strip() for f in line.split(delimiter)] if delimiter else line.split())
        if len(fields) != len(header) or not re.search(r"\d", line):
            skipped += 1                      # separator, garbled or truncated line
            continue
        rows.append(fields)

    if header is None:
        raise ValueError(f"{Path(path).name}: no header line found "
                         f"(expected column names such as TIME (CST), TAN, ICAO)")
    df = pd.DataFrame(rows, columns=header, dtype=object)
    df.attrs["skipped_lines"] = skipped
    return df
