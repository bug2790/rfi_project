"""RFI-Flight ASCII processor.

Merges one or more ASCII files (Excel, CSV or raw text dumps), matches each
Airtrack (RFI) row against the ASCII pings by ICAO / TAN and time window, and
writes an analyst-ready Excel report:

  Summary        one row per RFI row: status, ping count, first/last seen,
                 coverage, altitude / speed ranges, distance from the reported
                 coordinates, data-quality counts; links to each flight sheet
  NN <ID>        one sheet per matched RFI row: the RFI context, then the
                 cleaned, typed, time-sorted pings
  Data Quality   what was read, merged, de-duplicated and discarded

Timing rule: CST = IST + 2h30m. Windows that cross midnight are handled.
"""

import math
import re
from dataclasses import dataclass, field
from datetime import datetime, time, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .readers import read_tables

IST_TO_CST = timedelta(hours=2, minutes=30)
MARGIN = timedelta(hours=1)          # fallback search margin around a window
POSITION_TOLERANCE_KM = 150          # median distance above this -> "Deviates"
NOISE_VALUES = {"----", "====", "####"}
EARTH_RADIUS_KM = 6371.0

STATUS_FOUND = "Found"
STATUS_MARGIN = "Margin only"
STATUS_NOT_FOUND = "Not found"
STATUS_SKIPPED = "Skipped"

# internal name -> accepted headers (first is the one shown in the report)
REF_REQUIRED = {
    "date": ("Date", "record_date"),
    "start": ("Appeared at the time in IST", "start_time_ist"),
    "end": ("Disappeared at the time in IST", "end_time_ist"),
    "icao": ("ICAO", "flight_code"),
    "tan": ("TAN", "tracking_id"),
}
REF_OPTIONAL = {
    "area": ("Area", "sector"),
    "sorties": ("No of Sorties", "mission_count"),
    "aircraft": ("Type of Aircraft", "platform"),
    "coords": ("Coordinates", "flight_path"),
    "exact_area": ("Exact Area", "relative_position"),
    "file_no": ("File number", "case_id"),
}
ASCII_REQUIRED = {
    "time": ("TIME (CST)", "timestamp"),
    "tan": ("TAN", "tracking_id"),
    "icao": ("ICAO", "flight_code"),
}
ASCII_OPTIONAL = {
    "source": ("SOURCE", "sensor_id"),
    "lat": ("LATITUDE", "lat"),
    "lon": ("LONGITUDE", "lon"),
    "hdg": ("HDG", "heading"),
    "speed": ("SPED", "speed"),
    "alt": ("ALT", "altitude"),
}


@dataclass
class ProcessResult:
    output_file: str
    sheets: int = 0
    statuses: dict = field(default_factory=dict)
    rows: list = field(default_factory=list)       # one dict per RFI row, keyed by SUMMARY_HEADERS

    def __int__(self):
        return self.sheets

    def summary_text(self):
        parts = [f"{k}: {v}" for k, v in self.statuses.items() if v]
        return f"{self.sheets} flight sheet(s) written. " + ", ".join(parts)


# =====================================================
# VALUE CLEANING
# =====================================================

def _is_blank(value):
    if value is None:
        return True
    if isinstance(value, str):
        s = value.strip()
        return not s or s in NOISE_VALUES or s.lower() == "nan"
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _clean(value):
    """Return None for blanks and noise markers, a stripped value otherwise."""
    if _is_blank(value):
        return None
    return value.strip() if isinstance(value, str) else value


def _norm_id(value):
    """'5533', 5533, 5533.0 and ' 5533 ' all become '5533'."""
    value = _clean(value)
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\.0+$", "", str(value).strip()) or None


def _id_out(value):
    """IDs go to Excel as numbers when they are plain digits (no 'number stored as text')."""
    return int(value) if value and value.isdigit() and not value.startswith("0") else value


def clean_id_list(text):
    if _is_blank(text):
        return []
    if isinstance(text, float) and text.is_integer():
        text = int(text)
    return [i for i in (_norm_id(p) for p in re.split(r"[,;\n]", str(text))) if i]


def _to_number(value):
    value = _clean(value)
    if value is None:
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return int(number) if number.is_integer() else number


_DMS = re.compile(r"^(\d{2,3})(\d{2})(\d{2}(?:\.\d+)?)([NSEW])$")


def dms_to_deg(value):
    """'402413N' -> 40.4036, '0894702E' -> 89.7839. Decimal input passes through."""
    value = _clean(value)
    if value is None:
        return None
    m = _DMS.match(str(value).upper().replace(" ", ""))
    if not m:
        return _to_number(value)
    d, mi, s, hemi = m.groups()
    deg = int(d) + int(mi) / 60 + float(s) / 3600
    return round(-deg if hemi in "SW" else deg, 5)


def parse_track(text):
    """Reported coordinates cell -> [(lat, lon), ...]."""
    if _is_blank(text):
        return []
    points, lat = [], None
    for token in re.findall(r"\d{6,7}(?:\.\d+)?[NSEW]", str(text).upper()):
        if token[-1] in "NS":
            lat = dms_to_deg(token)
        elif lat is not None:
            points.append((lat, dms_to_deg(token)))
            lat = None
    return points


def distance_to_track_km(lat, lon, track):
    """Shortest distance from a point to the reported track (polyline)."""
    if lat is None or lon is None or not track:
        return None
    k = math.cos(math.radians(lat))
    pts = [
        (math.radians(p_lon - lon) * EARTH_RADIUS_KM * k,
         math.radians(p_lat - lat) * EARTH_RADIUS_KM)
        for p_lat, p_lon in track
    ]
    if len(pts) == 1:
        return round(math.hypot(*pts[0]), 1)
    best = math.inf
    for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
        dx, dy = x2 - x1, y2 - y1
        length2 = dx * dx + dy * dy
        t = 0.0 if length2 == 0 else max(0.0, min(1.0, -(x1 * dx + y1 * dy) / length2))
        best = min(best, math.hypot(x1 + t * dx, y1 + t * dy))
    return round(best, 1)


# =====================================================
# TIME HANDLING
# =====================================================

def parse_time_of_day(value):
    """ASCII time cell -> datetime.time (or None)."""
    value = _clean(value)
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.time()
    if isinstance(value, time):
        return value
    if isinstance(value, (int, float)) and 0 <= value < 1:      # Excel time fraction
        return (datetime.min + timedelta(seconds=round(value * 86400))).time()
    s = str(value).strip()
    for fmt in ("%H:%M:%S", "%H:%M", "%H%M%S"):
        try:
            return datetime.strptime(s, fmt).time()
        except ValueError:
            pass
    return None


def parse_ref_time(value, is_end=False):
    """'1659', 448, '1250/1310', 'approx 1215 hrs', time(16, 59) -> time."""
    value = _clean(value)
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.time().replace(second=0)
    if isinstance(value, time):
        return value.replace(second=0)
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    matches = re.findall(r"(?<!\d)\d{3,4}(?!\d)", str(value))
    if not matches:
        return None
    hhmm = (matches[-1] if is_end else matches[0]).zfill(4)
    hh, mm = int(hhmm[:2]), int(hhmm[2:])
    if hh > 23 or mm > 59:
        return None
    return time(hh, mm)


def parse_ref_date(value):
    value = _clean(value)
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    parsed = pd.to_datetime(str(value), dayfirst=True, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


def ping_datetime(tod, window_start):
    """Place a time-of-day on the right calendar day for a window (midnight-safe)."""
    dt = datetime.combine(window_start.date(), tod)
    if dt < window_start - MARGIN:
        dt += timedelta(days=1)
    return dt


# =====================================================
# INPUT
# =====================================================

def normalize_columns(df, required, optional, workbook_name):
    columns = {str(c).strip().casefold(): c for c in df.columns}
    rename, display = {}, {}
    for target, names in {**required, **optional}.items():
        source = next((columns[n.casefold()] for n in names if n.casefold() in columns), None)
        if source is not None:
            rename[source] = target
            display[target] = names[0]
    missing = [names[0] for t, names in required.items() if t not in rename.values()]
    if missing:
        available = ", ".join(str(c) for c in df.columns)
        raise ValueError(
            f"{workbook_name} is missing required columns: {', '.join(missing)}. "
            f"Available columns: {available}"
        )
    out = df.rename(columns=rename)
    for target in optional:
        if target not in out.columns:
            out[target] = None
    return out, display


def load_ascii(raw_files):
    """Read and merge one or more ASCII files: Excel (all sheets), CSV or raw text dumps."""
    if isinstance(raw_files, (str, Path)):
        raw_files = [raw_files]
    frames, sources = [], []
    for path in raw_files:
        for label, df in read_tables(path).items():
            skipped = df.attrs.get("skipped_lines")
            df = df.dropna(how="all")
            if df.empty:
                continue
            df, _ = normalize_columns(df, ASCII_REQUIRED, ASCII_OPTIONAL, f"ASCII data ({label})")
            df = df[list(ASCII_REQUIRED) + list(ASCII_OPTIONAL)].copy()
            df["ascii_file"] = label
            frames.append(df)
            sources.append((label, len(df), skipped))
    if not frames:
        raise ValueError("No ASCII rows found in the selected file(s).")

    raw = pd.concat(frames, ignore_index=True)
    qa = {"sources": sources, "rows_read": len(raw)}

    # exact duplicates (same ping recorded in more than one file)
    data_cols = list(ASCII_REQUIRED) + list(ASCII_OPTIONAL)
    key = raw[data_cols].astype(str)
    dup = key.duplicated()
    qa["duplicates_removed"] = int(dup.sum())
    raw = raw[~dup].reset_index(drop=True)

    qa["noise_by_column"] = {
        ASCII_REQUIRED.get(c, ASCII_OPTIONAL.get(c))[0]:
            int(raw[c].map(lambda v: isinstance(v, str) and v.strip() in NOISE_VALUES).sum())
        for c in data_cols
    }

    raw["tan"] = raw["tan"].map(_norm_id)
    raw["icao"] = raw["icao"].map(_norm_id)
    raw["tod"] = raw["time"].map(parse_time_of_day)
    qa["unreadable_time"] = int(raw["tod"].isna().sum())
    qa["no_id"] = int((raw["tan"].isna() & raw["icao"].isna()).sum())
    qa["usable_rows"] = int((raw["tod"].notna() & (raw["tan"].notna() | raw["icao"].notna())).sum())
    raw = raw[raw["tod"].notna()].reset_index(drop=True)
    return raw, qa


# =====================================================
# MATCHING
# =====================================================

def _ping_rows(matched, codes, tracks, track, in_window):
    rows = []
    prev = None
    for _, r in matched.iterrows():
        tan, icao = _norm_id(r["tan"]), _norm_id(r["icao"])
        on_tan = tan in tracks
        on_icao = icao in codes
        flags = []
        if codes and icao and icao not in codes:
            flags.append(f"ICAO {icao} differs")
        if tracks and tan and tan not in tracks:
            flags.append(f"TAN {tan} differs")
        lat, lon = dms_to_deg(r["lat"]), dms_to_deg(r["lon"])
        values = {
            "HDG": _to_number(r["hdg"]), "SPED": _to_number(r["speed"]), "ALT": _to_number(r["alt"]),
        }
        missing = [n for n, v in (("TAN", tan), ("ICAO", icao), ("LAT", lat),
                                   ("LON", lon), *values.items()) if v is None]
        # a missing TAN/ICAO is normal when the RFI did not give one
        missing = [m for m in missing if not (m == "ICAO" and not codes) and not (m == "TAN" and not tracks)]
        if missing:
            flags.append("missing " + ", ".join(missing))
        dt = pd.Timestamp(r["dt_cst"]).to_pydatetime()
        gap = None if prev is None else round((dt - prev).total_seconds() / 60, 1)
        prev = dt
        rows.append({
            "DATE/TIME (CST)": dt,
            "DATE/TIME (IST)": dt - IST_TO_CST,
            "GAP (min)": gap,
            "WINDOW": "In window" if in_window else "±1h margin",
            "MATCHED ON": "TAN + ICAO" if on_tan and on_icao else ("TAN" if on_tan else "ICAO"),
            "TAN": _id_out(tan), "ICAO": _id_out(icao),
            "LATITUDE": _clean(r["lat"]), "LONGITUDE": _clean(r["lon"]),
            "LAT (deg)": lat, "LON (deg)": lon,
            **values,
            "DIST TO REPORTED TRACK (km)": distance_to_track_km(lat, lon, track),
            "SOURCE": _clean(r["source"]),
            "ASCII FILE": r["ascii_file"],
            "FLAGS": "; ".join(flags),
        })
    return rows


def match_row(ref, ascii_df):
    """Return (summary_fields, ping_rows) for one RFI row."""
    codes, tracks = clean_id_list(ref["icao"]), clean_id_list(ref["tan"])
    out = {"Status": STATUS_SKIPPED, "Note": "", "Pings": 0}
    if not codes and not tracks:
        out["Note"] = "No ICAO or TAN given"
        return out, []

    day = parse_ref_date(ref["date"])
    t0, t1 = parse_ref_time(ref["start"]), parse_ref_time(ref["end"], is_end=True)
    if not day or not t0 or not t1:
        out["Note"] = "Unreadable date or appear/disappear time"
        return out, []

    start_ist = datetime.combine(day, t0)
    end_ist = datetime.combine(day, t1)
    if end_ist <= start_ist:
        end_ist += timedelta(days=1)
    start, end = start_ist + IST_TO_CST, end_ist + IST_TO_CST
    out["Window (IST)"] = f"{start_ist:%d/%m %H:%M} - {end_ist:%d/%m %H:%M}"
    out["Window (CST)"] = f"{start:%d/%m %H:%M} - {end:%d/%m %H:%M}"

    cand = ascii_df[ascii_df["tan"].isin(tracks) | ascii_df["icao"].isin(codes)].copy()
    if cand.empty:
        out.update(Status=STATUS_NOT_FOUND, Note="No ASCII rows carry these IDs")
        return out, []
    cand["dt_cst"] = cand["tod"].map(lambda t: ping_datetime(t, start))
    cand = cand.sort_values("dt_cst")

    strict = cand[(cand["dt_cst"] >= start) & (cand["dt_cst"] <= end)]
    margin = cand[(cand["dt_cst"] >= start - MARGIN) & (cand["dt_cst"] <= end + MARGIN)]
    if not strict.empty:
        matched, in_window, out["Status"] = strict, True, STATUS_FOUND
    elif not margin.empty:
        matched, in_window, out["Status"] = margin, False, STATUS_MARGIN
        out["Note"] = "No pings inside the window; pings within ±1h shown"
    else:
        first, last = cand["dt_cst"].iloc[0], cand["dt_cst"].iloc[-1]
        out.update(Status=STATUS_NOT_FOUND,
                   Note=f"IDs seen {len(cand)}x outside the window (CST {first:%H:%M}-{last:%H:%M})")
        return out, []

    track = parse_track(ref.get("coords"))
    rows = _ping_rows(matched, codes, tracks, track, in_window)
    first, last = rows[0]["DATE/TIME (CST)"], rows[-1]["DATE/TIME (CST)"]

    def stat(col, fn):
        vals = [r[col] for r in rows if r[col] is not None]
        return round(fn(vals), 1) if vals else None

    median = lambda v: sorted(v)[len(v) // 2]
    dist_median = stat("DIST TO REPORTED TRACK (km)", median)
    out.update({
        "Pings": len(rows),
        "First seen (IST)": first - IST_TO_CST,
        "Last seen (IST)": last - IST_TO_CST,
        "Coverage %": round(min(100.0, (last - first) / (end - start) * 100), 0) if in_window else None,
        "Largest gap (min)": stat("GAP (min)", max),
        "Alt min": stat("ALT", min), "Alt max": stat("ALT", max),
        "Speed avg": stat("SPED", lambda v: sum(v) / len(v)), "Speed max": stat("SPED", max),
        "Median dist to reported track (km)": dist_median,
        "Max dist (km)": stat("DIST TO REPORTED TRACK (km)", max),
        "Position check": ("n/a" if dist_median is None
                           else "Consistent" if dist_median <= POSITION_TOLERANCE_KM else "Deviates"),
        "ID conflicts": sum(1 for r in rows if "differs" in r["FLAGS"]),
        "Incomplete pings": sum(1 for r in rows if "missing" in r["FLAGS"]),
    })
    return out, rows


# =====================================================
# OUTPUT
# =====================================================

HEADER_FILL = PatternFill("solid", fgColor="1F3A4D")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LABEL_FONT = Font(bold=True, color="1F3A4D")
STATUS_FILLS = {
    STATUS_FOUND: PatternFill("solid", fgColor="C6EFCE"),
    STATUS_MARGIN: PatternFill("solid", fgColor="FFEB9C"),
    STATUS_NOT_FOUND: PatternFill("solid", fgColor="FFC7CE"),
    STATUS_SKIPPED: PatternFill("solid", fgColor="E7E6E6"),
}
DT_FORMAT = "dd/mm/yyyy hh:mm:ss"


def _sheet_name(n, codes, tracks, used):
    label = f"TAN {tracks[0]}" if tracks else f"ICAO {codes[0]}"
    name = re.sub(r"[\[\]:*?/\\]", "-", f"{n:02d} {label}")[:31]
    while name in used:
        name = name[:28] + f"~{len(used)}"
    used.add(name)
    return name


def _write_table(ws, start_row, headers, rows):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for r_i, row in enumerate(rows, start_row + 1):
        for c, h in enumerate(headers, 1):
            value = row.get(h)
            cell = ws.cell(row=r_i, column=c, value=None if _is_blank(value) else value)
            if isinstance(value, datetime):
                cell.number_format = DT_FORMAT
    last_col = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A{start_row}:{last_col}{start_row + max(len(rows), 1)}"


def _autosize(ws, min_width=8, max_width=45):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            text = cell.value.strftime(DT_FORMAT) if isinstance(cell.value, datetime) else str(cell.value)
            longest = max(len(line) for line in text.split("\n"))
            widths[cell.column_letter] = max(widths.get(cell.column_letter, 0), longest)
    for col, w in widths.items():
        ws.column_dimensions[col].width = max(min_width, min(max_width, w + 2))


SUMMARY_HEADERS = [
    "#", "Sheet", "Status", "Note", "File number", "Date", "Area", "Exact Area",
    "Type of Aircraft", "No of Sorties", "ICAO", "TAN", "Window (IST)", "Window (CST)",
    "Pings", "First seen (IST)", "Last seen (IST)", "Coverage %", "Largest gap (min)",
    "Alt min", "Alt max", "Speed avg", "Speed max", "Median dist to reported track (km)",
    "Max dist (km)", "Position check", "ID conflicts", "Incomplete pings",
]
PING_HEADERS = [
    "DATE/TIME (CST)", "DATE/TIME (IST)", "GAP (min)", "WINDOW", "MATCHED ON", "TAN", "ICAO",
    "LATITUDE", "LONGITUDE", "LAT (deg)", "LON (deg)", "HDG", "SPED", "ALT",
    "DIST TO REPORTED TRACK (km)", "SOURCE", "ASCII FILE", "FLAGS",
]


def process_files(gt_file, raw_file, output_file, progress=None):
    """gt_file: Airtrack workbook (Excel/CSV). raw_file: one path or a list of ASCII files.

    progress: optional callable(fraction 0..1, message), called from this thread.
    """
    report = progress or (lambda fraction, message: None)
    report(0.02, "Reading Airtrack workbook...")
    ref_df = next(iter(read_tables(gt_file).values()))
    ref_df = ref_df.dropna(how="all").reset_index(drop=True)
    ref_df, _ = normalize_columns(ref_df, REF_REQUIRED, REF_OPTIONAL, "Airtrack workbook")
    report(0.08, "Reading and merging ASCII files...")
    ascii_df, qa = load_ascii(raw_file)

    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    summary_rows, used = [], {"Summary", "Data Quality"}
    result = ProcessResult(output_file=str(output_file),
                           statuses={s: 0 for s in STATUS_FILLS})

    total = len(ref_df)
    for n, ref in enumerate(ref_df.to_dict("records"), 1):
        report(0.2 + 0.7 * (n - 1) / max(total, 1), f"Matching RFI row {n} of {total}...")
        fields, pings = match_row(ref, ascii_df)
        result.statuses[fields["Status"]] += 1
        row = {
            "#": n, "File number": _clean(ref["file_no"]), "Date": _clean(ref["date"]),
            "Area": _clean(ref["area"]), "Exact Area": _clean(ref["exact_area"]),
            "Type of Aircraft": _clean(ref["aircraft"]), "No of Sorties": _clean(ref["sorties"]),
            "ICAO": ", ".join(clean_id_list(ref["icao"])) or None,
            "TAN": ", ".join(clean_id_list(ref["tan"])) or None,
            **fields,
        }
        if pings:
            name = _sheet_name(n, clean_id_list(ref["icao"]), clean_id_list(ref["tan"]), used)
            row["Sheet"] = name
            ws = wb.create_sheet(name)
            context = [
                ("RFI row", n), ("File number", row["File number"]), ("Status", row["Status"]),
                ("Note", row["Note"] or None), ("Area / Exact area",
                 " / ".join(str(v) for v in (row["Area"], row["Exact Area"]) if v) or None),
                ("Aircraft", row["Type of Aircraft"]), ("ICAO", row["ICAO"]), ("TAN", row["TAN"]),
                ("Window (IST)", row["Window (IST)"]), ("Window (CST)", row["Window (CST)"]),
                ("Pings", len(pings)), ("Position check", row["Position check"]),
            ]
            for i, (label, value) in enumerate(context, 1):
                ws.cell(row=i, column=1, value=label).font = LABEL_FONT
                ws.cell(row=i, column=2, value=value)
            ws.cell(row=3, column=2).fill = STATUS_FILLS[row["Status"]]
            back = ws.cell(row=1, column=4, value="← Back to Summary")
            back.hyperlink, back.font = "#'Summary'!A1", Font(color="0563C1", underline="single")
            table_row = len(context) + 2
            _write_table(ws, table_row, PING_HEADERS, pings)
            ws.freeze_panes = ws.cell(row=table_row + 1, column=2)
            _autosize(ws)
            ws.column_dimensions["A"].width = 20
            result.sheets += 1
        summary_rows.append(row)

    report(0.92, "Writing report...")
    result.rows = summary_rows
    _write_table(ws_sum, 1, SUMMARY_HEADERS, summary_rows)
    for r_i, row in enumerate(summary_rows, 2):
        ws_sum.cell(row=r_i, column=3).fill = STATUS_FILLS[row["Status"]]
        if row.get("Sheet"):
            link = ws_sum.cell(row=r_i, column=2)
            link.hyperlink = f"#'{row['Sheet']}'!A1"
            link.font = Font(color="0563C1", underline="single")
        check = ws_sum.cell(row=r_i, column=SUMMARY_HEADERS.index("Position check") + 1)
        if check.value == "Deviates":
            check.fill = STATUS_FILLS[STATUS_NOT_FOUND]
    ws_sum.freeze_panes = "D2"
    ws_sum.row_dimensions[1].height = 45
    _autosize(ws_sum, max_width=40)

    _write_quality_sheet(wb.create_sheet("Data Quality"), gt_file, ref_df, qa)
    wb.save(output_file)
    report(1.0, "Done")
    return result


def _write_quality_sheet(ws, gt_file, ref_df, qa):
    lines = [
        ("Airtrack file", Path(gt_file).name), ("RFI rows", len(ref_df)), (None, None),
        ("ASCII sources", None),
        *[(f"   {label}", f"{rows} rows" + (f", {skipped} unusable lines skipped" if skipped else ""))
          for label, rows, skipped in qa["sources"]],
        ("ASCII rows read", qa["rows_read"]),
        ("Duplicate rows removed", qa["duplicates_removed"]),
        ("Rows with unreadable time", qa["unreadable_time"]),
        ("Rows with no TAN and no ICAO", qa["no_id"]),
        ("Usable rows (time + an ID)", qa["usable_rows"]), (None, None),
        ("Noise markers (----, ====, ####) by column", None),
        *[(f"   {col}", count) for col, count in qa["noise_by_column"].items()], (None, None),
        ("Rules", None),
        ("   Time zone", "CST = IST + 2h30m; windows crossing midnight roll to the next day"),
        ("   Match", "ping TAN in the RFI TAN list OR ping ICAO in the RFI ICAO list"),
        ("   Window", "Appeared-Disappeared time; if no ping inside, pings within ±1h (status 'Margin only')"),
        ("   Position check", f"median distance to the reported coordinates ≤ {POSITION_TOLERANCE_KM} km = Consistent"),
        ("   Noise", "noise markers are blanked; affected pings are listed in FLAGS"),
    ]
    for i, (label, value) in enumerate(lines, 1):
        if label:
            ws.cell(row=i, column=1, value=label).font = LABEL_FONT if not label.startswith("   ") else Font()
        if value is not None:
            ws.cell(row=i, column=2, value=value)
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 80
