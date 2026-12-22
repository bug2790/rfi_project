"""Generate deterministic test inputs for the RFI-Flight ASCII Processor.

Writes, into data/test/inputs/:
  airtrack_test.xlsx        Airtrack (RFI) workbook, one row per scenario
  ascii_test.xlsx           ASCII workbook split over 3 sheets (= 3 recorded files),
                            with some pings recorded twice (duplicates)
  expected_results.json     expected Status and ping count per RFI row

Headers match the real workbooks (airtrack_data.xlsx, merged_ascii_data.xlsx).
Timing rule: CST = IST + 2h30m.

Usage:  python data/test/generate_test_inputs.py
"""

import json
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

SEED = 42
BASE_DATE = datetime(2025, 11, 29)
IST_TO_CST = timedelta(hours=2, minutes=30)
MARGIN = timedelta(hours=1)
NOISE = ["----", "====", "####"]
NUM_ASCII_SHEETS = 3
NUM_BACKGROUND_FLIGHTS = 60
BACKGROUND_PINGS = 40
DUPLICATED_PINGS = 12

OUT_DIR = Path(__file__).resolve().parent / "inputs"
rng = random.Random(SEED)

# One RFI row per scenario.
#   start/end : IST as written in the Airtrack sheet (int or free text)
#   icao/tan  : as written in the Airtrack sheet ("" = blank)
#   ping_ids  : IDs the ASCII pings carry (list = alternate between them), None = no pings
#   inside / buffer / outside : pings inside the window, within the 1h margin, 2-3.5h after
SCENARIOS = [
    {"name": "TAN only, ICAO blank (+ duplicated pings)", "area": "Ngari Area",
     "start": 1659, "end": 1937, "icao": "", "tan": "5533",
     "ping_ids": {"TAN": "5533", "ICAO": ""}, "inside": 40, "outside": 15, "duplicate": True},
    {"name": "ICAO only, TAN blank", "area": "Hotan Area",
     "start": 1111, "end": 1354, "icao": "3845", "tan": "",
     "ping_ids": {"TAN": "7001", "ICAO": "3845"}, "inside": 35, "outside": 10},
    {"name": "Both ICAO and TAN", "area": "Lhasa Area",
     "start": 900, "end": 1045, "icao": "4769", "tan": "6179",
     "ping_ids": {"TAN": "6179", "ICAO": "4769"}, "inside": 30, "outside": 10},
    {"name": "Multiple ICAO codes in one cell", "area": "Ngari Area",
     "start": 1400, "end": 1530, "icao": "2201, 2202", "tan": "",
     "ping_ids": [{"TAN": "7101", "ICAO": "2201"}, {"TAN": "7102", "ICAO": "2202"}],
     "inside": 30, "outside": 8},
    {"name": "Early morning, 3-digit IST time (448)", "area": "Lhasa Area",
     "start": 448, "end": 626, "icao": "", "tan": "5522",
     "ping_ids": {"TAN": "5522", "ICAO": ""}, "inside": 25, "outside": 8},
    {"name": "Times written as free text", "area": "Hotan Area",
     "start": "approx 1215 hrs", "end": "1250/1310", "icao": "", "tan": "8003",
     "ping_ids": {"TAN": "8003", "ICAO": ""}, "inside": 20, "outside": 6,
     "effective_start": 1215, "effective_end": 1310},
    {"name": "Crosses midnight in CST (2043-2303 IST)", "area": "Ngari Area",
     "start": 2043, "end": 2303, "icao": "7876", "tan": "6548",
     "ping_ids": {"TAN": "6548", "ICAO": "7876"}, "inside": 45, "outside": 0},
    {"name": "Only pings within the 1h margin", "area": "Ngari Area",
     "start": 1500, "end": 1600, "icao": "", "tan": "6644",
     "ping_ids": {"TAN": "6644", "ICAO": ""}, "inside": 0, "buffer": 12, "outside": 6},
    {"name": "IDs seen, but far outside the window", "area": "Hotan Area",
     "start": 600, "end": 700, "icao": "", "tan": "4187",
     "ping_ids": {"TAN": "4187", "ICAO": ""}, "inside": 0, "outside": 10},
    {"name": "No matching pings at all", "area": "Lhasa Area",
     "start": 1000, "end": 1100, "icao": "9999", "tan": "9998",
     "ping_ids": None, "inside": 0, "outside": 0},
    {"name": "Blank ICAO and TAN", "area": "Hotan Area",
     "start": 1300, "end": 1400, "icao": "", "tan": "",
     "ping_ids": None, "inside": 0, "outside": 0},
]

AIRCRAFT = ["01 x Y-8 Transporter", "01 x PLAAF Aircraft", "01 x Unidentified UAV"]
HEADINGS = ["N", "S", "E", "W", "NE", "NW", "SE", "SW"]


def hhmm_to_dt(hhmm):
    hhmm = int(hhmm)
    return BASE_DATE.replace(hour=hhmm // 100, minute=hhmm % 100)


def dms(deg, is_lat):
    d = int(deg)
    m = int((deg - d) * 60)
    s = int(((deg - d) * 60 - m) * 60)
    return f"{d:02d}{m:02d}{s:02d}N" if is_lat else f"{d:03d}{m:02d}{s:02d}E"


def maybe_noise(value, p=0.08):
    return rng.choice(NOISE) if rng.random() < p else value


def ping(ist_time, tan, icao, base_lat, base_lon):
    return {
        "SOURCE": rng.randint(100000, 999999),
        "TIME (CST)": maybe_noise((ist_time + IST_TO_CST).strftime("%H:%M:%S")),
        "TAN": (maybe_noise(tan) if tan else None),
        "ICAO": (maybe_noise(icao) if icao else None),
        "LATITUDE": maybe_noise(dms(base_lat + rng.uniform(-1.5, 1.5), True), 0.05),
        "LONGITUDE": maybe_noise(dms(base_lon + rng.uniform(-1.5, 1.5), False), 0.05),
        "HDG": maybe_noise(str(rng.randint(0, 359))),
        "SPED": maybe_noise(str(rng.randint(200, 900))),
        "ALT": maybe_noise(str(rng.randint(10000, 40000))),
    }


def between(a, b):
    return a + timedelta(seconds=rng.randint(0, max(0, int((b - a).total_seconds()))))


def build():
    ref_rows, ascii_rows, expected, duplicates = [], [], [], []
    reserved = set()
    for sc in SCENARIOS:
        for key in ("icao", "tan"):
            reserved.update(p.strip() for p in sc[key].split(",") if p.strip())
        ids = sc["ping_ids"]
        for d in ids if isinstance(ids, list) else ([ids] if ids else []):
            reserved.update(v for v in d.values() if v)

    for n, sc in enumerate(SCENARIOS, 1):
        base_lat, base_lon = rng.uniform(28, 40), rng.uniform(78, 92)
        ref_rows.append({
            "Date": BASE_DATE.strftime("%d/%m/%Y"),
            "Area": sc["area"],
            "No of Sorties": rng.randint(1, 4),
            "Type of Aircraft": rng.choice(AIRCRAFT),
            "Appeared at the time in IST": sc["start"],
            "Disappeared at the time in IST": sc["end"],
            "Coordinates": "\n".join(
                f"{dms(base_lat + rng.uniform(-1, 1), True)} {dms(base_lon + rng.uniform(-1, 1), False)}"
                for _ in range(4)),
            "Exact Area": f"{rng.choice(HEADINGS)} of {sc['area'].split()[0]}",
            "ICAO": sc["icao"] or None,
            "TAN": sc["tan"] or None,
            "File number": f"K-{rng.randint(1_000_000, 9_999_999)}_{rng.randint(1000, 9999)}",
        })

        start = hhmm_to_dt(sc.get("effective_start", sc["start"]))
        end = hhmm_to_dt(sc.get("effective_end", sc["end"]))
        if end <= start:
            end += timedelta(days=1)
        ids = sc["ping_ids"]
        cycle = ids if isinstance(ids, list) else [ids]
        generated = []                         # (row, true IST datetime)

        def add(count, a, b):
            for i in range(count):
                d, t = cycle[i % len(cycle)], between(a, b)
                generated.append((ping(t, d["TAN"], d["ICAO"], base_lat, base_lon), t))

        if ids:
            add(sc["inside"], start, end)
            nb = sc.get("buffer", 0)
            add(nb // 2, start - timedelta(minutes=55), start - timedelta(minutes=5))
            add(nb - nb // 2, end + timedelta(minutes=5), end + timedelta(minutes=55))
            add(sc["outside"], end + timedelta(hours=2), end + timedelta(hours=3, minutes=30))
        ascii_rows.extend(r for r, _ in generated)
        if sc.get("duplicate"):
            duplicates.extend(dict(r) for r, _ in generated[:DUPLICATED_PINGS])

        # expected result (CST windows, noise-blanked IDs and times never match)
        codes = [p.strip() for p in sc["icao"].split(",") if p.strip()]
        tracks = [p.strip() for p in sc["tan"].split(",") if p.strip()]
        s_cst, e_cst = start + IST_TO_CST, end + IST_TO_CST
        times = [t + IST_TO_CST for r, t in generated
                 if (r["ICAO"] in codes or r["TAN"] in tracks) and r["TIME (CST)"] not in NOISE]
        strict = [t for t in times if s_cst <= t <= e_cst]
        margin = [t for t in times if s_cst - MARGIN <= t <= e_cst + MARGIN]
        if not codes and not tracks:
            status, pings = "Skipped", 0
        elif strict:
            status, pings = "Found", len(strict)
        elif margin:
            status, pings = "Margin only", len(margin)
        else:
            status, pings = "Not found", 0
        expected.append({"row": n, "scenario": sc["name"], "ICAO": sc["icao"], "TAN": sc["tan"],
                         "window_cst": f"{s_cst:%d/%m %H:%M} - {e_cst:%d/%m %H:%M}",
                         "expected_status": status, "expected_pings": pings})

    for _ in range(NUM_BACKGROUND_FLIGHTS):
        while True:
            tan = str(rng.randint(1000, 9999))
            icao = str(rng.randint(1000, 9999)) if rng.random() > 0.25 else ""
            if tan not in reserved and icao not in reserved:
                break
        t0 = BASE_DATE.replace(hour=rng.randint(0, 20), minute=rng.randint(0, 59))
        lat, lon = rng.uniform(10, 50), rng.uniform(60, 110)
        for _ in range(BACKGROUND_PINGS):
            ascii_rows.append(ping(t0 + timedelta(minutes=rng.randint(0, 120)), tan, icao, lat, lon))

    for _ in range(50):                        # junk rows from an unclean dump
        ascii_rows.append({k: rng.choice(NOISE) for k in ascii_rows[0]} | {"SOURCE": rng.randint(100000, 999999)})

    rng.shuffle(ascii_rows)
    return pd.DataFrame(ref_rows), pd.DataFrame(ascii_rows), pd.DataFrame(duplicates), expected


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    df_ref, df_ascii, df_dup, expected = build()
    df_ref.to_excel(OUT_DIR / "airtrack_test.xlsx", index=False)

    chunks = [df_ascii.iloc[i::NUM_ASCII_SHEETS] for i in range(NUM_ASCII_SHEETS)]
    chunks[-1] = pd.concat([chunks[-1], df_dup], ignore_index=True)   # same pings recorded twice
    with pd.ExcelWriter(OUT_DIR / "ascii_test.xlsx", engine="openpyxl") as w:
        for i, chunk in enumerate(chunks, 1):
            chunk.to_excel(w, sheet_name=f"ASCII_{i}", index=False)

    (OUT_DIR / "expected_results.json").write_text(json.dumps(
        {"duplicates": len(df_dup), "rows": expected}, indent=2))
    print(f"RFI rows   : {len(df_ref)} -> {OUT_DIR / 'airtrack_test.xlsx'}")
    print(f"ASCII rows : {len(df_ascii) + len(df_dup)} over {NUM_ASCII_SHEETS} sheets "
          f"({len(df_dup)} duplicates) -> {OUT_DIR / 'ascii_test.xlsx'}")


if __name__ == "__main__":
    main()
