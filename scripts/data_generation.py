import pandas as pd
import random
from datetime import datetime, timedelta

# =====================================================
# CONFIGURATION
# =====================================================

NUM_TARGET_FLIGHTS = 10
NUM_NOISE_FLIGHTS = 300
TOTAL_RAW_ROWS = 20_000

BASE_DATE = datetime(2025, 11, 29)
TIME_OFFSET = timedelta(hours=2, minutes=30)

NOISE_VALUES = ["----", "====", "####"]

REGIONS = [
    "Zone Alpha", "Zone Bravo", "Zone Charlie",
    "Zone Delta", "Zone Echo"
]

PLATFORM_TYPES = [
    "Recon Aircraft",
    "Unknown Drone",
    "Cargo Carrier",
    "Stealth Jet"
]

HEADINGS = ["N", "S", "E", "W", "NE", "NW", "SE", "SW"]

TOTAL_FLIGHTS = NUM_TARGET_FLIGHTS + NUM_NOISE_FLIGHTS
PINGS_PER_FLIGHT = TOTAL_RAW_ROWS // TOTAL_FLIGHTS


# =====================================================
# HELPER FUNCTIONS
# =====================================================

def inject_noise(value, probability=0.1):
    return random.choice(NOISE_VALUES) if random.random() < probability else value


def to_dms(deg, is_lat=True):
    d = int(deg)
    m = int((deg - d) * 60)
    s = int(((deg - d) * 60 - m) * 60)
    return f"{d:02d}{m:02d}{s:02d}{'N' if is_lat else 'E'}" \
        if is_lat else f"{d:03d}{m:02d}{s:02d}E"


def flight_time_window():
    start = BASE_DATE.replace(
        hour=random.randint(0, 20),
        minute=random.randint(0, 59)
    )
    end = start + timedelta(minutes=random.randint(45, 240))
    return start, end


def build_path(base_lat, base_lon, count=4):
    return [
        (
            base_lat + random.uniform(-1, 1),
            base_lon + random.uniform(-1, 1)
        )
        for _ in range(count)
    ]


# =====================================================
# TARGET FLIGHT GENERATION
# =====================================================

def create_target_flight():

    start_time, end_time = flight_time_window()

    has_code = random.random() > 0.25
    flight_code = str(random.randint(1000, 9999)) if has_code else "N/A"
    track_id = str(random.randint(1000, 9999))

    base_lat = random.uniform(28, 42)
    base_lon = random.uniform(75, 95)

    waypoints = build_path(base_lat, base_lon)
    path_str = "\n".join(
        f"{to_dms(lat, True)} {to_dms(lon, False)}"
        for lat, lon in waypoints
    )

    master_code = (
        f"{flight_code}, {random.randint(1000,9999)}"
        if has_code and random.random() > 0.8
        else flight_code
    )

    gt_entry = {
        "record_date": BASE_DATE.strftime("%d/%m/%Y"),
        "sector": random.choice(REGIONS),
        "mission_count": f"{random.randint(1,4):02d}",
        "platform": f"01 x {random.choice(PLATFORM_TYPES)}",
        "start_time_ist": start_time.strftime("%H%M"),
        "end_time_ist": end_time.strftime("%H%M"),
        "flight_path": path_str,
        "relative_position": f"{random.choice(HEADINGS)} of {random.choice(REGIONS).split()[1]}",
        "flight_code": master_code,
        "tracking_id": track_id,
        "case_id": f"R-{random.randint(1_000_000,9_999_999)}_{random.randint(1000,9999)}"
    }

    raw_entries = []

    for _ in range(PINGS_PER_FLIGHT):
        offset = random.randint(0, int((end_time - start_time).total_seconds()))
        ping_time = start_time + timedelta(seconds=offset)
        adjusted_time = ping_time + TIME_OFFSET

        raw_entries.append({
            "sensor_id": str(random.randint(100000, 999999)),
            "timestamp": inject_noise(adjusted_time.strftime("%H:%M:%S")),
            "tracking_id": inject_noise(track_id),
            "flight_code": inject_noise(flight_code),
            "lat": inject_noise(to_dms(base_lat + random.uniform(-1.5, 1.5), True), 0.05),
            "lon": inject_noise(to_dms(base_lon + random.uniform(-1.5, 1.5), False), 0.05),
            "heading": inject_noise(str(random.randint(0, 359))),
            "speed": inject_noise(str(random.randint(200, 900))),
            "altitude": inject_noise(str(random.randint(10_000, 40_000))),
        })

    return gt_entry, raw_entries


# =====================================================
# NOISE FLIGHT GENERATION
# =====================================================

def create_noise_flight():
    has_code = random.random() > 0.25
    flight_code = str(random.randint(1000, 9999)) if has_code else "N/A"
    track_id = str(random.randint(1000, 9999))

    start = BASE_DATE.replace(
        hour=random.randint(0, 23),
        minute=random.randint(0, 59)
    )

    base_lat = random.uniform(10, 50)
    base_lon = random.uniform(60, 110)

    rows = []
    for _ in range(PINGS_PER_FLIGHT):
        ping = start + timedelta(minutes=random.randint(0, 120))
        adjusted_time = ping + TIME_OFFSET

        rows.append({
            "sensor_id": str(random.randint(100000, 999999)),
            "timestamp": inject_noise(adjusted_time.strftime("%H:%M:%S")),
            "tracking_id": inject_noise(track_id),
            "flight_code": inject_noise(flight_code),
            "lat": inject_noise(to_dms(base_lat + random.uniform(-2,2), True)),
            "lon": inject_noise(to_dms(base_lon + random.uniform(-2,2), False)),
            "heading": inject_noise(str(random.randint(0, 359))),
            "speed": inject_noise(str(random.randint(150, 400))),
            "altitude": inject_noise(str(random.randint(5_000, 35_000))),
        })

    return rows


# =====================================================
# MAIN EXECUTION
# =====================================================

def run_simulation():
    gt_data = []
    raw_data = []

    for _ in range(NUM_TARGET_FLIGHTS):
        gt, raw = create_target_flight()
        gt_data.append(gt)
        raw_data.extend(raw)

    for _ in range(NUM_NOISE_FLIGHTS):
        raw_data.extend(create_noise_flight())

    return pd.DataFrame(raw_data), pd.DataFrame(gt_data)


if __name__ == "__main__":
    df_raw, df_gt = run_simulation()

    df_raw = df_raw.sample(frac=1).reset_index(drop=True)

    df_raw.to_excel("sensor_stream_data.xlsx", index=False)
    df_gt.to_excel("flight_reference_data.xlsx", index=False)

    print(f"Generated Raw Data: {len(df_raw)} rows")
    print(f"Generated Ground Truth: {len(df_gt)} rows")