from pathlib import Path
from datetime import datetime
import math
import pandas as pd
from rb_fit_compat_v1 import FitFile


RIDES_CSV = Path(
    r"C:\Users\thijs\garmin-project\data\output\rides.csv"
)

OUTPUT_XLSX = Path(
    r"C:\Users\thijs\garmin-project\data\output\rides_combined.xlsx"
)

METRICS_CACHE_CSV = Path(
    r"C:\Users\thijs\garmin-project\data\output\rides_moving_metrics.csv"
)

FIT_DIR = Path(
    r"C:\Users\thijs\garmin-project\fit_files\output\selected_data"
)

REBUILD_FROM_SCRATCH = False

EXCLUDED_SUBSPORTS = {"indoor_cycling", "spinning"}
EXCLUDED_SPORTS = {"ice_skating"}

MIN_MOVING_SPEED_MPS = 0.1389  # 0.5 km/h
MIN_MOVING_DISTANCE_DELTA_M = 0.25
MAX_GAP_SECONDS = 30


METRIC_COLUMNS = [
    "file_name",
    "file_signature",
    "file_size_bytes",
    "modified_time_ns",
    "metrics_processed_at",
    "fit_sport_session",
    "fit_sub_sport_session",
    "total_distance_m_session",
    "enhanced_avg_speed_mps_session",
    "avg_speed_mps_session",
    "moving_time_estimated_seconds",
    "moving_avg_speed_estimated_kmh",
]


def seconds_to_hms(seconds):
    if seconds is None or pd.isna(seconds):
        return ""

    total_seconds = int(round(float(seconds)))
    hours = total_seconds // 3600
    minutes = (total_seconds % 3600) // 60
    secs = total_seconds % 60

    return f"{hours:02d}:{minutes:02d}:{secs:02d}"


def get_field(message, field_name):
    for field in message:
        if field.name == field_name:
            return field.value
    return None


def file_signature(file_path: Path) -> str:
    stat = file_path.stat()
    return f"{file_path.name}|{stat.st_size}|{stat.st_mtime_ns}"


_RIDES_AVG_SPEED_MPS_BY_FILE = None


def get_rides_avg_speed_mps(file_name):
    global _RIDES_AVG_SPEED_MPS_BY_FILE

    if _RIDES_AVG_SPEED_MPS_BY_FILE is None:
        _RIDES_AVG_SPEED_MPS_BY_FILE = {}

        if RIDES_CSV.exists():
            try:
                rides = pd.read_csv(RIDES_CSV)

                if "file_name" in rides.columns and "avg_speed_kmh" in rides.columns:
                    source = rides[["file_name", "avg_speed_kmh"]].copy()

                    source["file_name"] = (
                        source["file_name"]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                    )

                    source["avg_speed_kmh"] = pd.to_numeric(
                        source["avg_speed_kmh"],
                        errors="coerce",
                    )

                    source = source[
                        source["file_name"].ne("")
                        & source["avg_speed_kmh"].notna()
                        & source["avg_speed_kmh"].gt(0)
                    ]

                    _RIDES_AVG_SPEED_MPS_BY_FILE = dict(
                        zip(
                            source["file_name"],
                            source["avg_speed_kmh"] / 3.6,
                        )
                    )

            except Exception as e:
                print(f"[RIDES AVG SPEED FALLBACK FAILED] {e}")

    return _RIDES_AVG_SPEED_MPS_BY_FILE.get(str(file_name).strip())


def empty_metric_result(file_name, file_path=None):
    result = {
        "file_name": str(file_name),
        "file_signature": None,
        "file_size_bytes": None,
        "modified_time_ns": None,
        "metrics_processed_at": datetime.now().isoformat(timespec="seconds"),
        "fit_sport_session": None,
        "fit_sub_sport_session": None,
        "total_distance_m_session": None,
        "enhanced_avg_speed_mps_session": None,
        "avg_speed_mps_session": None,
        "moving_time_estimated_seconds": None,
        "moving_avg_speed_estimated_kmh": None,
    }

    if file_path is not None and file_path.exists():
        stat = file_path.stat()
        result["file_signature"] = file_signature(file_path)
        result["file_size_bytes"] = stat.st_size
        result["modified_time_ns"] = stat.st_mtime_ns

    return result


def extract_moving_metrics(file_name):
    file_path = FIT_DIR / str(file_name)

    result = empty_metric_result(file_name, file_path)

    if not file_path.exists():
        print(f"[MISSING FIT] {file_name}")
        return result

    try:
        fitfile = FitFile(str(file_path))
        fitfile.parse()

        session_msg = None

        for message in fitfile.get_messages("session"):
            session_msg = message
            break

        if session_msg is None:
            print(f"[NO SESSION] {file_name}")
            return result

        sport = get_field(session_msg, "sport")
        sub_sport = get_field(session_msg, "sub_sport")
        total_distance = get_field(session_msg, "total_distance")
        enhanced_avg_speed = get_field(session_msg, "enhanced_avg_speed")
        avg_speed = get_field(session_msg, "avg_speed")

        result["fit_sport_session"] = str(sport) if sport is not None else None
        result["fit_sub_sport_session"] = str(sub_sport) if sub_sport is not None else None
        result["total_distance_m_session"] = (
            float(total_distance) if total_distance is not None else None
        )
        result["enhanced_avg_speed_mps_session"] = (
            float(enhanced_avg_speed) if enhanced_avg_speed is not None else None
        )
        result["avg_speed_mps_session"] = (
            float(avg_speed) if avg_speed is not None else None
        )

        sport_str = str(sport) if sport is not None else ""
        sub_sport_str = str(sub_sport) if sub_sport is not None else ""

        if sport_str in EXCLUDED_SPORTS or sub_sport_str in EXCLUDED_SUBSPORTS:
            return result

        prev_ts = None
        prev_distance = None
        moving_seconds = 0.0

        for msg in fitfile.get_messages("record"):
            ts = get_field(msg, "timestamp")
            speed = get_field(msg, "enhanced_speed")
            distance = get_field(msg, "distance")

            if speed is None:
                speed = get_field(msg, "speed")

            if ts is None:
                continue

            if prev_ts is not None:
                delta = (ts - prev_ts).total_seconds()

                if delta > 0 and delta <= MAX_GAP_SECONDS:
                    speed_moving = False
                    distance_moving = False

                    if speed is not None:
                        try:
                            speed_moving = float(speed) >= MIN_MOVING_SPEED_MPS
                        except (TypeError, ValueError):
                            speed_moving = False

                    if distance is not None and prev_distance is not None:
                        try:
                            distance_moving = (
                                float(distance) - float(prev_distance)
                            ) >= MIN_MOVING_DISTANCE_DELTA_M
                        except (TypeError, ValueError):
                            distance_moving = False

                    if speed_moving or distance_moving:
                        moving_seconds += delta

            prev_ts = ts

            if distance is not None:
                prev_distance = distance

        session_speed_candidates = []

        for candidate_speed in [
            avg_speed,
            enhanced_avg_speed,
        ]:
            if candidate_speed is None:
                continue

            try:
                candidate_speed = float(candidate_speed)
            except (TypeError, ValueError):
                continue

            if candidate_speed > 0:
                session_speed_candidates.append(candidate_speed)

        session_speed = None

        if session_speed_candidates:
            session_speed = min(session_speed_candidates)

        rides_avg_speed = get_rides_avg_speed_mps(file_name)

        fallback_speed = None

        for candidate_speed in [
            session_speed,
            rides_avg_speed,
        ]:
            if candidate_speed is None:
                continue

            try:
                candidate_speed = float(candidate_speed)
            except (TypeError, ValueError):
                continue

            if candidate_speed > 0:
                if fallback_speed is None:
                    fallback_speed = candidate_speed
                else:
                    fallback_speed = min(fallback_speed, candidate_speed)

        if moving_seconds > 0:
            result["moving_time_estimated_seconds"] = float(moving_seconds)

            if total_distance is not None and float(total_distance) > 0:
                moving_avg_speed_mps = float(total_distance) / float(moving_seconds)

                if (
                    fallback_speed is not None
                    and moving_avg_speed_mps > fallback_speed * 1.15
                ):
                    moving_avg_speed_mps = fallback_speed
                    moving_seconds = float(total_distance) / fallback_speed

                    result["moving_time_estimated_seconds"] = float(moving_seconds)

                result["moving_avg_speed_estimated_kmh"] = moving_avg_speed_mps * 3.6

        elif (
            session_speed is not None
            and total_distance is not None
            and float(total_distance) > 0
        ):
            moving_seconds = float(total_distance) / session_speed

            result["moving_time_estimated_seconds"] = float(moving_seconds)
            result["moving_avg_speed_estimated_kmh"] = session_speed * 3.6

        return result

    except Exception as e:
        print(f"[FAILED] {file_name}: {e}")
        return result


def load_metrics_cache():
    if REBUILD_FROM_SCRATCH:
        return pd.DataFrame(columns=METRIC_COLUMNS)

    if not METRICS_CACHE_CSV.exists():
        return pd.DataFrame(columns=METRIC_COLUMNS)

    cache = pd.read_csv(METRICS_CACHE_CSV)

    for column in METRIC_COLUMNS:
        if column not in cache.columns:
            cache[column] = None

    return cache[METRIC_COLUMNS]


def build_current_file_index(file_names):
    rows = []

    for file_name in file_names:
        file_path = FIT_DIR / str(file_name)

        if not file_path.exists():
            rows.append(
                {
                    "file_name": str(file_name),
                    "current_signature": None,
                    "exists": False,
                }
            )
            continue

        rows.append(
            {
                "file_name": str(file_name),
                "current_signature": file_signature(file_path),
                "exists": True,
            }
        )

    return pd.DataFrame(rows)


def determine_files_to_process(rides, cache):
    current_files = build_current_file_index(rides["file_name"].astype(str).unique())

    if cache.empty:
        cached_signatures = pd.DataFrame(columns=["file_name", "file_signature"])
    else:
        cached_signatures = cache[["file_name", "file_signature"]].copy()
        cached_signatures["file_name"] = cached_signatures["file_name"].astype(str)

    check = current_files.merge(
        cached_signatures,
        on="file_name",
        how="left",
    )

    needs_processing = check[
        (check["exists"] == True)
        & (
            check["file_signature"].isna()
            | (check["current_signature"] != check["file_signature"])
        )
    ]

    return needs_processing["file_name"].tolist()


def update_metrics_cache(cache, new_metric_rows):
    if not new_metric_rows:
        return cache

    new_metrics = pd.DataFrame(new_metric_rows)

    for column in METRIC_COLUMNS:
        if column not in new_metrics.columns:
            new_metrics[column] = None

    new_metrics = new_metrics[METRIC_COLUMNS]

    if cache.empty:
        updated = new_metrics
    else:
        replaced_files = set(new_metrics["file_name"].astype(str))
        cache = cache[~cache["file_name"].astype(str).isin(replaced_files)]
        updated = pd.concat([cache, new_metrics], ignore_index=True)

    updated = updated.drop_duplicates(
        subset=["file_name"],
        keep="last",
    )

    return updated[METRIC_COLUMNS]


def add_derived_columns(rides):
    rides["moving_time_estimated_hms"] = rides[
        "moving_time_estimated_seconds"
    ].apply(seconds_to_hms)

    rides["moving_time_final_seconds"] = pd.to_numeric(
        rides["moving_time_estimated_seconds"],
        errors="coerce",
    )

    rides["moving_time_final_hms"] = rides[
        "moving_time_final_seconds"
    ].apply(seconds_to_hms)

    rides["moving_time_source"] = ""

    rides.loc[
        rides["moving_time_final_seconds"].notna(),
        "moving_time_source",
    ] = "estimated_from_records"

    rides["enhanced_avg_speed_kmh_session"] = pd.to_numeric(
        rides["enhanced_avg_speed_mps_session"],
        errors="coerce",
    ) * 3.6

    rides["avg_speed_kmh_session"] = pd.to_numeric(
        rides["avg_speed_mps_session"],
        errors="coerce",
    ) * 3.6

    rides["total_distance_km_session"] = pd.to_numeric(
        rides["total_distance_m_session"],
        errors="coerce",
    ) / 1000

    return rides


def reorder_columns(rides):
    preferred_cols = [
        "file_name",
        "start_time",
        "end_time",
        "sport",
        "sub_sport",
        "device_manufacturer",
        "device_product_raw",
        "device_label",
        "fit_sport_session",
        "fit_sub_sport_session",
        "distance_km",
        "total_distance_km_session",
        "elapsed_time_min",
        "timer_time_min",
        "avg_speed_kmh",
        "enhanced_avg_speed_kmh_session",
        "avg_speed_kmh_session",
        "moving_avg_speed_estimated_kmh",
        "avg_heart_rate",
        "max_heart_rate",
        "avg_power",
        "max_power",
        "normalized_power",
        "intensity_factor",
        "training_stress_score",
        "avg_cadence",
        "max_cadence",
        "total_ascent_m",
        "total_descent_m",
        "total_calories",
        "total_work_kj",
        "moving_time_estimated_seconds",
        "moving_time_estimated_hms",
        "moving_time_final_seconds",
        "moving_time_final_hms",
        "moving_time_source",
        "has_power",
        "has_heart_rate",
        "has_cadence",
    ]

    existing_cols = [c for c in preferred_cols if c in rides.columns]
    remaining_cols = [c for c in rides.columns if c not in existing_cols]

    return rides[existing_cols + remaining_cols]


def main():
    if not RIDES_CSV.exists():
        raise FileNotFoundError(f"rides.csv niet gevonden: {RIDES_CSV}")

    FIT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    METRICS_CACHE_CSV.parent.mkdir(parents=True, exist_ok=True)

    if REBUILD_FROM_SCRATCH and METRICS_CACHE_CSV.exists():
        METRICS_CACHE_CSV.unlink()
        print("[REBUILD] Bestaande moving metrics cache verwijderd.")

    rides = pd.read_csv(RIDES_CSV)

    if "file_name" not in rides.columns:
        raise RuntimeError("Kolom 'file_name' ontbreekt in rides.csv.")

    rides["file_name"] = rides["file_name"].astype(str)

    cache = load_metrics_cache()

    files_to_process = determine_files_to_process(rides, cache)

    print(f"Totaal rijen in rides.csv: {len(rides)}")
    print(f"Unieke FIT-bestanden in rides.csv: {rides['file_name'].nunique()}")
    print(f"Nieuwe of gewijzigde FIT-bestanden voor moving metrics: {len(files_to_process)}")

    new_metric_rows = []

    for i, file_name in enumerate(files_to_process, start=1):
        if i % 100 == 0:
            print(f"Moving metrics verwerkt: {i}/{len(files_to_process)}")

        new_metric_rows.append(extract_moving_metrics(file_name))

    cache = update_metrics_cache(cache, new_metric_rows)
    cache.to_csv(METRICS_CACHE_CSV, index=False, encoding="utf-8")

    metric_cols_for_merge = [
        c for c in METRIC_COLUMNS
        if c not in {"file_size_bytes", "modified_time_ns", "metrics_processed_at"}
    ]

    rides = rides.merge(
        cache[metric_cols_for_merge],
        on="file_name",
        how="left",
    )

    rides = add_derived_columns(rides)
    rides = reorder_columns(rides)

    rides.to_excel(OUTPUT_XLSX, index=False)

    total_estimated = int(rides["moving_time_estimated_seconds"].notna().sum())

    print()
    print(f"Klaar: {OUTPUT_XLSX}")
    print(f"Metrics cache: {METRICS_CACHE_CSV}")
    print(f"Totaal rijen in rides: {len(rides)}")
    print(f"Nieuwe/geüpdatete metrics deze run: {len(new_metric_rows)}")
    print(f"Rijen met estimated moving time: {total_estimated}")
    print(f"Snelheidsdrempel: {round(MIN_MOVING_SPEED_MPS * 3.6, 2)} km/h")
    print(f"Max gap: {MAX_GAP_SECONDS} sec")


if __name__ == "__main__":
    main()