#controleert welke FIT-bestanden bruikbaar zijn en maakt een auditoverzicht.# 

from pathlib import Path
from rb_fit_compat_v1 import FitFile
import csv

SOURCE_DIR = Path(
    r"C:\Users\thijs\garmin-project\fit_files\input"
)
OUTPUT_CSV = Path(
    r"C:\Users\thijs\garmin-project\data\output\fit_audit.csv"
)

ALLOWED_SPORTS = {
    "cycling",
    "biking",
    "bike",
    "road_biking",
    "virtual_ride",
    "indoor_cycling",
    "mountain_biking",
    "walking",
    "hiking",
}


def get_field(message, field_name):
    for field in message:
        if field.name == field_name:
            return field.value
    return None


def classify_row(
    sport,
    total_distance,
    total_timer_time,
    record_count,
    session_count,
    parse_ok,
    error_text,
):
    if not parse_ok:
        msg = (error_text or "").lower()
        likely_repairable_signals = [
            "crc",
            "header",
            "unexpected eof",
            "definition",
            "data size",
            "invalid",
            "malformed",
        ]
        if any(signal in msg for signal in likely_repairable_signals):
            return "repair"
        return "unknown"

    sport_ok = sport is not None and str(sport).lower() in ALLOWED_SPORTS
    has_distance = total_distance is not None and float(total_distance) > 1000
    has_duration = total_timer_time is not None and float(total_timer_time) > 300
    has_records = record_count > 20
    has_session = session_count > 0

    if sport_ok:
        return "keep"

    if has_session and has_records and (has_distance or has_duration):
        return "keep"

    if has_session or has_records:
        return "unknown"

    return "reject"


def audit_fit_file(file_path: Path):
    file_size_bytes = file_path.stat().st_size
    file_size_kb = round(file_size_bytes / 1024, 1)

    row = {
        "file_name": file_path.name,
        "full_path": str(file_path),
        "file_size_bytes": file_size_bytes,
        "file_size_kb": file_size_kb,
        "parse_ok": False,
        "classification": "unknown",
        "sport": None,
        "sub_sport": None,
        "start_time": None,
        "total_distance": None,
        "total_timer_time": None,
        "record_count": 0,
        "session_count": 0,
        "error": "",
    }

    try:
        fitfile = FitFile(str(file_path))
        fitfile.parse()

        sport = None
        sub_sport = None
        start_time = None
        total_distance = None
        total_timer_time = None
        record_count = 0
        session_count = 0

        for message in fitfile.get_messages():
            if message.name == "session":
                session_count += 1
                sport = get_field(message, "sport") or sport
                sub_sport = get_field(message, "sub_sport") or sub_sport
                start_time = get_field(message, "start_time") or start_time
                total_distance = get_field(message, "total_distance") or total_distance
                total_timer_time = get_field(message, "total_timer_time") or total_timer_time
            elif message.name == "record":
                record_count += 1

        row.update(
            {
                "parse_ok": True,
                "sport": sport,
                "sub_sport": sub_sport,
                "start_time": start_time,
                "total_distance": total_distance,
                "total_timer_time": total_timer_time,
                "record_count": record_count,
                "session_count": session_count,
            }
        )

        row["classification"] = classify_row(
            sport=sport,
            total_distance=total_distance,
            total_timer_time=total_timer_time,
            record_count=record_count,
            session_count=session_count,
            parse_ok=True,
            error_text="",
        )

    except Exception as e:
        row["error"] = str(e)
        row["classification"] = classify_row(
            sport=None,
            total_distance=None,
            total_timer_time=None,
            record_count=0,
            session_count=0,
            parse_ok=False,
            error_text=str(e),
        )

    return row


def main():
    fit_files = sorted(SOURCE_DIR.rglob("*.fit"))
    print(f"Gevonden FIT-bestanden: {len(fit_files)}")

    OUTPUT_CSV.parent.mkdir(parents=True, exist_ok=True)

    fieldnames = [
        "file_name",
        "full_path",
        "file_size_bytes",
        "file_size_kb",
        "parse_ok",
        "classification",
        "sport",
        "sub_sport",
        "start_time",
        "total_distance",
        "total_timer_time",
        "record_count",
        "session_count",
        "error",
    ]

    counts = {"keep": 0, "repair": 0, "reject": 0, "unknown": 0}

    with OUTPUT_CSV.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()

        for file_path in fit_files:
            row = audit_fit_file(file_path)
            writer.writerow(row)
            counts[row["classification"]] = counts.get(row["classification"], 0) + 1

    print(f"CSV geschreven naar: {OUTPUT_CSV}")
    print("Samenvatting:")
    for key in ["keep", "repair", "unknown", "reject"]:
        print(f"  {key}: {counts.get(key, 0)}")


if __name__ == "__main__":
    main()