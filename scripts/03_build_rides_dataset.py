from pathlib import Path
from datetime import datetime, timedelta
import csv
import math
import pandas as pd
from rb_fit_compat_v1 import FitFile


FIT_DIR = Path(
    r"C:\Users\thijs\garmin-project\fit_files\output\selected_data"
)

DATA_DIR = Path(
    r"C:\Users\thijs\garmin-project\data\output"
)

OUTPUT_CSV = DATA_DIR / "rides.csv"
MANIFEST_CSV = DATA_DIR / "rides_manifest.csv"

REBUILD_FROM_SCRATCH = False

GARMIN_PRODUCT_MAP = {
    "3843": "Garmin Edge 1040",
    "3990": "Garmin Forerunner 255 Music",
    "15706": "Imported Activity",
}


SPORT_SUBSPORT_OVERRIDES = {
    "thijsbroersma@gmail.com_353641178161.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_13145352919_tap-sync-12831-08f469e7cd2f3d345c73d362a2867aaf.fit": {"sport": "walking"},
    "thijsbroersma@gmail.com_1980918587.fit": {"sub_sport": "indoor_cycling"},
    "thijsbroersma@gmail.com_249102482616.fit": {"sub_sport": "road"},

    "thijsbroersma@gmail.com_344230249456.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_343438004929.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_337105632202.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_345224287041.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_343341856926.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_343083255585.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_341259989785.fit": {"sub_sport": "generic"},
    "thijsbroersma@gmail.com_342905509544.fit": {"sub_sport": "generic"},

    "thijsbroersma@gmail.com_254833477076.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_370022728906.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_319830631645.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_370577210730.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_315795189394.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_316511085259.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_183787881757.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_185088601675.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_186367352720.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_187556524923.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_188205477119.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_191703361416.fit": {"sub_sport": "road"},
    "thijsbroersma@gmail.com_5536931917.fit": {"sub_sport": "road"},
    "23214387049_ACTIVITY.fit": {"sub_sport": "road"},
    

    "thijsbroersma@gmail.com_225197814087.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_227303861307.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_165715450728.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_165983357106.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_227303869149.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_7760478133.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_226329301258.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_19456556870.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_164942315909.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_226971793065.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_229790389132.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_167932155546.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_166220381807.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_167239537635.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10496865292.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_165446813537.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10269016589.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10819008411.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_165446797640.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10269015102.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_19329533135.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10032258469.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10496864731.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10496868473.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_12190962312.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_19329533727.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_19329534878.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10496865831.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_12869684344.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_19329534271.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_10957621299.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_245671974907.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_249908338830.fit": {"sub_sport": "mountain"},
    "thijsbroersma@gmail.com_228542894289.fit": {"sub_sport": "mountain"},

    "18715460-4802-4e45-aaba-da3c1e56797e_fixed.fit": {"sub_sport": "generic"},
    "1c165554-0e1d-404c-beae-e106e6c1f048_fixed.fit": {"sub_sport": "generic"},
    "8345a1b7-4393-4f54-8ada-6b2ef09ff3ff_fixed.fit": {"sub_sport": "generic"},
}


def get_preferred_device_info(fitfile, fallback_manufacturer=None, fallback_garmin_product=None, fallback_product=None):
    """Kies het activity-hoofddevice, niet een ANT+ sensor.

    Sommige FIT-bestanden bevatten meerdere device_info messages:
    eerst de creator/local Garmin Edge, later sensoren zoals bsm/bcm/hrm.
    Voor sport/sub_sport overrides moeten we het hoofddevice gebruiken.
    """

    def make_info(manufacturer, garmin_product, product):
        manufacturer_value = clean_value(manufacturer)
        raw_product = clean_value(garmin_product) or clean_value(product)
        device_key = str(raw_product or "")
        device_label = GARMIN_PRODUCT_MAP.get(device_key, device_key)

        return {
            "device_manufacturer": manufacturer_value,
            "device_product_raw": raw_product,
            "device_label": device_label,
        }

    # 1. file_id is meestal de beste bron voor het creator-device.
    for msg in fitfile.get_messages("file_id"):
        manufacturer = get_field(msg, "manufacturer")
        garmin_product = get_field(msg, "garmin_product")
        product = get_field(msg, "product")

        raw_product = clean_value(garmin_product) or clean_value(product)

        if raw_product not in (None, "", "0"):
            return make_info(manufacturer, garmin_product, product)

    # 2. Daarna expliciet device_info met device_index=creator.
    for msg in fitfile.get_messages("device_info"):
        device_index = str(clean_value(get_field(msg, "device_index")) or "").lower()
        source_type = str(clean_value(get_field(msg, "source_type")) or "").lower()

        if device_index != "creator":
            continue

        manufacturer = get_field(msg, "manufacturer")
        garmin_product = get_field(msg, "garmin_product")
        product = get_field(msg, "product")

        raw_product = clean_value(garmin_product) or clean_value(product)

        if raw_product not in (None, "", "0"):
            return make_info(manufacturer, garmin_product, product)

    # 3. Daarna local device_info, maar geen ANT+ sensor.
    for msg in fitfile.get_messages("device_info"):
        source_type = str(clean_value(get_field(msg, "source_type")) or "").lower()

        if source_type == "antplus":
            continue

        manufacturer = get_field(msg, "manufacturer")
        garmin_product = get_field(msg, "garmin_product")
        product = get_field(msg, "product")

        raw_product = clean_value(garmin_product) or clean_value(product)

        if raw_product not in (None, "", "0"):
            return make_info(manufacturer, garmin_product, product)

    # 4. Laatste fallback: oude variabelen uit de bestaande parse.
    return make_info(fallback_manufacturer, fallback_garmin_product, fallback_product)


def apply_sport_overrides(file_name, fit_sport, fit_sub_sport, device_product_raw=""):
    fit_sport = str(fit_sport) if fit_sport is not None else ""
    fit_sub_sport = str(fit_sub_sport) if fit_sub_sport is not None else ""
    device_product_raw = (
        str(device_product_raw).strip().lower()
        if device_product_raw is not None
        else ""
    )

    final_sport = fit_sport
    final_sub_sport = fit_sub_sport

    if device_product_raw == "edge1000" and fit_sub_sport == "generic":
        final_sub_sport = "road"

    if device_product_raw == "15706" and fit_sport == "cycling":
        final_sub_sport = "road"

    override = SPORT_SUBSPORT_OVERRIDES.get(file_name, {})

    if "sport" in override:
        final_sport = override["sport"]

    if "sub_sport" in override:
        final_sub_sport = override["sub_sport"]

    return final_sport, final_sub_sport




OUTPUT_COLUMNS = [
    "file_name",
    "start_time",
    "end_time",
    "sport",
    "sub_sport",
    "device_manufacturer",
    "device_product_raw",
    "device_label",
    "distance_km",
    "elapsed_time_min",
    "timer_time_min",
    "avg_speed_kmh",
    "enhanced_avg_speed_kmh",
    "max_speed_kmh",
    "enhanced_max_speed_kmh",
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
    "has_power",
    "has_heart_rate",
    "has_cadence",
]


MANIFEST_COLUMNS = [
    "signature",
    "file_name",
    "full_path",
    "file_size_bytes",
    "modified_time_ns",
    "processed_at",
    "rows_added",
]


def clean_value(value):
    if value is None:
        return None

    if hasattr(value, "isoformat"):
        return value.isoformat()

    return value


def to_float(value):
    if value is None:
        return None

    try:
        result = float(value)
    except (TypeError, ValueError):
        return None

    if math.isnan(result):
        return None

    return result

def to_kmh(speed_mps):
    speed = to_float(speed_mps)

    if speed is None:
        return None

    return round(speed * 3.6, 2)


def to_minutes(seconds):
    seconds = to_float(seconds)

    if seconds is None:
        return None

    return round(seconds / 60, 2)


def calculate_end_time(start_time, elapsed_seconds):
    if start_time is None:
        return None

    elapsed_seconds = to_float(elapsed_seconds)

    if elapsed_seconds is None:
        return None

    try:
        return (start_time + timedelta(seconds=elapsed_seconds)).isoformat()
    except Exception:
        return None


def has_value(*values):
    return int(any(value is not None and value != "" for value in values))

def get_field(message, field_name):
    for field in message:
        if field.name == field_name:
            return field.value
    return None


def file_signature(file_path: Path) -> str:
    """
    Snelle unieke sleutel voor incremental verwerking.

    Als bestandsnaam, bestandsgrootte of wijzigingstijd verandert,
    wordt het bestand opnieuw gezien als nieuw/gewijzigd.
    """
    stat = file_path.stat()
    return f"{file_path.name}|{stat.st_size}|{stat.st_mtime_ns}"


def load_processed_signatures() -> set:
    if not MANIFEST_CSV.exists():
        return set()

    processed = set()

    with MANIFEST_CSV.open("r", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            signature = row.get("signature")
            if signature:
                processed.add(signature)

    return processed


def append_to_manifest(file_path: Path, signature: str, rows_added: int):
    file_exists = MANIFEST_CSV.exists()
    stat = file_path.stat()

    with MANIFEST_CSV.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=MANIFEST_COLUMNS)

        if not file_exists:
            writer.writeheader()

        writer.writerow(
            {
                "signature": signature,
                "file_name": file_path.name,
                "full_path": str(file_path),
                "file_size_bytes": stat.st_size,
                "modified_time_ns": stat.st_mtime_ns,
                "processed_at": datetime.now().isoformat(timespec="seconds"),
                "rows_added": rows_added,
            }
        )

def initialize_manifest_from_existing_rides():
    """
    Eenmalige backfill voor bestaande rides.csv.

    Als rides.csv al bestaat maar rides_manifest.csv nog niet,
    markeert deze functie alle bestaande file_name's als al verwerkt.
    Daardoor worden alleen echt nieuwe FIT-bestanden toegevoegd.
    """
    if REBUILD_FROM_SCRATCH:
        return

    if MANIFEST_CSV.exists():
        return

    if not OUTPUT_CSV.exists():
        return

    existing = pd.read_csv(OUTPUT_CSV)

    if "file_name" not in existing.columns:
        return

    existing_file_names = sorted(
        set(existing["file_name"].dropna().astype(str))
    )

    if not existing_file_names:
        return

    MANIFEST_CSV.parent.mkdir(parents=True, exist_ok=True)

    with MANIFEST_CSV.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=MANIFEST_COLUMNS)
        writer.writeheader()

        added = 0

        for file_name in existing_file_names:
            file_path = FIT_DIR / file_name

            if not file_path.exists():
                continue

            stat = file_path.stat()
            signature = file_signature(file_path)

            writer.writerow(
                {
                    "signature": signature,
                    "file_name": file_path.name,
                    "full_path": str(file_path),
                    "file_size_bytes": stat.st_size,
                    "modified_time_ns": stat.st_mtime_ns,
                    "processed_at": datetime.now().isoformat(timespec="seconds"),
                    "rows_added": 0,
                }
            )

            added += 1

    print(f"[MANIFEST BACKFILL] Bestaande bestanden gemarkeerd als verwerkt: {added}")

def ensure_output_header_matches():
    if not OUTPUT_CSV.exists():
        return

    with OUTPUT_CSV.open("r", newline="", encoding="utf-8") as f:
        reader = csv.reader(f)
        existing_header = next(reader, None)

    if existing_header != OUTPUT_COLUMNS:
        raise RuntimeError(
            "De kolommen in de bestaande rides.csv komen niet overeen met dit script. "
            "Zet REBUILD_FROM_SCRATCH = True als je rides.csv opnieuw wilt opbouwen."
        )


def append_rows_to_output(rows: list[dict]):
    if not rows:
        return

    ensure_output_header_matches()

    df = pd.DataFrame(rows)

    for column in OUTPUT_COLUMNS:
        if column not in df.columns:
            df[column] = None

    df = df[OUTPUT_COLUMNS]

    file_exists = OUTPUT_CSV.exists()

    df.to_csv(
        OUTPUT_CSV,
        mode="a",
        header=not file_exists,
        index=False,
        encoding="utf-8",
    )


# rb-hammerhead-v1
# Generic cycling on this user's Karoo is treated as road, unless overridden.
KAROO_GENERIC_CYCLING_IS_ROAD = True


def rb_karoo_device(fitfile):
    # file_id identifies the creator; device_info may describe external sensors.
    for msg in fitfile.get_messages("file_id"):
        fields = {f.name: f for f in msg}
        def values(name):
            f = fields.get(name)
            if f is None:
                return set()
            return {str(getattr(f, attr, "")).strip().casefold()
                    for attr in ("value", "raw_value")}
        if not (values("manufacturer") & {"289", "hammerhead"}):
            continue
        product = values("product") | values("garmin_product")
        if "3" in product:
            return "Hammerhead Karoo 3"
        return "Hammerhead Karoo"
    return None


def parse_fit_file(file_path: Path) -> list[dict]:
    fitfile = FitFile(str(file_path))
    fitfile.parse()

    manufacturer = None
    product = None
    garmin_product = None

    session_rows = []

    for message in fitfile.get_messages():
        if message.name == "file_id":
            manufacturer = get_field(message, "manufacturer") or manufacturer
            product = get_field(message, "product") or product
            garmin_product = get_field(message, "garmin_product") or garmin_product

        elif message.name == "device_info":
            manufacturer = get_field(message, "manufacturer") or manufacturer
            product = get_field(message, "product") or product
            garmin_product = get_field(message, "garmin_product") or garmin_product

        elif message.name == "session":
            start_time = get_field(message, "start_time")

            total_distance_m = to_float(get_field(message, "total_distance"))
            total_timer_time_s = to_float(get_field(message, "total_timer_time"))
            total_elapsed_time_s = to_float(get_field(message, "total_elapsed_time"))

            avg_speed_mps = to_float(get_field(message, "avg_speed"))
            enhanced_avg_speed_mps = to_float(get_field(message, "enhanced_avg_speed"))
            max_speed_mps = to_float(get_field(message, "max_speed"))
            enhanced_max_speed_mps = to_float(get_field(message, "enhanced_max_speed"))

            if avg_speed_mps is None and total_distance_m and total_timer_time_s:
                avg_speed_mps = total_distance_m / total_timer_time_s

            avg_power = clean_value(get_field(message, "avg_power"))
            max_power = clean_value(get_field(message, "max_power"))
            normalized_power = clean_value(get_field(message, "normalized_power"))
            intensity_factor = clean_value(get_field(message, "intensity_factor"))
            training_stress_score = clean_value(get_field(message, "training_stress_score"))
            total_work_kj = clean_value(get_field(message, "total_work"))

            avg_heart_rate = clean_value(get_field(message, "avg_heart_rate"))
            max_heart_rate = clean_value(get_field(message, "max_heart_rate"))

            avg_cadence = clean_value(get_field(message, "avg_cadence"))
            max_cadence = clean_value(get_field(message, "max_cadence"))

            preferred_device = get_preferred_device_info(
                fitfile,
                fallback_manufacturer=manufacturer,
                fallback_garmin_product=garmin_product,
                fallback_product=product,
            )

            manufacturer = preferred_device["device_manufacturer"]
            device_product_raw = preferred_device["device_product_raw"]
            device_label = preferred_device["device_label"]
            rb_karoo_label = rb_karoo_device(fitfile)
            if rb_karoo_label:
                device_label = rb_karoo_label
                manufacturer = "hammerhead"
                if rb_karoo_label == "Hammerhead Karoo 3":
                    device_product_raw = 3

            fit_sport = clean_value(get_field(message, "sport"))
            fit_sub_sport = clean_value(get_field(message, "sub_sport"))

            sport, sub_sport = apply_sport_overrides(
                file_path.name,
                fit_sport,
                fit_sub_sport,
                device_product_raw,
            )

            if (rb_karoo_label and KAROO_GENERIC_CYCLING_IS_ROAD
                    and str(sport).lower() == "cycling"
                    and str(sub_sport).lower() in ("", "generic", "none")
                    and file_path.name not in SPORT_SUBSPORT_OVERRIDES):
                sub_sport = "road"

            row = {
                "file_name": file_path.name,
                "start_time": clean_value(start_time),
                "end_time": calculate_end_time(start_time, total_elapsed_time_s),
                "sport": sport,
                "sub_sport": sub_sport,

                "device_manufacturer": clean_value(manufacturer),
                "device_product_raw": device_product_raw,
                "device_label": device_label,

                "distance_km": round(total_distance_m / 1000, 3)
                if total_distance_m is not None
                else None,

                "elapsed_time_min": to_minutes(total_elapsed_time_s),
                "timer_time_min": to_minutes(total_timer_time_s),

                "avg_speed_kmh": to_kmh(avg_speed_mps),
                "enhanced_avg_speed_kmh": to_kmh(enhanced_avg_speed_mps),
                "max_speed_kmh": to_kmh(max_speed_mps),
                "enhanced_max_speed_kmh": to_kmh(enhanced_max_speed_mps),

                "avg_heart_rate": avg_heart_rate,
                "max_heart_rate": max_heart_rate,

                "avg_power": avg_power,
                "max_power": max_power,
                "normalized_power": normalized_power,
                "intensity_factor": intensity_factor,
                "training_stress_score": training_stress_score,

                "avg_cadence": avg_cadence,
                "max_cadence": max_cadence,

                "total_ascent_m": clean_value(get_field(message, "total_ascent")),
                "total_descent_m": clean_value(get_field(message, "total_descent")),
                "total_calories": clean_value(get_field(message, "total_calories")),
                "total_work_kj": total_work_kj,

                "has_power": has_value(
                    avg_power,
                    max_power,
                    normalized_power,
                    intensity_factor,
                    training_stress_score,
                    total_work_kj,
                ),
                "has_heart_rate": has_value(
                    avg_heart_rate,
                    max_heart_rate,
                ),
                "has_cadence": has_value(
                    avg_cadence,
                    max_cadence,
                ),
            }

            session_rows.append(row)

    return session_rows


def reset_outputs_if_needed():
    if not REBUILD_FROM_SCRATCH:
        return

    if OUTPUT_CSV.exists():
        OUTPUT_CSV.unlink()

    if MANIFEST_CSV.exists():
        MANIFEST_CSV.unlink()

    print("[REBUILD] Bestaande rides.csv en rides_manifest.csv verwijderd.")


def main():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    FIT_DIR.mkdir(parents=True, exist_ok=True)

    reset_outputs_if_needed()

    initialize_manifest_from_existing_rides()

    processed_signatures = load_processed_signatures()

    fit_files = sorted(FIT_DIR.rglob("*.fit"))

    new_files = []

    for file_path in fit_files:
        signature = file_signature(file_path)

        if signature not in processed_signatures:
            new_files.append((file_path, signature))

    print(f"Gevonden FIT-bestanden in selected_data: {len(fit_files)}")
    print(f"Nieuwe of gewijzigde FIT-bestanden: {len(new_files)}")

    processed_files = 0
    failed_files = 0
    added_rows = 0

    for file_path, signature in new_files:
        try:
            rows = parse_fit_file(file_path)

            if not rows:
                print(f"[NO SESSION] {file_path.name}")
                failed_files += 1
                continue

            append_rows_to_output(rows)
            append_to_manifest(file_path, signature, rows_added=len(rows))

            processed_files += 1
            added_rows += len(rows)

            print(f"[ADDED] {file_path.name} rows: {len(rows)}")

        except Exception as e:
            failed_files += 1
            print(f"[FAILED] {file_path.name}: {e}")

    print()
    print("Klaar.")
    print(f"Bestanden verwerkt: {processed_files}")
    print(f"Bestanden mislukt: {failed_files}")
    print(f"Nieuwe rijen toegevoegd aan rides.csv: {added_rows}")
    print(f"Output: {OUTPUT_CSV}")
    print(f"Manifest: {MANIFEST_CSV}")


if __name__ == "__main__":
    main()