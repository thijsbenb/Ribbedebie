from pathlib import Path
import re

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


PROJECT_DIR = Path(r"C:\Users\thijs\garmin-project")
MAINTENANCE_XLSX = PROJECT_DIR / "data" / "input" / "maintenance_v3_test.xlsx"

OUTPUT_SHEET = "component_usage"

COMPONENT_NAME_SPEC_SPACER = "        "

SEGMENT_SHEET = "ketting_conditie_segmenten"

SEGMENT_COLUMNS = [
    "component_id",
    "rotatiegroep",
    "kettingnummer",
    "weergavenaam",
    "status_berekend",
    "huidige_fiets",
    "segment_volgorde",
    "segment_start_km",
    "segment_end_km",
    "segment_km",
    "conditie_factor",
    "conditie_percentage",
    "conditie_label",
    "bron",
    "meting_datum",
    "meting_kmstand",
    "meting_component_km",
    "km_totaal_in_gebruik",
    "controle",
]

USAGE_COLUMNS = [
    "onderdeel",
    "weergavenaam",
    "component_id",
    "fiets_component",
    "soort_onderdeel",
    "onderdeel_reeks",
    "cassette_range",
    "kettingnummer",
    "rotatiegroep",
    "rotatiegroep_detail",
    "merk",
    "model",
    "status_handmatig",
    "status_berekend",
    "huidige_fiets",
    "laatste_installatie_datum",
    "laatste_installatie_kmstand",
    "laatste_demontage_datum",
    "laatste_demontage_kmstand",
    "km_totaal_in_gebruik",
    "km_sinds_laatste_installatie",
    "laatste_slijtage_percentage",
    "laatste_slijtage_datum",
    "laatste_slijtage_kmstand",
    "km_sinds_laatste_slijtagemeting",
    "aantal_installaties",
    "controle",
]

# Van deze types kan er per fiets normaal maar 1 tegelijk gemonteerd zijn.
# Als je een nieuwe installeert, wordt de oude automatisch als gedemonteerd gezien.
SINGLETON_COMPONENT_TYPES = {
    "Cassette",
    "Ketting",
    "Groot kettingblad",
    "Klein kettingblad",
    "Voorband",
    "Achterband",
    "Binnenband voor",
    "Binnenband achter",
    "Remblokjes voor",
    "Remblokjes achter",
    "Schijfremblokjes voor",
    "Schijfremblokjes achter",
    "Remschijf voor",
    "Remschijf achter",
    "Stuurlint",
    "Bottom bracket",
}


def parse_datetime(value):
    if value is None or pd.isna(value):
        return pd.NaT

    return pd.to_datetime(value, errors="coerce")


def parse_float(value):
    if value is None or pd.isna(value):
        return None

    try:
        return float(value)
    except (TypeError, ValueError):
        return None
    
def chain_wear_phase_label(value):
    wear_percent = parse_float(value)

    if wear_percent is None:
        return "Onbekend"

    if wear_percent >= 0.75:
        return "0,75% rek bereikt"

    if wear_percent >= 0.50:
        return "0,50% rek bereikt"

    return "< 0,50% rek"


def clean_text(value):
    if value is None or pd.isna(value):
        return ""

    return str(value).strip()

def display_bike_name(value):
    text = clean_text(value)

    if not text:
        return ""

    return text.split("(", 1)[0].strip()


def display_reeks(value):
    text = clean_text(value)

    if not text:
        return ""

    return text[:1].upper() + text[1:]


def clean_number_text(value):
    text = clean_text(value)

    if not text:
        return ""

    try:
        number = float(text)
    except ValueError:
        return text

    if number.is_integer():
        return str(int(number))

    return str(number)


def clean_formula_like_text(value, fallback=""):
    text = clean_text(value)

    if text.startswith("="):
        return clean_text(fallback)

    return text


def write_output_cell_value(cell, value):
    if isinstance(value, str) and value.startswith("="):
        cell.value = value
        cell.data_type = "s"
        return

    cell.value = value


def format_cassette_range_for_display(value):
    text = clean_text(value)

    if not text:
        return ""

    text = text.replace("–", "-")
    text = text.replace("—", "-")
    text = text.replace("−", "-")
    text = re.sub(r"\s*-\s*", "/", text)
    text = re.sub(r"\s*/\s*", "/", text)

    return text


def build_component_display_fields(row):
    fiets_short = display_bike_name(row.get("fiets"))
    soort = clean_text(row.get("soort_onderdeel"))
    reeks = display_reeks(row.get("onderdeel_reeks"))

    cassette_range = format_cassette_range_for_display(
        row.get("display_cassette_range") or row.get("cassette_range")
    )
    kettingnummer = clean_number_text(row.get("kettingnummer"))
    aantal_schakels = clean_number_text(row.get("aantal_schakels"))
    aantal_tanden = clean_number_text(row.get("aantal_tanden"))

    title_parts = [soort]

    if reeks:
        title_parts.append(reeks)

    if soort == "Ketting" and kettingnummer:
        title_parts.append(kettingnummer)

    title = " ".join(part for part in title_parts if part)

    spec_parts = []

    if soort == "Cassette" and cassette_range:
        spec_parts.append(cassette_range)

    elif soort == "Ketting":
        if cassette_range:
            spec_parts.append(cassette_range)

    elif soort in {"Groot kettingblad", "Klein kettingblad"}:
        if aantal_tanden:
            spec_parts.append(f"{aantal_tanden}T")

    suffix_parts = []

    if spec_parts:
        suffix_parts.append(" - ".join(spec_parts))

    if fiets_short:
        suffix_parts.append(fiets_short)

    if suffix_parts:
        weergavenaam = f"{title}{COMPONENT_NAME_SPEC_SPACER}({' - '.join(suffix_parts)})"
    else:
        weergavenaam = title

    if reeks and fiets_short:
        rotatiegroep = f"{reeks} ({fiets_short})"
    elif reeks:
        rotatiegroep = reeks
    else:
        rotatiegroep = fiets_short

    if soort and reeks and fiets_short:
        rotatiegroep_detail = f"{soort} {reeks} ({fiets_short})"
    elif soort and reeks:
        rotatiegroep_detail = f"{soort} {reeks}"
    else:
        rotatiegroep_detail = rotatiegroep

    return {
        "weergavenaam": weergavenaam,
        "rotatiegroep": rotatiegroep,
        "rotatiegroep_detail": rotatiegroep_detail,
    }


def add_display_cassette_ranges(components):
    components = components.copy()

    if "display_cassette_range" not in components.columns:
        components["display_cassette_range"] = ""

    cassette_range_by_group = {}

    for row in components.to_dict("records"):
        if clean_text(row.get("soort_onderdeel")) != "Cassette":
            continue

        fiets = clean_text(row.get("fiets"))
        reeks = clean_text(row.get("onderdeel_reeks")).lower()
        cassette_range = format_cassette_range_for_display(
            row.get("cassette_range")
        )

        if not reeks or not cassette_range:
            continue

        if fiets:
            cassette_range_by_group[(fiets, reeks)] = cassette_range

        cassette_range_by_group.setdefault(("", reeks), cassette_range)

    display_ranges = []

    for row in components.to_dict("records"):
        cassette_range = format_cassette_range_for_display(
            row.get("cassette_range")
        )

        if not cassette_range and clean_text(row.get("soort_onderdeel")) == "Ketting":
            fiets = clean_text(row.get("fiets"))
            reeks = clean_text(row.get("onderdeel_reeks")).lower()

            if reeks:
                cassette_range = cassette_range_by_group.get(
                    (fiets, reeks),
                    cassette_range_by_group.get(("", reeks), ""),
                )

        display_ranges.append(cassette_range)

    components["display_cassette_range"] = display_ranges

    return components


def extract_id_from_choice(value):
    text = clean_text(value)

    if not text:
        return ""

    match = re.search(r"\(([^()]+)\)\s*$", text)

    if match:
        return match.group(1).strip()

    return text


def read_sheet(sheet_name):
    return pd.read_excel(
        MAINTENANCE_XLSX,
        sheet_name=sheet_name,
        engine="openpyxl",
    )

def build_component_lookup(components):
    components = components.copy()

    text_columns = [
        "fiets",
        "onderdeel_reeks",
        "kettingnummer",
        "aantal_schakels",
        "aantal_tanden",
        "cassette_range",
        "merk",
        "model",
        "naam",
        "id",
        "soort_onderdeel",
        "status",
    ]

    for col in text_columns:
        if col not in components.columns:
            components[col] = ""

        components[col] = (
            components[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    components = components[components["id"].ne("")].copy()

    components = components[components["id"].ne("")].copy()

    lookup = {}

    for row in components.to_dict("records"):
        component_id = row["id"]
        naam = row["naam"]

        keys = {
            component_id,
            naam,
            f"{naam} ({component_id})",
        }

        for key in keys:
            if key:
                lookup[key] = component_id

    return components, lookup

def build_component_choice_label_map(components):
    label_by_id = {}

    for row in components.to_dict("records"):
        component_id = clean_text(row.get("id"))

        if not component_id:
            continue

        display_fields = build_component_display_fields(row)
        weergavenaam = clean_text(display_fields.get("weergavenaam"))

        if not weergavenaam:
            continue

        label_by_id[component_id] = f"{weergavenaam} ({component_id})"

    return label_by_id


def normalize_component_reference_sheets(components):
    label_by_id = build_component_choice_label_map(components)

    if not label_by_id:
        print("[INFO] Geen componentlabels gevonden om verwijzingen te normaliseren.")
        return 0

    wb = load_workbook(MAINTENANCE_XLSX)

    updates = 0

    targets = [
        ("onderhoud_logboek", "onderdeel"),
        ("ketting_slijtage_metingen", "ketting"),
    ]

    for sheet_name, column_name in targets:
        if sheet_name not in wb.sheetnames:
            continue

        ws = wb[sheet_name]
        col_idx = find_header_column(ws, column_name)

        if col_idx is None:
            print(f"[WARN] Kolom ontbreekt: {sheet_name}.{column_name}")
            continue

        sheet_updates = 0

        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            current_value = clean_text(cell.value)

            if not current_value or current_value.startswith("="):
                continue

            component_id = extract_id_from_choice(current_value)
            new_value = label_by_id.get(component_id)

            if not new_value or new_value == current_value:
                continue

            cell.value = new_value
            updates += 1
            sheet_updates += 1

        if sheet_updates:
            print(
                f"Componentverwijzingen genormaliseerd: "
                f"{sheet_name}.{column_name}: {sheet_updates}"
            )

    if updates:
        wb.save(MAINTENANCE_XLSX)

    wb.close()

    return updates


def build_component_fiets_lookup(components):
    lookup = {}

    for row in components.to_dict("records"):
        component_id = clean_text(row.get("id"))
        naam = clean_text(row.get("naam"))
        fiets = clean_text(row.get("fiets"))

        keys = {
            component_id,
            naam,
            f"{naam} ({component_id})",
        }

        for key in keys:
            if key:
                lookup[key] = fiets

    return lookup


def component_fiets_from_choice(value, component_fiets_lookup):
    choice = clean_text(value)

    if not choice or not component_fiets_lookup:
        return ""

    component_fiets = component_fiets_lookup.get(choice)

    if component_fiets:
        return component_fiets

    component_id = extract_id_from_choice(choice)

    return component_fiets_lookup.get(component_id, "")

def build_ride_lookup(fiets_rit_toewijzing, rit_keuzes):
    rides = fiets_rit_toewijzing.copy()

    for col in ["file_name", "start_time", "distance_km", "fiets"]:
        if col not in rides.columns:
            rides[col] = ""

    rides["file_name"] = rides["file_name"].fillna("").astype(str).str.strip()
    rides["fiets"] = rides["fiets"].fillna("").astype(str).str.strip()
    rides["start_time_dt"] = rides["start_time"].apply(parse_datetime)
    rides["distance_km_num"] = rides["distance_km"].apply(parse_float)

    rides = rides[rides["file_name"].ne("")].copy()

    ride_by_file = {
        row["file_name"]: row
        for row in rides.to_dict("records")
    }

    rit_choice_to_file = {}

    if rit_keuzes is not None and not rit_keuzes.empty:
        if "rit_keuze" not in rit_keuzes.columns:
            rit_keuzes["rit_keuze"] = ""

        if "file_name" not in rit_keuzes.columns:
            rit_keuzes["file_name"] = ""

        for row in rit_keuzes.to_dict("records"):
            rit_keuze = clean_text(row.get("rit_keuze"))
            file_name = clean_text(row.get("file_name"))

            if rit_keuze and file_name:
                rit_choice_to_file[rit_keuze] = file_name

    current_km_by_fiets = {}

    valid_rides = rides[
        rides["fiets"].ne("")
        & rides["start_time_dt"].notna()
        & rides["distance_km_num"].notna()
    ].copy()

    for fiets, group in valid_rides.groupby("fiets"):
        current_km_by_fiets[fiets] = float(group["distance_km_num"].sum())

    return rides, ride_by_file, rit_choice_to_file, current_km_by_fiets


def resolve_selected_file_from_rit_choice(rit_choice, rit_choice_to_file, ride_by_file):
    # fit_file_name_fallback_v2
    # Eerst exact zoeken op rit_keuze.
    # Als die tekst niet meer exact matcht, maar de tekst bevat wel een bestaande FIT-bestandsnaam,
    # dan gebruiken we die FIT rechtstreeks uit de rittentabel.
    choice = clean_text(rit_choice)

    if not choice:
        return ""

    selected_file = clean_text(rit_choice_to_file.get(choice, ""))

    if selected_file:
        return selected_file

    # Soms staat alleen de FIT-bestandsnaam in de cel.
    if choice in ride_by_file:
        return choice

    ride_file_by_lower = {
        clean_text(file_name).lower(): clean_text(file_name)
        for file_name in ride_by_file.keys()
        if clean_text(file_name)
    }

    choice_lower = choice.lower()

    if choice_lower in ride_file_by_lower:
        return ride_file_by_lower[choice_lower]

    # Haal FIT-bestandsnamen uit samengestelde rittekst:
    # bijvoorbeeld "2026-05-16 | 06:18 | 153.9 km | nan | 22901457319_ACTIVITY.fit"
    matches = re.findall(
        r"([A-Za-z0-9_.-]+\.fit)",
        choice,
        flags=re.IGNORECASE,
    )

    for match in reversed(matches):
        candidate = clean_text(match)

        if candidate in ride_by_file:
            return candidate

        candidate_lower = candidate.lower()

        if candidate_lower in ride_file_by_lower:
            return ride_file_by_lower[candidate_lower]

    return ""


def calculate_event_fields(
    log_row,
    ride_by_file,
    rit_choice_to_file,
    rides,
    component_fiets_lookup=None,
    component_field_name="onderdeel",
):
    moment_type = clean_text(log_row.get("moment_type"))
    fiets = clean_text(log_row.get("fiets"))
    component_fiets = component_fiets_from_choice(
        log_row.get(component_field_name),
        component_fiets_lookup,
    )

    # Als de fiets-kolom leeg is, gebruiken we de fiets van het gekozen onderdeel.
    # Als beide gevuld zijn maar verschillen, blokkeren we de kmstand.
    fiets_mismatch = bool(fiets and component_fiets and fiets != component_fiets)

    if not fiets and component_fiets:
        fiets = component_fiets
    rit_choice = clean_text(log_row.get("rit"))
    manual_date = parse_datetime(log_row.get("datum"))
    manual_km = parse_float(log_row.get("kmstand"))

    selected_file = resolve_selected_file_from_rit_choice(
        rit_choice,
        rit_choice_to_file,
        ride_by_file,
    )

    selected_ride = ride_by_file.get(selected_file)

    if moment_type == "Datum":
        event_date = manual_date

        if fiets_mismatch or pd.isna(manual_date) or not fiets:
            return "", event_date, None

        # Datum betekent: einde-dag stand.
        # Dus alle ritten van deze fiets t/m deze datum tellen mee.
        end_of_day = manual_date.normalize() + pd.Timedelta(days=1)

        ride_filter = (
            rides["fiets"].eq(fiets)
            & rides["start_time_dt"].notna()
            & rides["distance_km_num"].notna()
            & (rides["start_time_dt"] < end_of_day)
        )

        date_rides = rides.loc[ride_filter].copy()

        if date_rides.empty:
            return "", event_date, 0.0

        date_rides = date_rides.sort_values("start_time_dt").copy()

        selected_file = clean_text(date_rides.iloc[-1].get("file_name"))
        event_km = float(date_rides["distance_km_num"].sum())

        return selected_file, event_date, event_km

    if moment_type == "Km-stand":
        if fiets_mismatch:
            return selected_file, pd.NaT, None

        return selected_file, pd.NaT, manual_km

    if moment_type in {"Voor rit", "Na rit"} and selected_ride is not None:
        event_date = selected_ride.get("start_time_dt")
        selected_start = selected_ride.get("start_time_dt")
        selected_ride_fiets = clean_text(selected_ride.get("fiets"))

        if fiets_mismatch or pd.isna(selected_start) or not fiets:
            return selected_file, event_date, None
        # Als de gekozen rit al aan een andere fiets is gekoppeld,
        # is de kmstand rond die rit niet betrouwbaar voor deze onderhoudsfiets.
        if selected_ride_fiets and selected_ride_fiets != fiets:
            return selected_file, event_date, None

        ride_filter = (
            rides["fiets"].eq(fiets)
            & rides["start_time_dt"].notna()
            & rides["distance_km_num"].notna()
        )

        if moment_type == "Voor rit":
            ride_filter = ride_filter & (rides["start_time_dt"] < selected_start)

        if moment_type == "Na rit":
            ride_filter = ride_filter & (rides["start_time_dt"] <= selected_start)

        event_km = float(rides.loc[ride_filter, "distance_km_num"].sum())

        # Praktische uitzondering:
        # als de gekozen rit nog niet aan een fiets is gekoppeld,
        # maar het onderhoud wel aan een fiets/component hangt,
        # tellen we die rit bij "Na rit" alvast mee.
        if moment_type == "Na rit" and not selected_ride_fiets:
            selected_ride_distance = parse_float(
                selected_ride.get("distance_km_num")
            )

            if selected_ride_distance is not None:
                event_km += selected_ride_distance

        return selected_file, event_date, event_km
    
    return selected_file, pd.NaT, None

def calculate_event_warning(
    log_row,
    ride_by_file,
    rit_choice_to_file,
    component_fiets_lookup=None,
    component_field_name="onderdeel",
):
    warnings = []

    moment_type = clean_text(log_row.get("moment_type"))
    fiets = clean_text(log_row.get("fiets"))

    component_fiets = component_fiets_from_choice(
        log_row.get(component_field_name),
        component_fiets_lookup,
    )

    effective_fiets = fiets

    if fiets and component_fiets and fiets != component_fiets:
        warnings.append(
            f"fiets in rij '{fiets}' wijkt af van componentfiets "
            f"'{component_fiets}'; "
        )

    if not effective_fiets and component_fiets:
        effective_fiets = component_fiets

    rit_choice = clean_text(log_row.get("rit"))

    selected_file = resolve_selected_file_from_rit_choice(
        rit_choice,
        rit_choice_to_file,
        ride_by_file,
    )

    selected_ride = ride_by_file.get(selected_file)

    if moment_type in {"Voor rit", "Na rit"}:
        if rit_choice and not selected_file:
            warnings.append("gekozen rit niet gevonden in rit_keuzes; ")

        elif selected_ride is not None:
            selected_ride_fiets = clean_text(selected_ride.get("fiets"))

            if selected_ride_fiets and effective_fiets and selected_ride_fiets != effective_fiets:
                warnings.append(
                    f"gekozen rit hoort bij '{selected_ride_fiets}', "
                    f"maar onderhoud/component bij '{effective_fiets}'; "
                )

            elif not selected_ride_fiets and effective_fiets:
                warnings.append(
                    f"gekozen rit heeft nog geen fiets; tijdelijk gerekend met "
                    f"'{effective_fiets}'; "
                )

    return "".join(warnings)

def find_header_column(ws, header_name):
    for cell in ws[1]:
        if cell.value == header_name:
            return cell.column

    return None


def excel_safe_datetime(value):
    if value is None or pd.isna(value):
        return None

    value = pd.to_datetime(value, errors="coerce")

    if pd.isna(value):
        return None

    return value.to_pydatetime()


def update_calculated_event_fields_sheet(
    wb,
    sheet_name,
    rides,
    ride_by_file,
    rit_choice_to_file,
    component_fiets_lookup,
    component_field_name,
    input_columns,
):
    if sheet_name not in wb.sheetnames:
        print(f"[WARN] Tabblad ontbreekt: {sheet_name}")
        return 0

    ws = wb[sheet_name]

    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }

    required_columns = [
        "berekende_datum",
        "berekende_rit",
        "berekende_kmstand",
    ]

    for column_name in required_columns:
        if column_name not in header_to_col:
            print(f"[WARN] Kolom ontbreekt: {sheet_name}.{column_name}")
            return 0

    updated_rows = 0

    for row_idx in range(2, ws.max_row + 1):
        row_data = {}

        for header, col_idx in header_to_col.items():
            row_data[header] = ws.cell(row=row_idx, column=col_idx).value

        has_input = any(
            clean_text(row_data.get(column_name))
            for column_name in input_columns
            if column_name in row_data
        )

        berekende_datum_cell = ws.cell(
            row=row_idx,
            column=header_to_col["berekende_datum"],

        )
        berekende_rit_cell = ws.cell(
            row=row_idx,
            column=header_to_col["berekende_rit"],
        )

        berekende_kmstand_cell = ws.cell(
            row=row_idx,
            column=header_to_col["berekende_kmstand"],
        )

        controle_cell = None
        if "controle" in header_to_col:
            controle_cell = ws.cell(
                row=row_idx,
                column=header_to_col["controle"],
            )

        if not has_input:
            berekende_datum_cell.value = None
            berekende_rit_cell.value = None
            berekende_kmstand_cell.value = None

            if (
                controle_cell is not None
                and isinstance(controle_cell.value, str)
                and not controle_cell.value.startswith("=")
            ):
                controle_cell.value = None

            continue

        selected_file, event_date, event_km = calculate_event_fields(
            row_data,
            ride_by_file,
            rit_choice_to_file,
            rides,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name=component_field_name,
        )

        event_warning = calculate_event_warning(
            row_data,
            ride_by_file,
            rit_choice_to_file,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name=component_field_name,
        )

        if controle_cell is not None:
            if event_warning:
                controle_cell.value = event_warning
            elif (
                isinstance(controle_cell.value, str)
                and not controle_cell.value.startswith("=")
            ):
                controle_cell.value = None

        berekende_datum_cell.value = excel_safe_datetime(event_date)
        berekende_rit_cell.value = selected_file or None

        if event_km is None:
            berekende_kmstand_cell.value = None
        else:
            berekende_kmstand_cell.value = round(float(event_km), 1)

        updated_rows += 1

    return updated_rows


def update_calculated_event_fields(
    rides,
    ride_by_file,
    rit_choice_to_file,
    component_fiets_lookup,
    wb=None,
    save=True,
):
    # io_opt_single_workbook_save_v1
    owns_workbook = wb is None

    if owns_workbook:
        wb = load_workbook(MAINTENANCE_XLSX)

    try:
        onderhoud_rows = update_calculated_event_fields_sheet(
            wb=wb,
            sheet_name="onderhoud_logboek",
            rides=rides,
            ride_by_file=ride_by_file,
            rit_choice_to_file=rit_choice_to_file,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name="onderdeel",
            input_columns=[
                "actie",
                "fiets",
                "onderdeel",
                "moment_type",
                "datum",
                "rit",
                "kmstand",
                "notities",
            ],
        )

        slijtage_rows = update_calculated_event_fields_sheet(
            wb=wb,
            sheet_name="ketting_slijtage_metingen",
            rides=rides,
            ride_by_file=ride_by_file,
            rit_choice_to_file=rit_choice_to_file,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name="ketting",
            input_columns=[
                "fiets",
                "ketting",
                "moment_type",
                "datum",
                "rit",
                "kmstand",
                "slijtage_percentage",
                "meetmethode",
                "notities",
            ],
        )

        if save:
            wb.save(MAINTENANCE_XLSX)

    finally:
        if owns_workbook:
            wb.close()

    print(f"Berekende onderhoud_logboek-rijen bijgewerkt: {onderhoud_rows}")
    print(f"Berekende ketting_slijtage_metingen-rijen bijgewerkt: {slijtage_rows}")



def initialize_states(components):
    states = {}

    for row in components.to_dict("records"):
        component_id = row["id"]

        fiets_component = clean_text(row.get("fiets"))
        soort_onderdeel = clean_text(row.get("soort_onderdeel"))
        onderdeel_reeks = clean_text(row.get("onderdeel_reeks"))
        cassette_range = clean_text(row.get("display_cassette_range"))
        kettingnummer = clean_text(row.get("kettingnummer"))
        merk = clean_text(row.get("merk"))
        model = clean_text(row.get("model"))

        display_fields = build_component_display_fields(row)

        rotatiegroep_parts = [
            fiets_component,
            soort_onderdeel,
            onderdeel_reeks,
        ]

        rotatiegroep = " | ".join(
            part for part in rotatiegroep_parts if part
        )

        states[component_id] = {
            "onderdeel": clean_formula_like_text(
                row.get("naam", ""),
                display_fields["weergavenaam"],
            ),
            "weergavenaam": display_fields["weergavenaam"],
            "component_id": component_id,
            "fiets_component": fiets_component,
            "soort_onderdeel": soort_onderdeel,
            "onderdeel_reeks": onderdeel_reeks,
            "cassette_range": cassette_range,
            "kettingnummer": kettingnummer,
            "rotatiegroep": display_fields["rotatiegroep"],
            "rotatiegroep_detail": display_fields["rotatiegroep_detail"],
            "merk": merk,
            "model": model,
            "status_handmatig": row.get("status", ""),
            "status_berekend": row.get("status", "") or "Onbekend",
            "huidige_fiets": "",
            "laatste_installatie_datum": pd.NaT,
            "laatste_installatie_kmstand": None,
            "laatste_demontage_datum": pd.NaT,
            "laatste_demontage_kmstand": None,
            "km_totaal_afgesloten": 0.0,
            "km_sinds_laatste_installatie": None,
            "aantal_installaties": 0,
            "active": False,
            "active_install_km": None,
            "active_install_date": pd.NaT,
            "controle": [],
        }

    return states


def add_usage_period(state, demontage_km):
    install_km = state.get("active_install_km")

    if install_km is None or demontage_km is None:
        state["controle"].append(
            "gebruikskm niet volledig berekenbaar; "
        )
        return

    usage_km = demontage_km - install_km

    if usage_km < 0:
        state["controle"].append(
            "negatieve gebruiksperiode gevonden; "
        )
        return

    state["km_totaal_afgesloten"] += usage_km


def close_component(state, event_date, event_km, new_status):
    if state["active"]:
        add_usage_period(state, event_km)

    state["active"] = False
    state["huidige_fiets"] = ""
    state["status_berekend"] = new_status
    state["laatste_demontage_datum"] = event_date
    state["laatste_demontage_kmstand"] = event_km
    state["km_sinds_laatste_installatie"] = None


def install_component(state, fiets, event_date, event_km):
    if state["active"]:
        state["controle"].append(
            "installatie terwijl onderdeel al gemonteerd was; "
        )

    state["active"] = True
    state["status_berekend"] = "Gemonteerd"
    state["huidige_fiets"] = fiets
    state["laatste_installatie_datum"] = event_date
    state["laatste_installatie_kmstand"] = event_km
    state["active_install_date"] = event_date
    state["active_install_km"] = event_km
    state["aantal_installaties"] += 1
    state["km_sinds_laatste_installatie"] = None

def build_usage_output_row(
    component_id,
    state,
    km_totaal,
    km_sinds_laatste_installatie,
):
    return {
        "onderdeel": state["onderdeel"],
        "weergavenaam": state["weergavenaam"],
        "component_id": component_id,
        "fiets_component": state["fiets_component"],
        "soort_onderdeel": state["soort_onderdeel"],
        "onderdeel_reeks": state["onderdeel_reeks"],
        "cassette_range": state["cassette_range"],
        "kettingnummer": state["kettingnummer"],
        "rotatiegroep": state["rotatiegroep"],
        "rotatiegroep_detail": state["rotatiegroep_detail"],
        "merk": state["merk"],
        "model": state["model"],
        "status_handmatig": state["status_handmatig"],
        "status_berekend": state["status_berekend"],
        "huidige_fiets": state["huidige_fiets"],
        "laatste_installatie_datum": state["laatste_installatie_datum"],
        "laatste_installatie_kmstand": state["laatste_installatie_kmstand"],
        "laatste_demontage_datum": state["laatste_demontage_datum"],
        "laatste_demontage_kmstand": state["laatste_demontage_kmstand"],
        "km_totaal_in_gebruik": (
            round(km_totaal, 1)
            if km_totaal is not None
            else None
        ),
        "km_sinds_laatste_installatie": (
            round(km_sinds_laatste_installatie, 1)
            if km_sinds_laatste_installatie is not None
            else None
        ),
        "aantal_installaties": state["aantal_installaties"],
        "controle": "".join(state["controle"]),
    }

def build_usage(
    components,
    onderhoud_logboek,
    rides,
    ride_by_file,
    rit_choice_to_file,
    current_km_by_fiets,
    component_fiets_lookup,
):
    states = initialize_states(components)

    component_meta = {
        row["id"]: row
        for row in components.to_dict("records")
    }

    component_lookup = {}

    for row in components.to_dict("records"):
        component_id = row["id"]
        naam = clean_text(row.get("naam"))

        component_lookup[component_id] = component_id
        component_lookup[naam] = component_id
        component_lookup[f"{naam} ({component_id})"] = component_id

    active_by_fiets_type = {}

    # status_logboek_leidend_v1
    # Dit registreert alleen echte Installeren-acties uit onderhoud_logboek.
    # components.status blijft onaangetast en blijft alleen start-/voorraadstatus.
    installed_fiets_type_by_log = {}

    log = onderhoud_logboek.copy()

    for col in [
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
    ]:
        if col not in log.columns:
            log[col] = ""

    events = []

    for row_number, row in enumerate(log.to_dict("records"), start=2):
        actie = clean_text(row.get("actie"))
        onderdeel_choice = clean_text(row.get("onderdeel"))
        fiets = clean_text(row.get("fiets"))

        component_fiets = component_fiets_from_choice(
            onderdeel_choice,
            component_fiets_lookup,
        )

        fiets_mismatch = bool(
            fiets
            and component_fiets
            and fiets != component_fiets
        )

        event_fiets = fiets

        if not event_fiets and component_fiets:
            event_fiets = component_fiets

        component_fiets = component_fiets_from_choice(
            onderdeel_choice,
            component_fiets_lookup,
        )

        fiets_mismatch = bool(
            fiets
            and component_fiets
            and fiets != component_fiets
        )

        event_fiets = fiets

        if not event_fiets and component_fiets:
            event_fiets = component_fiets

        if not actie and not onderdeel_choice:
            continue

        component_id = component_lookup.get(onderdeel_choice)

        if component_id is None:
            parsed_id = extract_id_from_choice(onderdeel_choice)
            component_id = component_lookup.get(parsed_id)

        if component_id is None:
            continue

        selected_file, event_date, event_km = calculate_event_fields(
            row,
            ride_by_file,
            rit_choice_to_file,
            rides,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name="onderdeel",
        )

        event_warning = calculate_event_warning(
            row,
            ride_by_file,
            rit_choice_to_file,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name="onderdeel",
        )

        events.append(
            {
                "row_number": row_number,
                "actie": actie,
                "fiets": event_fiets,
                "rij_fiets": fiets,
                "component_fiets": component_fiets,
                "fiets_mismatch": fiets_mismatch,
                "event_warning": event_warning,
                "component_id": component_id,
                "event_date": event_date,
                "event_km": event_km,
                "selected_file": selected_file,
            }
        )

    def event_sort_key(item):
        event_km = parse_float(item.get("event_km"))
        event_date = item.get("event_date")

        # Geldige km-stand eerst. Ontbrekende km-stand komt achteraan.
        has_missing_km = 1 if event_km is None else 0
        km_sort = float("inf") if event_km is None else event_km

        # Datum blijft tweede sortering, vooral nuttig bij gelijke km-stand.
        date_sort = (
            pd.Timestamp.max
            if pd.isna(event_date)
            else event_date
        )

        return (
            has_missing_km,
            km_sort,
            date_sort,
            item["row_number"],
        )

    events = sorted(
        events,
        key=event_sort_key,
    )

    for event in events:
        actie = event["actie"]
        component_id = event["component_id"]
        fiets = event["fiets"]
        event_date = event["event_date"]
        event_km = event["event_km"]

        state = states.get(component_id)

        if state is None:
            continue

        if event.get("fiets_mismatch"):
            state["controle"].append(
                f"fiets in logboek '{event.get('rij_fiets')}' wijkt af van "
                f"componentfiets '{event.get('component_fiets')}'; "
            )
            continue

        meta = component_meta.get(component_id, {})
        soort_onderdeel = clean_text(meta.get("soort_onderdeel"))

        active_key = (fiets, soort_onderdeel)

        if actie == "Bestellen":
            if not state["active"]:
                state["status_berekend"] = "Besteld"

        elif actie in {"Aanschaffen", "Op voorraad"}:
            if not state["active"]:
                state["status_berekend"] = "Op voorraad"

        elif actie == "Installeren":
            if (
                fiets
                and soort_onderdeel in SINGLETON_COMPONENT_TYPES
                and active_key in active_by_fiets_type
            ):
                old_component_id = active_by_fiets_type[active_key]

                if old_component_id != component_id:
                    old_state = states.get(old_component_id)

                    if old_state is not None:
                        close_component(
                            old_state,
                            event_date,
                            event_km,
                            "Gedemonteerd",
                        )
                        old_state["controle"].append(
                            f"automatisch gedemonteerd door installatie van {component_id}; "
                        )

            install_component(
                state,
                fiets,
                event_date,
                event_km,
            )

            if fiets and soort_onderdeel in SINGLETON_COMPONENT_TYPES:
                active_by_fiets_type[active_key] = component_id
                installed_fiets_type_by_log[active_key] = component_id

        elif actie == "Demonteren":
            close_component(
                state,
                event_date,
                event_km,
                "Gedemonteerd",
            )

            if fiets and soort_onderdeel in SINGLETON_COMPONENT_TYPES:
                if active_by_fiets_type.get(active_key) == component_id:
                    del active_by_fiets_type[active_key]

        elif actie == "Definitief uit gebruik":
            close_component(
                state,
                event_date,
                event_km,
                "Definitief uit gebruik",
            )

            if fiets and soort_onderdeel in SINGLETON_COMPONENT_TYPES:
                if active_by_fiets_type.get(active_key) == component_id:
                    del active_by_fiets_type[active_key]

        elif actie == "Vervangen":
            state["controle"].append(
                "actie Vervangen is niet eenduidig voor automatische gebruiksberekening; "
                "gebruik liever Demonteren + Installeren; "
            )

    # status_logboek_leidend_v1
    # Logboek-installaties zijn leidend voor status_berekend.
    # Voor elke fiets/type-combinatie waarvoor een Installeren-actie bestaat,
    # zetten we andere handmatig/berekend gemonteerde singleton-onderdelen
    # van dezelfde fiets en hetzelfde type op Gedemonteerd.
    for active_key, active_component_id in installed_fiets_type_by_log.items():
        active_fiets, active_soort = active_key

        active_state = states.get(active_component_id, {})
        reference_date = active_state.get("laatste_installatie_datum", pd.NaT)
        reference_km = active_state.get("laatste_installatie_kmstand", None)

        for other_component_id, other_state in states.items():
            if other_component_id == active_component_id:
                continue

            other_fiets = clean_text(other_state.get("fiets_component"))
            other_soort = clean_text(other_state.get("soort_onderdeel"))
            other_status = clean_text(other_state.get("status_berekend"))

            if other_fiets != active_fiets:
                continue

            if other_soort != active_soort:
                continue

            if other_soort not in SINGLETON_COMPONENT_TYPES:
                continue

            if other_status != "Gemonteerd":
                continue

            close_component(
                other_state,
                reference_date,
                reference_km,
                "Gedemonteerd",
            )

            other_state["controle"].append(
                "handmatige/bestaande status Gemonteerd overschreven "
                f"door latere Installeren-actie van {active_component_id}; "
            )

    rows = []

    for component_id, state in states.items():
        km_totaal = state["km_totaal_afgesloten"]
        km_sinds_laatste_installatie = None

        status_handmatig = clean_text(state.get("status_handmatig"))
        status_berekend = clean_text(state.get("status_berekend"))

        if (
            status_handmatig
            and status_berekend
            and status_handmatig != status_berekend
        ):
            state["controle"].append(
                f"handmatige status '{status_handmatig}' wijkt af van "
                f"berekende status '{status_berekend}'; "
            )

        if state["active"]:
            huidige_fiets = state["huidige_fiets"]
            current_km = current_km_by_fiets.get(huidige_fiets)
            install_km = state["active_install_km"]

            if current_km is not None and install_km is not None:
                km_sinds_laatste_installatie = current_km - install_km

                if km_sinds_laatste_installatie >= 0:
                    km_totaal += km_sinds_laatste_installatie
                else:
                    state["controle"].append(
                        "huidige kmstand lager dan installatie-kmstand; "
                    )

        rows.append(
            build_usage_output_row(
                component_id=component_id,
                state=state,
                km_totaal=km_totaal,
                km_sinds_laatste_installatie=km_sinds_laatste_installatie,
            )
        )

    usage = pd.DataFrame(rows)

    for column in USAGE_COLUMNS:
        if column not in usage.columns:
            usage[column] = ""

    return usage[USAGE_COLUMNS]

def add_latest_chain_wear(
    usage,
    ketting_slijtage_metingen,
    rides,
    ride_by_file,
    rit_choice_to_file,
    component_fiets_lookup,
):
    usage = usage.copy()

    numeric_wear_cols = [
        "laatste_slijtage_percentage",
        "laatste_slijtage_kmstand",
        "km_sinds_laatste_slijtagemeting",
    ]

    date_wear_cols = [
        "laatste_slijtage_datum",
    ]

    for col in numeric_wear_cols:
        if col not in usage.columns:
            usage[col] = pd.NA

        usage[col] = pd.to_numeric(
            usage[col],
            errors="coerce",
        )

    for col in date_wear_cols:
        if col not in usage.columns:
            usage[col] = pd.NaT

        usage[col] = pd.to_datetime(
            usage[col],
            errors="coerce",
        )

    if ketting_slijtage_metingen is None or ketting_slijtage_metingen.empty:
        return usage

    component_lookup = {}

    for row in usage.to_dict("records"):
        component_id = clean_text(row.get("component_id"))
        onderdeel = clean_text(row.get("onderdeel"))
        weergavenaam = clean_text(row.get("weergavenaam"))

        if component_id:
            component_lookup[component_id] = component_id

        if onderdeel:
            component_lookup[onderdeel] = component_id
            component_lookup[f"{onderdeel} ({component_id})"] = component_id

        if weergavenaam:
            component_lookup[weergavenaam] = component_id
            component_lookup[f"{weergavenaam} ({component_id})"] = component_id

    measurements = ketting_slijtage_metingen.copy()

    for col in [
        "fiets",
        "ketting",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "slijtage_percentage",
    ]:
        if col not in measurements.columns:
            measurements[col] = ""

    latest_by_component = {}

    for row_number, row in enumerate(measurements.to_dict("records"), start=2):
        ketting_choice = clean_text(row.get("ketting"))

        if not ketting_choice:
            continue

        component_id = component_lookup.get(ketting_choice)

        if component_id is None:
            parsed_id = extract_id_from_choice(ketting_choice)
            component_id = component_lookup.get(parsed_id)

        if component_id is None:
            continue

        slijtage = parse_float(row.get("slijtage_percentage"))

        selected_file, event_date, event_km = calculate_event_fields(
            row,
            ride_by_file,
            rit_choice_to_file,
            rides,
            component_fiets_lookup=component_fiets_lookup,
            component_field_name="ketting",
        )

        # Alleen metingen met een betrouwbare kmstand mogen de laatste
        # kettingconditie beïnvloeden. Bij fiets/component/rit-mismatch
        # geeft calculate_event_fields event_km = None terug.
        if event_km is None:
            continue

        sort_date = pd.Timestamp.min if pd.isna(event_date) else event_date
        sort_km = -1 if event_km is None else event_km

        candidate = {
            "component_id": component_id,
            "slijtage": slijtage,
            "event_date": event_date,
            "event_km": event_km,
            "row_number": row_number,
            "sort_key": (sort_date, sort_km, row_number),
        }

        current = latest_by_component.get(component_id)

        if current is None or candidate["sort_key"] > current["sort_key"]:
            latest_by_component[component_id] = candidate

    for component_id, measurement in latest_by_component.items():
        mask = usage["component_id"].astype(str).eq(component_id)

        if not mask.any():
            continue

        if measurement["slijtage"] is not None:
            usage.loc[mask, "laatste_slijtage_percentage"] = float(
                measurement["slijtage"]
            )

        if pd.notna(measurement["event_date"]):
            usage.loc[mask, "laatste_slijtage_datum"] = measurement["event_date"]

        if measurement["event_km"] is not None:
            usage.loc[mask, "laatste_slijtage_kmstand"] = float(
                measurement["event_km"]
            )

        km_sinds_installatie = pd.to_numeric(
            usage.loc[mask, "km_sinds_laatste_installatie"],
            errors="coerce",
        )

        laatste_installatie_kmstand = pd.to_numeric(
            usage.loc[mask, "laatste_installatie_kmstand"],
            errors="coerce",
        )

        if measurement["event_km"] is not None:
            huidige_kmstand = laatste_installatie_kmstand + km_sinds_installatie
            km_since_measurement = huidige_kmstand - measurement["event_km"]

            usage.loc[mask, "km_sinds_laatste_slijtagemeting"] = (
                km_since_measurement.round(1)
            )

    return usage

def build_chain_condition_segments(
    usage,
    ketting_slijtage_metingen,
    rides,
    ride_by_file,
    rit_choice_to_file,
    component_fiets_lookup,
):
    segment_rows = []

    usage = usage.copy()

    if usage.empty:
        return pd.DataFrame(columns=SEGMENT_COLUMNS)

    for col in [
        "component_id",
        "onderdeel",
        "weergavenaam",
        "soort_onderdeel",
        "rotatiegroep",
        "kettingnummer",
        "status_berekend",
        "huidige_fiets",
        "laatste_installatie_kmstand",
        "laatste_demontage_kmstand",
        "km_totaal_in_gebruik",
        "km_sinds_laatste_installatie",
    ]:
        if col not in usage.columns:
            usage[col] = ""

    chain_usage = usage[
        usage["soort_onderdeel"].astype(str).str.strip().eq("Ketting")
    ].copy()

    if chain_usage.empty:
        return pd.DataFrame(columns=SEGMENT_COLUMNS)

    component_lookup = {}

    for row in chain_usage.to_dict("records"):
        component_id = clean_text(row.get("component_id"))
        onderdeel = clean_text(row.get("onderdeel"))
        weergavenaam = clean_text(row.get("weergavenaam"))

        if component_id:
            component_lookup[component_id] = component_id

        if onderdeel:
            component_lookup[onderdeel] = component_id
            component_lookup[f"{onderdeel} ({component_id})"] = component_id

        if weergavenaam:
            component_lookup[weergavenaam] = component_id
            component_lookup[f"{weergavenaam} ({component_id})"] = component_id

    measurements_by_component = {}

    if ketting_slijtage_metingen is not None and not ketting_slijtage_metingen.empty:
        measurements = ketting_slijtage_metingen.copy()

        for col in [
            "ketting",
            "moment_type",
            "datum",
            "rit",
            "kmstand",
            "slijtage_percentage",
        ]:
            if col not in measurements.columns:
                measurements[col] = ""

        for row_number, row in enumerate(measurements.to_dict("records"), start=2):
            ketting_choice = clean_text(row.get("ketting"))

            if not ketting_choice:
                continue

            component_id = component_lookup.get(ketting_choice)

            if component_id is None:
                parsed_id = extract_id_from_choice(ketting_choice)
                component_id = component_lookup.get(parsed_id)

            if component_id is None:
                continue

            conditie_factor = parse_float(row.get("slijtage_percentage"))

            if conditie_factor is None:
                continue

            selected_file, event_date, event_km = calculate_event_fields(
                row,
                ride_by_file,
                rit_choice_to_file,
                rides,
                component_fiets_lookup=component_fiets_lookup,
                component_field_name="ketting",
            )

            if event_km is None:
                continue

            measurements_by_component.setdefault(component_id, []).append(
                {
                    "row_number": row_number,
                    "event_date": event_date,
                    "event_km": float(event_km),
                    "conditie_factor": float(conditie_factor),
                }
            )

    for component in chain_usage.to_dict("records"):
        component_id = clean_text(component.get("component_id"))

        if not component_id:
            continue

        total_km = parse_float(component.get("km_totaal_in_gebruik"))

        if total_km is None or total_km <= 0:
            continue

        laatste_installatie_kmstand = parse_float(
            component.get("laatste_installatie_kmstand")
        )
        laatste_demontage_kmstand = parse_float(
            component.get("laatste_demontage_kmstand")
        )
        km_sinds_laatste_installatie = parse_float(
            component.get("km_sinds_laatste_installatie")
        )

        vorige_afgesloten_km = 0.0

        if km_sinds_laatste_installatie is not None:
            vorige_afgesloten_km = max(total_km - km_sinds_laatste_installatie, 0.0)
        elif (
            laatste_installatie_kmstand is not None
            and laatste_demontage_kmstand is not None
        ):
            laatste_periode_km = laatste_demontage_kmstand - laatste_installatie_kmstand
            vorige_afgesloten_km = max(total_km - laatste_periode_km, 0.0)

        valid_measurements = []

        for measurement in measurements_by_component.get(component_id, []):
            if laatste_installatie_kmstand is None:
                continue

            meting_component_km = (
                vorige_afgesloten_km
                + measurement["event_km"]
                - laatste_installatie_kmstand
            )

            meting_component_km = max(0.0, min(float(meting_component_km), total_km))

            valid_measurements.append(
                {
                    **measurement,
                    "meting_component_km": meting_component_km,
                }
            )

        valid_measurements = sorted(
            valid_measurements,
            key=lambda item: (
                item["meting_component_km"],
                pd.Timestamp.min if pd.isna(item["event_date"]) else item["event_date"],
                item["row_number"],
            ),
        )

        current_start_km = 0.0
        current_wear_percent = 0.0
        segment_number = 1

        if not valid_measurements:
            segment_rows.append(
                {
                    "component_id": component_id,
                    "rotatiegroep": component.get("rotatiegroep"),
                    "kettingnummer": component.get("kettingnummer"),
                    "weergavenaam": component.get("weergavenaam"),
                    "status_berekend": component.get("status_berekend"),
                    "huidige_fiets": component.get("huidige_fiets"),
                    "segment_volgorde": segment_number,
                    "segment_start_km": 0.0,
                    "segment_end_km": round(total_km, 1),
                    "segment_km": round(total_km, 1),
                    "conditie_factor": pd.NA,
                    "conditie_percentage": pd.NA,
                    "conditie_label": "Onbekend",
                    "bron": "geen geldige meting",
                    "meting_datum": pd.NaT,
                    "meting_kmstand": pd.NA,
                    "meting_component_km": pd.NA,
                    "km_totaal_in_gebruik": round(total_km, 1),
                    "controle": "geen geldige kettingconditie-meting gevonden",
                }
            )
            continue

        for measurement in valid_measurements:
            measurement_km = measurement["meting_component_km"]

            if measurement_km > current_start_km:
                segment_km = measurement_km - current_start_km

                segment_rows.append(
                    {
                        "component_id": component_id,
                        "rotatiegroep": component.get("rotatiegroep"),
                        "kettingnummer": component.get("kettingnummer"),
                        "weergavenaam": component.get("weergavenaam"),
                        "status_berekend": component.get("status_berekend"),
                        "huidige_fiets": component.get("huidige_fiets"),
                        "segment_volgorde": segment_number,
                        "segment_start_km": round(current_start_km, 1),
                        "segment_end_km": round(measurement_km, 1),
                        "segment_km": round(segment_km, 1),
                        "conditie_factor": current_wear_percent,
                        "conditie_percentage": current_wear_percent,
                        "conditie_label": chain_wear_phase_label(current_wear_percent),
                        "bron": "aangenomen tot eerste/volgende drempelmeting",
                        "meting_datum": measurement["event_date"],
                        "meting_kmstand": measurement["event_km"],
                        "meting_component_km": round(measurement_km, 1),
                        "km_totaal_in_gebruik": round(total_km, 1),
                        "controle": "",
                    }
                )

                segment_number += 1
                current_start_km = measurement_km

            current_wear_percent = measurement["conditie_factor"]

        if current_start_km < total_km:
            segment_km = total_km - current_start_km

            segment_rows.append(
                {
                    "component_id": component_id,
                    "rotatiegroep": component.get("rotatiegroep"),
                    "kettingnummer": component.get("kettingnummer"),
                    "weergavenaam": component.get("weergavenaam"),
                    "status_berekend": component.get("status_berekend"),
                    "huidige_fiets": component.get("huidige_fiets"),
                    "segment_volgorde": segment_number,
                    "segment_start_km": round(current_start_km, 1),
                    "segment_end_km": round(total_km, 1),
                    "segment_km": round(segment_km, 1),
                    "conditie_factor": current_wear_percent,
                    "conditie_percentage": current_wear_percent,
                    "conditie_label": chain_wear_phase_label(current_wear_percent),
                    "bron": "laatste bekende slijtagefase",
                    "meting_datum": valid_measurements[-1]["event_date"],
                    "meting_kmstand": valid_measurements[-1]["event_km"],
                    "meting_component_km": round(valid_measurements[-1]["meting_component_km"], 1),
                    "km_totaal_in_gebruik": round(total_km, 1),
                    "controle": "",
                }
            )

    segments = pd.DataFrame(segment_rows)

    for column in SEGMENT_COLUMNS:
        if column not in segments.columns:
            segments[column] = ""

    return segments[SEGMENT_COLUMNS]

def write_usage_sheet(usage, wb=None, save=True):
    # io_opt_single_workbook_save_v1
    owns_workbook = wb is None

    if owns_workbook:
        wb = load_workbook(MAINTENANCE_XLSX)

    try:
        if OUTPUT_SHEET in wb.sheetnames:
            del wb[OUTPUT_SHEET]

        ws = wb.create_sheet(OUTPUT_SHEET)

        for col_idx, header in enumerate(USAGE_COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.value = header
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = PatternFill(
                fill_type="solid",
                start_color="FFD9D9D9",
                end_color="FFD9D9D9",
            )

        for row_idx, row in enumerate(usage.to_dict("records"), start=2):
            for col_idx, header in enumerate(USAGE_COLUMNS, start=1):
                write_output_cell_value(
                    ws.cell(row=row_idx, column=col_idx),
                    row.get(header),
                )

        for column_idx, header in enumerate(USAGE_COLUMNS, start=1):
            col_letter = get_column_letter(column_idx)
            ws.column_dimensions[col_letter].width = min(max(len(header) + 4, 14), 34)

        date_columns = [
            "laatste_installatie_datum",
            "laatste_demontage_datum",
            "laatste_slijtage_datum",
        ]

        number_columns = [
            "laatste_installatie_kmstand",
            "laatste_demontage_kmstand",
            "km_totaal_in_gebruik",
            "km_sinds_laatste_installatie",
            "laatste_slijtage_percentage",
            "laatste_slijtage_kmstand",
            "km_sinds_laatste_slijtagemeting",
        ]

        for row in range(2, ws.max_row + 1):
            for column_name in date_columns:
                col_idx = USAGE_COLUMNS.index(column_name) + 1
                ws.cell(row=row, column=col_idx).number_format = "yyyy-mm-dd hh:mm"

            for column_name in number_columns:
                col_idx = USAGE_COLUMNS.index(column_name) + 1
                ws.cell(row=row, column=col_idx).number_format = "0.0"

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        if save:
            wb.save(MAINTENANCE_XLSX)

    finally:
        if owns_workbook:
            wb.close()



def write_chain_condition_segments_sheet(segments, wb=None, save=True):
    # io_opt_single_workbook_save_v1
    owns_workbook = wb is None

    if owns_workbook:
        wb = load_workbook(MAINTENANCE_XLSX)

    try:
        if SEGMENT_SHEET in wb.sheetnames:
            del wb[SEGMENT_SHEET]

        ws = wb.create_sheet(SEGMENT_SHEET)

        for col_idx, header in enumerate(SEGMENT_COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.value = header
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = PatternFill(
                fill_type="solid",
                start_color="FFD9EAD3",
                end_color="FFD9EAD3",
            )

        for row_idx, row in enumerate(segments.to_dict("records"), start=2):
            for col_idx, header in enumerate(SEGMENT_COLUMNS, start=1):
                write_output_cell_value(
                    ws.cell(row=row_idx, column=col_idx),
                    row.get(header),
                )

        for column_idx, header in enumerate(SEGMENT_COLUMNS, start=1):
            col_letter = get_column_letter(column_idx)
            ws.column_dimensions[col_letter].width = min(max(len(header) + 4, 14), 34)

        date_columns = [
            "meting_datum",
        ]

        number_columns = [
            "segment_start_km",
            "segment_end_km",
            "segment_km",
            "conditie_factor",
            "conditie_percentage",
            "meting_kmstand",
            "meting_component_km",
            "km_totaal_in_gebruik",
        ]

        for row in range(2, ws.max_row + 1):
            for column_name in date_columns:
                col_idx = SEGMENT_COLUMNS.index(column_name) + 1
                ws.cell(row=row, column=col_idx).number_format = "yyyy-mm-dd hh:mm"

            for column_name in number_columns:
                col_idx = SEGMENT_COLUMNS.index(column_name) + 1
                ws.cell(row=row, column=col_idx).number_format = "0.0"

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        if save:
            wb.save(MAINTENANCE_XLSX)

    finally:
        if owns_workbook:
            wb.close()



def main():
    if not MAINTENANCE_XLSX.exists():
        raise FileNotFoundError(f"Maintenance workbook niet gevonden: {MAINTENANCE_XLSX}")

    components = read_sheet("components")
    onderhoud_logboek = read_sheet("onderhoud_logboek")
    fiets_rit_toewijzing = read_sheet("fiets_rit_toewijzing")

    try:
        rit_keuzes = read_sheet("rit_keuzes")
    except Exception:
        rit_keuzes = pd.DataFrame(columns=["rit_keuze", "file_name"])

    try:
        ketting_slijtage_metingen = read_sheet("ketting_slijtage_metingen")
    except Exception:
        ketting_slijtage_metingen = pd.DataFrame()

    components, _ = build_component_lookup(components)
    components = add_display_cassette_ranges(components)

    normalized_reference_count = normalize_component_reference_sheets(components)

    if normalized_reference_count:
        onderhoud_logboek = read_sheet("onderhoud_logboek")

        try:
            ketting_slijtage_metingen = read_sheet("ketting_slijtage_metingen")
        except Exception:
            ketting_slijtage_metingen = pd.DataFrame()

    component_fiets_lookup = build_component_fiets_lookup(components)

    rides, ride_by_file, rit_choice_to_file, current_km_by_fiets = build_ride_lookup(
        fiets_rit_toewijzing,
        rit_keuzes,
    )

    usage = build_usage(
        components=components,
        onderhoud_logboek=onderhoud_logboek,
        rides=rides,
        ride_by_file=ride_by_file,
        rit_choice_to_file=rit_choice_to_file,
        current_km_by_fiets=current_km_by_fiets,
        component_fiets_lookup=component_fiets_lookup,
    )

    usage = add_latest_chain_wear(
        usage=usage,
        ketting_slijtage_metingen=ketting_slijtage_metingen,
        rides=rides,
        ride_by_file=ride_by_file,
        rit_choice_to_file=rit_choice_to_file,
        component_fiets_lookup=component_fiets_lookup,
    )

    chain_condition_segments = build_chain_condition_segments(
        usage=usage,
        ketting_slijtage_metingen=ketting_slijtage_metingen,
        rides=rides,
        ride_by_file=ride_by_file,
        rit_choice_to_file=rit_choice_to_file,
        component_fiets_lookup=component_fiets_lookup,
    )

    wb = load_workbook(MAINTENANCE_XLSX)

    try:
        update_calculated_event_fields(
            rides=rides,
            ride_by_file=ride_by_file,
            rit_choice_to_file=rit_choice_to_file,
            component_fiets_lookup=component_fiets_lookup,
            wb=wb,
            save=False,
        )

        write_usage_sheet(
            usage,
            wb=wb,
            save=False,
        )

        write_chain_condition_segments_sheet(
            chain_condition_segments,
            wb=wb,
            save=False,
        )

        wb.save(MAINTENANCE_XLSX)

    finally:
        wb.close()
    
    print("Klaar.")
    print(f"Componenten verwerkt: {len(usage)}")
    print(f"Tabblad bijgewerkt: {OUTPUT_SHEET}")
    print(f"Bestand: {MAINTENANCE_XLSX}")
    print(f"Conditie-segmenten verwerkt: {len(chain_condition_segments)}")
    print(f"Tabblad bijgewerkt: {SEGMENT_SHEET}")


if __name__ == "__main__":
    main()