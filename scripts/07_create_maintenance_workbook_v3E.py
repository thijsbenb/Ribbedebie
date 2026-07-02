from pathlib import Path
import secrets
import string

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


PROJECT_DIR = Path(r"C:\Users\thijs\garmin-project")
MAINTENANCE_XLSX = PROJECT_DIR / "data" / "input" / "maintenance_v3_test.xlsx"

MAX_ROWS = 500

COMPONENT_NAME_SPEC_SPACER = "        "


SHEETS = {
    "bikes": [
        "volledige_naam",
        "id",
        "roepnaam",
        "schakel_type",
        "aantal_kransjes",
        "rem_type",
        "componenten_groep",
        "actief",
        "notities",
        "controle",
    ],
    "components": [
        "fiets",
        "soort_onderdeel",
        "onderdeel_reeks",
        "naam",
        "id",
        "status",
        "merk",
        "model",
        "aantal_versnellingen",
        "cassette_range",
        "kettingnummer",
        "aantal_schakels",
        "aantal_tanden",
        "specificatie",
        "notities",
        "controle",
    ],
        "onderhoud_logboek": [
        "actie_id",
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "berekende_datum",
        "berekende_rit",
        "berekende_kmstand",
        "controle",
        "notities",
    ],
        "ketting_slijtage_metingen": [
        "meting_id",
        "fiets",
        "ketting",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "berekende_datum",
        "berekende_rit",
        "berekende_kmstand",
        "slijtage_percentage",
        "meetmethode",
        "controle",
        "notities",
    ],
"fiets_rit_toewijzing": [
    "file_name",
    "start_time",
    "garmin_title",
    "distance_km",
    "sport",
    "sub_sport",
    "fiets",
    "controle",
    "notities",
],
    "fiets_keuzes": [
        "fiets_keuze",
        "id",
    ],
"onderdeel_keuzes": [
    "onderdeel_keuze",
    "id",
],
"rit_keuzes": [
    "rit_keuze",
    "file_name",
],
"valid_values": [
    "category",
    "value",
    "label",
    "notes",
],
}


VALID_VALUES = [
    {"category": "boolean", "value": "TRUE", "label": "Ja", "notes": ""},
    {"category": "boolean", "value": "FALSE", "label": "Nee", "notes": ""},

    {"category": "schakel_type", "value": "Mechanisch", "label": "Mechanisch", "notes": ""},
    {"category": "schakel_type", "value": "Elektronisch", "label": "Elektronisch", "notes": ""},

    {"category": "componenten_groep", "value": "Shimano", "label": "Alles Shimano", "notes": ""},
    {"category": "componenten_groep", "value": "SRAM", "label": "Alles SRAM", "notes": ""},
    {"category": "componenten_groep", "value": "Campagnolo", "label": "Alles Campagnolo", "notes": ""},
    {"category": "componenten_groep", "value": "Microshift", "label": "Alles Microshift", "notes": ""},
    {"category": "componenten_groep", "value": "Divers", "label": "Divers / per onderdeel kiezen", "notes": ""},

    {"category": "rem_type", "value": "Velgrem", "label": "Velgrem", "notes": ""},
    {"category": "rem_type", "value": "Mechanische schijfrem", "label": "Mechanische schijfrem", "notes": ""},
    {"category": "rem_type", "value": "Hydraulische schijfrem", "label": "Hydraulische schijfrem", "notes": ""},

    {"category": "soort_onderdeel", "value": "Cassette", "label": "Cassette", "notes": ""},
    {"category": "soort_onderdeel", "value": "Ketting", "label": "Ketting", "notes": ""},
    {"category": "soort_onderdeel", "value": "Groot kettingblad", "label": "Groot kettingblad", "notes": ""},
    {"category": "soort_onderdeel", "value": "Klein kettingblad", "label": "Klein kettingblad", "notes": ""},

    {"category": "soort_onderdeel", "value": "Voorband", "label": "Voorband", "notes": ""},
    {"category": "soort_onderdeel", "value": "Achterband", "label": "Achterband", "notes": ""},
    {"category": "soort_onderdeel", "value": "Binnenband voor", "label": "Binnenband voor", "notes": ""},
    {"category": "soort_onderdeel", "value": "Binnenband achter", "label": "Binnenband achter", "notes": ""},

    {"category": "soort_onderdeel", "value": "Remblokjes voor", "label": "Remblokjes voor", "notes": ""},
    {"category": "soort_onderdeel", "value": "Remblokjes achter", "label": "Remblokjes achter", "notes": ""},
    {"category": "soort_onderdeel", "value": "Schijfremblokjes voor", "label": "Schijfremblokjes voor", "notes": ""},
    {"category": "soort_onderdeel", "value": "Schijfremblokjes achter", "label": "Schijfremblokjes achter", "notes": ""},
    {"category": "soort_onderdeel", "value": "Remschijf voor", "label": "Remschijf voor", "notes": ""},
    {"category": "soort_onderdeel", "value": "Remschijf achter", "label": "Remschijf achter", "notes": ""},

    {"category": "soort_onderdeel", "value": "Schakelkabel voor", "label": "Schakelkabel voor", "notes": ""},
    {"category": "soort_onderdeel", "value": "Schakelkabel achter", "label": "Schakelkabel achter", "notes": ""},

    {"category": "soort_onderdeel", "value": "Hoofdaccu", "label": "Hoofdaccu", "notes": ""},
    {"category": "soort_onderdeel", "value": "Hoofdaccu schakelen", "label": "Hoofdaccu schakelen", "notes": ""},
    {"category": "soort_onderdeel", "value": "Accu voorderailleur", "label": "Accu voorderailleur", "notes": ""},
    {"category": "soort_onderdeel", "value": "Accu achterderailleur", "label": "Accu achterderailleur", "notes": ""},
    {"category": "soort_onderdeel", "value": "Knoopcel linker shifter", "label": "Knoopcel linker shifter", "notes": ""},
    {"category": "soort_onderdeel", "value": "Knoopcel rechter shifter", "label": "Knoopcel rechter shifter", "notes": ""},

    {"category": "soort_onderdeel", "value": "Stuurlint", "label": "Stuurlint", "notes": ""},
    {"category": "soort_onderdeel", "value": "Pedaalplaatjes", "label": "Pedaalplaatjes", "notes": ""},
    {"category": "soort_onderdeel", "value": "Bottom bracket", "label": "Bottom bracket", "notes": ""},
    {"category": "soort_onderdeel", "value": "Balhoofdlagers", "label": "Balhoofdlagers", "notes": ""},
    {"category": "soort_onderdeel", "value": "Derailleurwieltjes", "label": "Derailleurwieltjes", "notes": ""},

    {"category": "component_status", "value": "Besteld", "label": "Besteld", "notes": ""},
    {"category": "component_status", "value": "Op voorraad", "label": "Op voorraad", "notes": ""},
    {"category": "component_status", "value": "Gemonteerd", "label": "Gemonteerd", "notes": ""},
    {"category": "component_status", "value": "Gedemonteerd", "label": "Gedemonteerd", "notes": ""},
    {"category": "component_status", "value": "Definitief uit gebruik", "label": "Definitief uit gebruik", "notes": ""},
    {"category": "component_status", "value": "Onbekend", "label": "Onbekend", "notes": ""},

    {"category": "onderhoud_actie", "value": "Bestellen", "label": "Bestellen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Aanschaffen", "label": "Aanschaffen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Installeren", "label": "Installeren", "notes": ""},
    {"category": "onderhoud_actie", "value": "Demonteren", "label": "Demonteren", "notes": ""},
    {"category": "onderhoud_actie", "value": "Vervangen", "label": "Vervangen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Schoonmaken", "label": "Schoonmaken", "notes": ""},
    {"category": "onderhoud_actie", "value": "Waxen", "label": "Waxen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Smeren", "label": "Smeren", "notes": ""},
    {"category": "onderhoud_actie", "value": "Inspecteren", "label": "Inspecteren", "notes": ""},
    {"category": "onderhoud_actie", "value": "Repareren", "label": "Repareren", "notes": ""},
    {"category": "onderhoud_actie", "value": "Afstellen", "label": "Afstellen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Beurt fietsenmaker", "label": "Beurt fietsenmaker", "notes": ""},
    {"category": "onderhoud_actie", "value": "Accu opladen", "label": "Accu opladen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Batterij vervangen", "label": "Batterij vervangen", "notes": ""},
    {"category": "onderhoud_actie", "value": "Firmware-update", "label": "Firmware-update", "notes": ""},
    {"category": "onderhoud_actie", "value": "Remmen ontluchten", "label": "Remmen ontluchten", "notes": ""},
    {"category": "onderhoud_actie", "value": "Definitief uit gebruik", "label": "Definitief uit gebruik", "notes": ""},

    {"category": "onderhoud_moment_type", "value": "Datum", "label": "Op datum", "notes": ""},
    {"category": "onderhoud_moment_type", "value": "Km-stand", "label": "Op km-stand", "notes": ""},
    {"category": "onderhoud_moment_type", "value": "Voor rit", "label": "Voor rit", "notes": ""},
    {"category": "onderhoud_moment_type", "value": "Na rit", "label": "Na rit", "notes": ""},
    {"category": "onderhoud_moment_type", "value": "Onbekend", "label": "Onbekend", "notes": ""},

    {"category": "component_brand", "value": "Shimano", "label": "Shimano", "notes": ""},
    {"category": "component_brand", "value": "SRAM", "label": "SRAM", "notes": ""},
    {"category": "component_brand", "value": "Campagnolo", "label": "Campagnolo", "notes": ""},
    {"category": "component_brand", "value": "KMC", "label": "KMC", "notes": ""},
    {"category": "component_brand", "value": "Wippermann Connex", "label": "Wippermann Connex", "notes": ""},
    {"category": "component_brand", "value": "YBN", "label": "YBN", "notes": ""},
    {"category": "component_brand", "value": "SunRace", "label": "SunRace", "notes": ""},
    {"category": "component_brand", "value": "Microshift", "label": "Microshift", "notes": ""},
    {"category": "component_brand", "value": "Miche", "label": "Miche", "notes": ""},
    {"category": "component_brand", "value": "FSA", "label": "FSA", "notes": ""},
    {"category": "component_brand", "value": "Praxis", "label": "Praxis", "notes": ""},
    {"category": "component_brand", "value": "Rotor", "label": "Rotor", "notes": ""},

    {"category": "speed_count", "value": "8", "label": "8-speed", "notes": ""},
    {"category": "speed_count", "value": "9", "label": "9-speed", "notes": ""},
    {"category": "speed_count", "value": "10", "label": "10-speed", "notes": ""},
    {"category": "speed_count", "value": "11", "label": "11-speed", "notes": ""},
    {"category": "speed_count", "value": "12", "label": "12-speed", "notes": ""},
    {"category": "speed_count", "value": "13", "label": "13-speed", "notes": ""},

    {"category": "cassette_range", "value": "11–23", "label": "11-23", "notes": ""},
    {"category": "cassette_range", "value": "11–25", "label": "11-25", "notes": ""},
    {"category": "cassette_range", "value": "11–28", "label": "11-28", "notes": ""},
    {"category": "cassette_range", "value": "11–30", "label": "11-30", "notes": ""},
    {"category": "cassette_range", "value": "11–32", "label": "11-32", "notes": ""},
    {"category": "cassette_range", "value": "11–34", "label": "11-34", "notes": ""},
    {"category": "cassette_range", "value": "11–36", "label": "11-36", "notes": ""},
    {"category": "cassette_range", "value": "10–28", "label": "10-28", "notes": ""},
    {"category": "cassette_range", "value": "10–30", "label": "10-30", "notes": ""},
    {"category": "cassette_range", "value": "10–33", "label": "10-33", "notes": ""},
    {"category": "cassette_range", "value": "10–36", "label": "10-36", "notes": ""},
    {"category": "cassette_range", "value": "10–44", "label": "10-44", "notes": ""},
    {"category": "cassette_range", "value": "10–50", "label": "10-50", "notes": ""},
    {"category": "cassette_range", "value": "10–51", "label": "10-51", "notes": ""},
    {"category": "cassette_range", "value": "10–52", "label": "10-52", "notes": ""},

    {"category": "kettingnummer", "value": "1", "label": "Ketting 1", "notes": ""},
    {"category": "kettingnummer", "value": "2", "label": "Ketting 2", "notes": ""},
    {"category": "kettingnummer", "value": "3", "label": "Ketting 3", "notes": ""},
    {"category": "kettingnummer", "value": "4", "label": "Ketting 4", "notes": ""},

    {"category": "aantal_schakels", "value": "108", "label": "108 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "110", "label": "110 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "112", "label": "112 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "114", "label": "114 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "116", "label": "116 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "118", "label": "118 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "120", "label": "120 schakels", "notes": ""},
    {"category": "aantal_schakels", "value": "126", "label": "126 schakels", "notes": ""},

    {"category": "aantal_tanden", "value": "30", "label": "30T", "notes": ""},
    {"category": "aantal_tanden", "value": "32", "label": "32T", "notes": ""},
    {"category": "aantal_tanden", "value": "34", "label": "34T", "notes": ""},
    {"category": "aantal_tanden", "value": "36", "label": "36T", "notes": ""},
    {"category": "aantal_tanden", "value": "39", "label": "39T", "notes": ""},
    {"category": "aantal_tanden", "value": "40", "label": "40T", "notes": ""},
    {"category": "aantal_tanden", "value": "42", "label": "42T", "notes": ""},
    {"category": "aantal_tanden", "value": "44", "label": "44T", "notes": ""},
    {"category": "aantal_tanden", "value": "46", "label": "46T", "notes": ""},
    {"category": "aantal_tanden", "value": "48", "label": "48T", "notes": ""},
    {"category": "aantal_tanden", "value": "50", "label": "50T", "notes": ""},
    {"category": "aantal_tanden", "value": "52", "label": "52T", "notes": ""},
    {"category": "aantal_tanden", "value": "53", "label": "53T", "notes": ""},
    {"category": "aantal_tanden", "value": "54", "label": "54T", "notes": ""},
    {"category": "aantal_tanden", "value": "55", "label": "55T", "notes": ""},
    {"category": "aantal_tanden", "value": "56", "label": "56T", "notes": ""},

    {"category": "ketting_slijtage_percentage", "value": "0.00", "label": "< 0,50% rek", "notes": ""},
    {"category": "ketting_slijtage_percentage", "value": "0.50", "label": "0,50% rek bereikt", "notes": ""},
    {"category": "ketting_slijtage_percentage", "value": "0.75", "label": "0,75% rek bereikt", "notes": ""},

    {"category": "ketting_slijtage_meetmethode", "value": "Kettingchecker", "label": "Kettingchecker", "notes": ""},
    {"category": "ketting_slijtage_meetmethode", "value": "Schuifmaat", "label": "Schuifmaat", "notes": ""},
    {"category": "ketting_slijtage_meetmethode", "value": "Digitale meter", "label": "Digitale meter", "notes": ""},
    {"category": "ketting_slijtage_meetmethode", "value": "Anders", "label": "Anders", "notes": ""},
]

GREEK_REEKS = [
    "alpha",
    "beta",
    "gamma",
    "delta",
    "epsilon",
    "zeta",
    "eta",
    "theta",
    "iota",
    "kappa",
    "lambda",
    "mu",
    "nu",
    "xi",
    "omicron",
    "pi",
    "rho",
    "sigma",
    "tau",
    "upsilon",
    "phi",
    "chi",
    "psi",
    "omega",
]


CHAINRING_REEKS = [
    "orion",
    "lyra",
    "phoenix",
    "atlas",
    "apollo",
    "helios",
    "ares",
    "hermes",
    "zephyr",
    "pegasus",
    "titan",
    "nova",
]


def values_for(category):
    return [
        row["value"]
        for row in VALID_VALUES
        if row["category"] == category
    ]

def list_key(value):
    return str(value).strip().lower().replace(" ", "_")

def add_named_range(wb, name, sheet_name, cell_range):
    try:
        if name in wb.defined_names:
            del wb.defined_names[name]
    except Exception:
        pass

    defined_name = DefinedName(name, attr_text=f"'{sheet_name}'!{cell_range}")

    try:
        wb.defined_names.add(defined_name)
    except AttributeError:
        wb.defined_names.append(defined_name)


def find_header_column(ws, header_name):
    for cell in ws[1]:
        if cell.value == header_name:
            return cell.column

    return None


def clear_data_validations(ws):
    try:
        ws.data_validations.dataValidation = []
    except Exception:
        pass


def style_header(ws):
    header_font = Font(color="000000", bold=True)
    header_alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=False,
    )
    no_fill = PatternFill(fill_type=None)

    for cell in ws[1]:
        cell.fill = no_fill
        cell.font = header_font
        cell.alignment = header_alignment

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def fit_columns_to_headers(ws, min_width=10, max_width=34):
    for cell in ws[1]:
        if cell.value is None:
            continue

        col_letter = get_column_letter(cell.column)
        header_text = str(cell.value)
        width = min(max(len(header_text) + 4, min_width), max_width)
        ws.column_dimensions[col_letter].width = width


def style_id_column(ws, column_name, max_rows=MAX_ROWS):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        return

    col_letter = get_column_letter(col_idx)

    gray_fill = PatternFill(
        fill_type="solid",
        start_color="FFD9D9D9",
        end_color="FFD9D9D9",
    )

    for row in range(1, max_rows + 1):
        ws[f"{col_letter}{row}"].fill = gray_fill


def add_dropdown(ws, column_name, formula1, max_rows=MAX_ROWS):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        print(f"[WARN] Kolom niet gevonden: {ws.title}.{column_name}")
        return

    target_col = get_column_letter(col_idx)

    validation = DataValidation(
        type="list",
        formula1=formula1,
        allow_blank=True,
    )

    validation.showDropDown = False
    validation.showErrorMessage = True
    validation.errorStyle = "stop"
    validation.errorTitle = "Ongeldige waarde"
    validation.error = "Kies een waarde uit de dropdown of laat de cel leeg."

    ws.add_data_validation(validation)
    validation.add(f"{target_col}2:{target_col}{max_rows}")

    print(f"[DROPDOWN] {ws.title}.{column_name} -> {target_col}2:{target_col}{max_rows}")


def set_text_format(ws, column_name, max_rows=MAX_ROWS):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        return

    target_col = get_column_letter(col_idx)

    for row in range(2, max_rows + 1):
        ws[f"{target_col}{row}"].number_format = "@"


def set_number_format(ws, column_name, max_rows=MAX_ROWS):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        return

    target_col = get_column_letter(col_idx)

    for row in range(2, max_rows + 1):
        ws[f"{target_col}{row}"].number_format = "0"

def set_date_format(ws, column_name, max_rows=MAX_ROWS):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        return

    target_col = get_column_letter(col_idx)

    for row in range(2, max_rows + 1):
        ws[f"{target_col}{row}"].number_format = "yyyy-mm-dd"

def set_formula_if_blank_or_formula(cell, formula):
    current_value = cell.value

    if current_value is None or current_value == "":
        cell.value = formula
        return

    if isinstance(current_value, str) and current_value.startswith("="):
        cell.value = formula


def create_lists_sheet(wb):
    if "lists" in wb.sheetnames:
        del wb["lists"]

    ws = wb.create_sheet("lists")

    list_map = {
        "schakel_type_values": values_for("schakel_type"),
        "componenten_groep_values": values_for("componenten_groep"),
        "speed_count_values": values_for("speed_count"),
        "rem_type_values": values_for("rem_type"),
        "boolean_values": values_for("boolean"),
        "soort_onderdeel_values": values_for("soort_onderdeel"),
        "component_status_values": values_for("component_status"),
        "onderhoud_actie_values": values_for("onderhoud_actie"),
        "onderhoud_moment_type_values": values_for("onderhoud_moment_type"),
        "component_brand_values": values_for("component_brand"),
        "cassette_range_values": values_for("cassette_range"),
        "kettingnummer_values": values_for("kettingnummer"),
        "aantal_schakels_values": values_for("aantal_schakels"),
        "aantal_tanden_values": values_for("aantal_tanden"),
        "ketting_slijtage_percentage_values": values_for("ketting_slijtage_percentage"),
        "ketting_slijtage_meetmethode_values": values_for("ketting_slijtage_meetmethode"),
        "greek_reeks": GREEK_REEKS,
        "chainring_reeks": CHAINRING_REEKS,
        "empty_reeks": [""],
    }

    named_ranges = {}

    for col_idx, (name, values) in enumerate(list_map.items(), start=1):
        col_letter = get_column_letter(col_idx)
        ws[f"{col_letter}1"] = name

        for row_idx, value in enumerate(values, start=2):
            cell = ws[f"{col_letter}{row_idx}"]
            cell.number_format = "@"
            cell.value = value

        end_row = max(2, len(values) + 1)
        cell_range = f"${col_letter}$2:${col_letter}${end_row}"
        named_ranges[name] = cell_range

        add_named_range(wb, name, "lists", cell_range)
        ws.column_dimensions[col_letter].width = max(14, min(len(name) + 2, 28))

    add_named_range(wb, "cassette_reeks", "lists", named_ranges["greek_reeks"])
    add_named_range(wb, "ketting_reeks", "lists", named_ranges["greek_reeks"])
    add_named_range(wb, "groot_kettingblad_reeks", "lists", named_ranges["chainring_reeks"])
    add_named_range(wb, "klein_kettingblad_reeks", "lists", named_ranges["chainring_reeks"])

    empty_types = [
        value
        for value in values_for("soort_onderdeel")
        if value not in [
            "Cassette",
            "Ketting",
            "Groot kettingblad",
            "Klein kettingblad",
        ]
    ]

    for component_type in empty_types:
        add_named_range(
            wb,
            f"{list_key(component_type)}_reeks",
            "lists",
            named_ranges["empty_reeks"],
        )

    ws.sheet_state = "hidden"


def add_workbook_named_ranges(wb):
    add_named_range(wb, "fiets_lijst", "fiets_keuzes", f"$A$2:$A${MAX_ROWS}")
    add_named_range(wb, "onderdeel_lijst", "onderdeel_keuzes", f"$A$2:$A${MAX_ROWS}")
    add_named_range(wb, "rit_lijst", "rit_keuzes", f"$A$2:$A${MAX_ROWS}")


def refresh_valid_values_sheet(wb):
    ws = wb["valid_values"]

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for col_idx, header in enumerate(SHEETS["valid_values"], start=1):
        ws.cell(row=1, column=col_idx).value = header

    for row_idx, row_data in enumerate(VALID_VALUES, start=2):
        for col_idx, header in enumerate(SHEETS["valid_values"], start=1):
            ws.cell(row=row_idx, column=col_idx).value = row_data[header]


def excel_if_chain(test_cell, pairs, default_expr):
    result = default_expr

    for value, output in reversed(pairs):
        result = f'IF({test_cell}="{value}","{output}",{result})'

    return result


def bike_id_from_choice_expr(row):
    return (
        f'IFERROR('
        f'INDEX(\'fiets_keuzes\'!$B:$B,'
        f'MATCH($A{row},\'fiets_keuzes\'!$A:$A,0)'
        f'),"")'
    )


def bike_lookup_expr(row, bike_field_name):
    bike_id = bike_id_from_choice_expr(row)

    return (
        f'IFERROR('
        f'INDEX(\'bikes\'!$A:$J,'
        f'MATCH({bike_id},\'bikes\'!$B:$B,0),'
        f'MATCH("{bike_field_name}",\'bikes\'!$A$1:$J$1,0)'
        f'),"")'
    )


def bike_display_name_expr(row):
    roepnaam = bike_lookup_expr(row, "roepnaam")
    volledige_naam = bike_lookup_expr(row, "volledige_naam")

    return f'IF({roepnaam}<>"",{roepnaam},{volledige_naam})'


def default_component_brand_formula(row):
    componenten_groep = bike_lookup_expr(row, "componenten_groep")

    return (
        f'=IF(OR($A{row}="",$B{row}=""),"",'
        f'IF(OR($B{row}="Cassette",$B{row}="Ketting",'
        f'$B{row}="Groot kettingblad",$B{row}="Klein kettingblad"),'
        f'IF({componenten_groep}="Divers","",{componenten_groep}),'
        f'""))'
    )


def default_speed_count_formula(row):
    aantal_kransjes = bike_lookup_expr(row, "aantal_kransjes")

    return (
        f'=IF(OR($A{row}="",$B{row}=""),"",'
        f'IF(OR($B{row}="Cassette",$B{row}="Ketting"),'
        f'{aantal_kransjes},'
        f'""))'
    )


def normalized_cassette_range_expr(value_expr):
    return (
        f'SUBSTITUTE('
        f'SUBSTITUTE('
        f'SUBSTITUTE({value_expr},"–","/"),'
        f'"—","/"),'
        f'"-","/")'
    )


def component_display_name_formula(row, max_rows=MAX_ROWS):
    fietsnaam = bike_display_name_expr(row)

    reeks_title = (
        f'IF($C{row}<>"",'
        f'UPPER(LEFT(TRIM($C{row}),1))&MID(TRIM($C{row}),2,255),'
        f'"")'
    )

    title = (
        f'$B{row}'
        f'&IF({reeks_title}<>""," "&{reeks_title},"")'
        f'&IF(AND($B{row}="Ketting",$K{row}<>"")," "&TEXT($K{row},"@"),"")'
    )

    same_row_range = normalized_cassette_range_expr(
        f'TEXT($J{row},"@")'
    )

    cassette_lookup_row = (
        f'AGGREGATE(15,6,'
        f'ROW($J$2:$J${max_rows})/'
        f'(($A$2:$A${max_rows}=$A{row})'
        f'*($B$2:$B${max_rows}="Cassette")'
        f'*($C$2:$C${max_rows}=$C{row})'
        f'*($J$2:$J${max_rows}<>"")),'
        f'1)'
    )

    group_range = normalized_cassette_range_expr(
        f'INDEX($J:$J,{cassette_lookup_row})'
    )

    cassette_range = (
        f'IF($J{row}<>"",'
        f'{same_row_range},'
        f'IFERROR({group_range},""))'
    )

    spec = (
        f'IF(OR($B{row}="Cassette",$B{row}="Ketting"),'
        f'{cassette_range},'
        f'IF(OR($B{row}="Groot kettingblad",$B{row}="Klein kettingblad"),'
        f'IF($M{row}<>"",TEXT($M{row},"@")&"T",""),'
        f'""))'
    )

    suffix = (
        f'IF({spec}<>"",'
        f'{spec}&" - "&{fietsnaam},'
        f'{fietsnaam})'
    )

    return (
        f'=IF(OR($A{row}="",$B{row}="",{fietsnaam}=""),"",'
        f'{title}&"{COMPONENT_NAME_SPEC_SPACER}("&{suffix}&")")'
    )


def generate_unique_id(prefix, existing_ids):
    alphabet = string.ascii_uppercase + string.digits

    while True:
        suffix = "".join(secrets.choice(alphabet) for _ in range(6))
        new_id = f"{prefix}-{suffix}"

        if new_id not in existing_ids:
            existing_ids.add(new_id)
            return new_id


def cell_has_real_value(cell):
    value = cell.value

    if value is None:
        return False

    if isinstance(value, str):
        stripped = value.strip()

        if stripped == "":
            return False

        if stripped.startswith("="):
            return False

    return True


def row_has_input(ws, row, column_names):
    for column_name in column_names:
        col_idx = find_header_column(ws, column_name)

        if col_idx is None:
            continue

        if cell_has_real_value(ws.cell(row=row, column=col_idx)):
            return True

    return False


def collect_existing_ids(ws, id_column_name):
    existing_ids = set()
    id_col = find_header_column(ws, id_column_name)

    if id_col is None:
        return existing_ids

    for row in range(2, MAX_ROWS + 1):
        value = ws.cell(row=row, column=id_col).value

        if value is None:
            continue

        value = str(value).strip()

        if value:
            existing_ids.add(value)

    return existing_ids


def fill_missing_ids(ws, id_column_name, prefix, input_columns):
    id_col = find_header_column(ws, id_column_name)

    if id_col is None:
        print(f"[WARN] {ws.title}.{id_column_name} ontbreekt.")
        return 0

    existing_ids = collect_existing_ids(ws, id_column_name)
    count = 0

    for row in range(2, MAX_ROWS + 1):
        id_cell = ws.cell(row=row, column=id_col)

        if cell_has_real_value(id_cell):
            continue

        if not row_has_input(ws, row, input_columns):
            continue

        id_cell.value = generate_unique_id(prefix, existing_ids)
        count += 1

    return count


def add_bike_formulas(ws, max_rows=MAX_ROWS):
    controle_col = find_header_column(ws, "controle")

    if controle_col is None:
        print("[WARN] bikes.controle ontbreekt.")
        return

    for row in range(2, max_rows + 1):
        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=controle_col),
            (
                f'=IF(COUNTA($A{row},$C{row}:$I{row})=0,"",'
                f'IF($A{row}="","volledige_naam ontbreekt; ","")&'
                f'IF($C{row}="","roepnaam ontbreekt; ","")&'
                f'IF($D{row}="","schakel_type ontbreekt; ","")&'
                f'IF($E{row}="","aantal_kransjes ontbreekt; ","")&'
                f'IF($F{row}="","rem_type ontbreekt; ","")&'
                f'IF($G{row}="","componenten_groep ontbreekt; ","")&'
                f'IF($H{row}="","actief ontbreekt; ",""))'
            ),
        )


def add_choice_sheet_formulas(wb, max_rows=MAX_ROWS):
    ws_fiets = wb["fiets_keuzes"]
    ws_onderdeel = wb["onderdeel_keuzes"]

    for row in range(2, max_rows + 1):
        ws_fiets.cell(row=row, column=1).value = (
            f'=IF(OR(bikes!$B{row}="",bikes!$C{row}=""),"",'
            f'UPPER(bikes!$C{row})&" ("&bikes!$B{row}&")")'
        )
        ws_fiets.cell(row=row, column=2).value = (
            f'=IF(bikes!$B{row}="","",bikes!$B{row})'
        )

        ws_onderdeel.cell(row=row, column=1).value = (
            f'=IF(OR(components!$D{row}="",components!$E{row}=""),"",'
            f'components!$D{row}&" ("&components!$E{row}&")")'
        )
        ws_onderdeel.cell(row=row, column=2).value = (
            f'=IF(components!$E{row}="","",components!$E{row})'
        )


def add_component_formulas(ws, max_rows=MAX_ROWS):
    naam_col = find_header_column(ws, "naam")
    controle_col = find_header_column(ws, "controle")
    merk_col = find_header_column(ws, "merk")
    aantal_versnellingen_col = find_header_column(ws, "aantal_versnellingen")

    if (
        naam_col is None
        or controle_col is None
        or merk_col is None
        or aantal_versnellingen_col is None
    ):
        print("[WARN] components.naam, controle, merk of aantal_versnellingen ontbreekt.")
        return

    for row in range(2, max_rows + 1):
        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=merk_col),
            default_component_brand_formula(row),
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=aantal_versnellingen_col),
            default_speed_count_formula(row),
        )

        type_label = excel_if_chain(
            f"$B{row}",
            [
                ("Cassette", "CASSETTE"),
                ("Ketting", "KETTING"),
                ("Groot kettingblad", "GROOTBLAD"),
                ("Klein kettingblad", "KLEINBLAD"),
                ("Voorband", "BUITENBAND-VOOR"),
                ("Achterband", "BUITENBAND-ACHTER"),
                ("Binnenband voor", "BINNENBAND-VOOR"),
                ("Binnenband achter", "BINNENBAND-ACHTER"),
                ("Remblokjes voor", "VELGREMBLOKJES-VOOR"),
                ("Remblokjes achter", "VELGREMBLOKJES-ACHTER"),
                ("Schijfremblokjes voor", "SCHIJFREMBLOKJES-VOOR"),
                ("Schijfremblokjes achter", "SCHIJFREMBLOKJES-ACHTER"),
                ("Remschijf voor", "REMSCHIJF-VOOR"),
                ("Remschijf achter", "REMSCHIJF-ACHTER"),
                ("Schakelkabel voor", "SCHAKELKABEL-VOOR"),
                ("Schakelkabel achter", "SCHAKELKABEL-ACHTER"),
                ("Hoofdaccu", "HOOFDACCU"),
                ("Hoofdaccu schakelen", "HOOFDACCU-SCHAKELEN"),
                ("Accu voorderailleur", "ACCU-VOORDERAILLEUR"),
                ("Accu achterderailleur", "ACCU-ACHTERDERAILLEUR"),
                ("Knoopcel linker shifter", "KNOOPCEL-SHIFTER-LINKS"),
                ("Knoopcel rechter shifter", "KNOOPCEL-SHIFTER-RECHTS"),
                ("Stuurlint", "STUURLINT"),
                ("Pedaalplaatjes", "PLAATJES"),
                ("Bottom bracket", "BOTTOM-BRACKET"),
                ("Balhoofdlagers", "BALHOOFDLAGERS"),
                ("Derailleurwieltjes", "DERAILLEURWIELTJES"),
            ],
            f"UPPER($B{row})",
        )

        type_specs = (
            f'IF($B{row}="Cassette",'
            f'IF($J{row}<>"","-"&SUBSTITUTE(TEXT($J{row},"@"),"–","-"),""),'
            f'IF($B{row}="Ketting",'
            f'IF($K{row}<>"","-"&TEXT($K{row},"@"),"")'
            f'&IF($L{row}<>"","-"&TEXT($L{row},"@")&"L",""),'
            f'IF(OR($B{row}="Groot kettingblad",$B{row}="Klein kettingblad"),'
            f'IF($M{row}<>"","-"&TEXT($M{row},"@")&"T",""),"")))'
        )

        fietsnaam = bike_display_name_expr(row)

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=naam_col),
            component_display_name_formula(row),
        )

        componenten_groep = bike_lookup_expr(row, "componenten_groep")
        aantal_kransjes = bike_lookup_expr(row, "aantal_kransjes")

        rem_type = bike_lookup_expr(row, "rem_type")
        schakel_type = bike_lookup_expr(row, "schakel_type")

        controle_parts = [
            f'IF(AND($A{row}<>"",COUNTIF(\'fiets_keuzes\'!$A:$A,$A{row})=0),"fiets niet gevonden in fiets_keuzes; ","")',

            f'IF(AND($B{row}<>"Cassette",$J{row}<>""),"cassette_range ingevuld bij niet-cassette; ","")',

            f'IF(AND($B{row}<>"Cassette",$B{row}<>"Ketting",$I{row}<>""),"aantal_versnellingen ingevuld bij niet-cassette/ketting; ","")',

            f'IF(AND($B{row}<>"Ketting",OR($K{row}<>"",$L{row}<>"")),"kettingnummer/aantal_schakels ingevuld bij niet-ketting; ","")',

            f'IF(AND($B{row}<>"Groot kettingblad",$B{row}<>"Klein kettingblad",$M{row}<>""),"aantal_tanden ingevuld bij niet-kettingblad; ","")',

            f'IF(AND($B{row}<>"Cassette",$B{row}<>"Ketting",$B{row}<>"Groot kettingblad",$B{row}<>"Klein kettingblad",$C{row}<>""),"onderdeel_reeks ingevuld bij onderdeel zonder reeks; ","")',

            f'IF(AND(OR($B{row}="Cassette",$B{row}="Ketting"),$I{row}<>"",{aantal_kransjes}<>"",TRIM($I{row}&"")<>TRIM({aantal_kransjes}&"")),"aantal_versnellingen wijkt af van fiets aantal_kransjes; ","")',

            f'IF(AND(OR($B{row}="Cassette",$B{row}="Ketting",$B{row}="Groot kettingblad",$B{row}="Klein kettingblad"),{componenten_groep}<>"",{componenten_groep}<>"Divers",$G{row}<>"",UPPER(TRIM($G{row}))<>UPPER(TRIM({componenten_groep}))),"merk wijkt af van fiets componenten_groep; ","")',

            f'IF(AND(OR($B{row}="Remblokjes voor",$B{row}="Remblokjes achter"),OR({rem_type}="Mechanische schijfrem",{rem_type}="Hydraulische schijfrem")),"velgremblokjes niet logisch bij fiets met schijfremmen; ","")',

            f'IF(AND(OR($B{row}="Schijfremblokjes voor",$B{row}="Schijfremblokjes achter",$B{row}="Remschijf voor",$B{row}="Remschijf achter"),{rem_type}="Velgrem"),"schijfremonderdeel niet logisch bij fiets met velgremmen; ","")',

            f'IF(AND(OR($B{row}="Hoofdaccu schakelen",$B{row}="Accu voorderailleur",$B{row}="Accu achterderailleur",$B{row}="Knoopcel linker shifter",$B{row}="Knoopcel rechter shifter"),{schakel_type}="Mechanisch"),"elektronisch schakelonderdeel niet logisch bij mechanische schakeling; ","")',
        ]

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=controle_col),
            "=" + "&".join(controle_parts),
        )


def add_component_conditional_formatting(ws, max_rows=MAX_ROWS):
    ws.conditional_formatting._cf_rules.clear()

    gray_fill = PatternFill(
        fill_type="solid",
        start_color="FFD9D9D9",
        end_color="FFD9D9D9",
    )

    ws.conditional_formatting.add(
        f"C2:C{max_rows}",
        FormulaRule(
            formula=[
                '($B2<>"")*($B2<>"Cassette")*($B2<>"Ketting")*($B2<>"Groot kettingblad")*($B2<>"Klein kettingblad")'
            ],
            fill=gray_fill,
        ),
    )

    ws.conditional_formatting.add(
        f"I2:I{max_rows}",
        FormulaRule(
            formula=['($B2<>"")*($B2<>"Cassette")*($B2<>"Ketting")'],
            fill=gray_fill,
        ),
    )

    ws.conditional_formatting.add(
        f"J2:J{max_rows}",
        FormulaRule(
            formula=['($B2<>"")*($B2<>"Cassette")'],
            fill=gray_fill,
        ),
    )

    ws.conditional_formatting.add(
        f"K2:L{max_rows}",
        FormulaRule(
            formula=['($B2<>"")*($B2<>"Ketting")'],
            fill=gray_fill,
        ),
    )

    ws.conditional_formatting.add(
        f"M2:M{max_rows}",
        FormulaRule(
            formula=['($B2<>"")*($B2<>"Groot kettingblad")*($B2<>"Klein kettingblad")'],
            fill=gray_fill,
        ),
    )

def add_onderhoud_logboek_formulas(ws, max_rows=MAX_ROWS):
    berekende_datum_col = find_header_column(ws, "berekende_datum")
    berekende_rit_col = find_header_column(ws, "berekende_rit")
    berekende_kmstand_col = find_header_column(ws, "berekende_kmstand")
    controle_col = find_header_column(ws, "controle")

    if (
        berekende_datum_col is None
        or berekende_rit_col is None
        or berekende_kmstand_col is None
        or controle_col is None
    ):
        print(
            "[WARN] onderhoud_logboek.berekende_datum, "
            "berekende_rit, berekende_kmstand of controle ontbreekt."
        )
        return

    for row in range(2, max_rows + 1):
        selected_ride_file = (
            f'IFERROR('
            f'INDEX(\'rit_keuzes\'!$B:$B,'
            f'MATCH($G{row},\'rit_keuzes\'!$A:$A,0)'
            f'),"")'
        )

        selected_ride_start = (
            f'IFERROR('
            f'INDEX(\'fiets_rit_toewijzing\'!$B:$B,'
            f'MATCH($J{row},\'fiets_rit_toewijzing\'!$A:$A,0)'
            f'),"")'
        )

        date_last_ride_start = (
            f'IFERROR('
            f'MAXIFS('
            f'\'fiets_rit_toewijzing\'!$B:$B,'
            f'\'fiets_rit_toewijzing\'!$G:$G,$C{row},'
            f'\'fiets_rit_toewijzing\'!$B:$B,"<"&($F{row}+1)'
            f'),"")'
        )

        date_last_ride_file = (
            f'IF({date_last_ride_start}="", "",'
            f'IFERROR('
            f'INDEX(\'fiets_rit_toewijzing\'!$A:$A,'
            f'MATCH({date_last_ride_start},\'fiets_rit_toewijzing\'!$B:$B,0)'
            f'),""))'
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=berekende_rit_col),
            (
                f'=IF($E{row}="Datum",'
                f'IF(OR($C{row}="",$F{row}=""),"",{date_last_ride_file}),'
                f'IF($G{row}="","",{selected_ride_file})'
                f')'
            ),
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=berekende_datum_col),
            (
                f'=IF($E{row}="Datum",$F{row},'
                f'IF(OR($E{row}="Voor rit",$E{row}="Na rit"),'
                f'{selected_ride_start},'
                f'""))'
            ),
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=berekende_kmstand_col),
            (
                f'=IF($E{row}="Km-stand",$H{row},'
                f'IF($E{row}="Datum",'
                f'IF(OR($C{row}="",$F{row}=""),"",'
                f'SUMIFS('
                f'\'fiets_rit_toewijzing\'!$D:$D,'
                f'\'fiets_rit_toewijzing\'!$G:$G,$C{row},'
                f'\'fiets_rit_toewijzing\'!$B:$B,"<"&($F{row}+1)'
                f')),'
                f'IF($E{row}="Voor rit",'
                f'IF(OR($C{row}="",{selected_ride_start}=""),"",'
                f'SUMIFS('
                f'\'fiets_rit_toewijzing\'!$D:$D,'
                f'\'fiets_rit_toewijzing\'!$G:$G,$C{row},'
                f'\'fiets_rit_toewijzing\'!$B:$B,"<"&{selected_ride_start}'
                f')),'
                f'IF($E{row}="Na rit",'
                f'IF(OR($C{row}="",{selected_ride_start}=""),"",'
                f'SUMIFS('
                f'\'fiets_rit_toewijzing\'!$D:$D,'
                f'\'fiets_rit_toewijzing\'!$G:$G,$C{row},'
                f'\'fiets_rit_toewijzing\'!$B:$B,"<="&{selected_ride_start}'
                f')),'
                f'""))))'
            ),
        )

        row_empty = (
            f'AND($B{row}="",'
            f'$C{row}="",'
            f'$D{row}="",'
            f'$E{row}="",'
            f'$F{row}="",'
            f'$G{row}="",'
            f'$H{row}="",'
            f'$M{row}="")'
        )

        onderdeel_verplicht = (
            f'OR('
            f'$B{row}="Aanschaffen",'
            f'$B{row}="Installeren",'
            f'$B{row}="Demonteren",'
            f'$B{row}="Vervangen",'
            f'$B{row}="Definitief uit gebruik",'
            f'$B{row}="Waxen",'
            f'$B{row}="Smeren",'
            f'$B{row}="Accu opladen",'
            f'$B{row}="Batterij vervangen"'
            f')'
        )

        controle_parts = [
            f'IF(AND(NOT({row_empty}),$B{row}=""),"actie ontbreekt; ","")',

            f'IF(AND($B{row}<>"",$C{row}=""),"fiets ontbreekt; ","")',

            f'IF(AND($B{row}<>"",$E{row}=""),"moment_type ontbreekt; ","")',

            f'IF(AND($B{row}<>"",COUNTIF(onderhoud_actie_values,$B{row})=0),"ongeldige actie; ","")',

            f'IF(AND($E{row}<>"",COUNTIF(onderhoud_moment_type_values,$E{row})=0),"ongeldig moment_type; ","")',

            f'IF(AND($C{row}<>"",COUNTIF(fiets_lijst,$C{row})=0),"fiets niet gevonden in fiets_keuzes; ","")',

            f'IF(AND($D{row}<>"",COUNTIF(onderdeel_lijst,$D{row})=0),"onderdeel niet gevonden in onderdeel_keuzes; ","")',

            f'IF(AND({onderdeel_verplicht},$D{row}=""),"onderdeel ontbreekt bij deze actie; ","")',

            f'IF(AND($E{row}="Datum",$F{row}=""),"datum ontbreekt; ","")',

            f'IF(AND($E{row}="Datum",OR($G{row}<>"",$H{row}<>"")),"bij moment_type Datum liever rit/kmstand leeg laten; ","")',

            f'IF(AND($E{row}="Km-stand",$H{row}=""),"kmstand ontbreekt; ","")',

            f'IF(AND($E{row}="Km-stand",OR($F{row}<>"",$G{row}<>"")),"bij moment_type Km-stand liever datum/rit leeg laten; ","")',

            f'IF(AND(OR($E{row}="Voor rit",$E{row}="Na rit"),$G{row}=""),"rit ontbreekt; ","")',

            f'IF(AND(OR($E{row}="Voor rit",$E{row}="Na rit"),OR($F{row}<>"",$H{row}<>"")),"bij Voor rit/Na rit liever datum/kmstand leeg laten; ","")',

            f'IF(AND($E{row}="Onbekend",OR($F{row}<>"",$G{row}<>"",$H{row}<>"")),"bij moment_type Onbekend liever datum/rit/kmstand leeg laten; ","")',
        ]

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=controle_col),
            f'=IF({row_empty},"",' + "&".join(controle_parts) + ")",
        )

def add_onderhoud_logboek_conditional_formatting(ws, max_rows=MAX_ROWS):
    ws.conditional_formatting._cf_rules.clear()

    gray_fill = PatternFill(
        fill_type="solid",
        start_color="FFD9D9D9",
        end_color="FFD9D9D9",
    )

    # datum alleen gebruiken bij moment_type = Datum
    ws.conditional_formatting.add(
        f"F2:F{max_rows}",
        FormulaRule(
            formula=['OR($E2="",$E2<>"Datum")'],
            fill=gray_fill,
        ),
    )

    # rit alleen gebruiken bij moment_type = Voor rit of Na rit
    ws.conditional_formatting.add(
        f"G2:G{max_rows}",
        FormulaRule(
            formula=['AND($E2<>"Voor rit",$E2<>"Na rit")'],
            fill=gray_fill,
        ),
    )

    # kmstand alleen gebruiken bij moment_type = Km-stand
    ws.conditional_formatting.add(
        f"H2:H{max_rows}",
        FormulaRule(
            formula=['OR($E2="",$E2<>"Km-stand")'],
            fill=gray_fill,
        ),
    )

    # berekende velden altijd grijs
    ws.conditional_formatting.add(
        f"I2:K{max_rows}",
        FormulaRule(
            formula=["TRUE"],
            fill=gray_fill,
        ),
    )

def add_ketting_slijtage_formulas(ws, max_rows=MAX_ROWS):
    berekende_datum_col = find_header_column(ws, "berekende_datum")
    berekende_rit_col = find_header_column(ws, "berekende_rit")
    berekende_kmstand_col = find_header_column(ws, "berekende_kmstand")
    controle_col = find_header_column(ws, "controle")

    if (
        berekende_datum_col is None
        or berekende_rit_col is None
        or berekende_kmstand_col is None
        or controle_col is None
    ):
        print(
            "[WARN] ketting_slijtage_metingen.berekende_datum, "
            "berekende_rit, berekende_kmstand of controle ontbreekt."
        )
        return

    for row in range(2, max_rows + 1):
        selected_ride_file = (
            f'IFERROR('
            f'INDEX(\'rit_keuzes\'!$B:$B,'
            f'MATCH($F{row},\'rit_keuzes\'!$A:$A,0)'
            f'),"")'
        )

        selected_ride_start = (
            f'IFERROR('
            f'INDEX(\'fiets_rit_toewijzing\'!$B:$B,'
            f'MATCH($I{row},\'fiets_rit_toewijzing\'!$A:$A,0)'
            f'),"")'
        )

        ketting_id = (
            f'IFERROR('
            f'INDEX(\'onderdeel_keuzes\'!$B:$B,'
            f'MATCH($C{row},\'onderdeel_keuzes\'!$A:$A,0)'
            f'),"")'
        )

        ketting_type = (
            f'IFERROR('
            f'INDEX(\'components\'!$B:$B,'
            f'MATCH({ketting_id},\'components\'!$E:$E,0)'
            f'),"")'
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=berekende_rit_col),
            (
                f'=IF($F{row}="","",'
                f'{selected_ride_file})'
            ),
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=berekende_datum_col),
            (
                f'=IF($D{row}="Datum",$E{row},'
                f'IF(OR($D{row}="Voor rit",$D{row}="Na rit"),'
                f'{selected_ride_start},'
                f'""))'
            ),
        )

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=berekende_kmstand_col),
            (
                f'=IF($D{row}="Km-stand",$G{row},'
                f'IF($D{row}="Voor rit",'
                f'IF(OR($B{row}="",{selected_ride_start}=""),"",'
                f'SUMIFS('
                f'\'fiets_rit_toewijzing\'!$D:$D,'
                f'\'fiets_rit_toewijzing\'!$G:$G,$B{row},'
                f'\'fiets_rit_toewijzing\'!$B:$B,"<"&{selected_ride_start}'
                f')),'
                f'IF($D{row}="Na rit",'
                f'IF(OR($B{row}="",{selected_ride_start}=""),"",'
                f'SUMIFS('
                f'\'fiets_rit_toewijzing\'!$D:$D,'
                f'\'fiets_rit_toewijzing\'!$G:$G,$B{row},'
                f'\'fiets_rit_toewijzing\'!$B:$B,"<="&{selected_ride_start}'
                f')),'
                f'"")))'
            ),
        )

        row_empty = (
            f'AND($B{row}="",'
            f'$C{row}="",'
            f'$D{row}="",'
            f'$E{row}="",'
            f'$F{row}="",'
            f'$G{row}="",'
            f'$K{row}="",'
            f'$L{row}="",'
            f'$N{row}="")'
        )

        controle_parts = [
            f'IF(AND(NOT({row_empty}),$B{row}=""),"fiets ontbreekt; ","")',

            f'IF(AND(NOT({row_empty}),$C{row}=""),"ketting ontbreekt; ","")',

            f'IF(AND(NOT({row_empty}),$D{row}=""),"moment_type ontbreekt; ","")',

            f'IF(AND(NOT({row_empty}),$K{row}=""),"slijtage_percentage ontbreekt; ","")',

            f'IF(AND(NOT({row_empty}),$L{row}=""),"meetmethode ontbreekt; ","")',

            f'IF(AND($B{row}<>"",COUNTIF(fiets_lijst,$B{row})=0),"fiets niet gevonden in fiets_keuzes; ","")',

            f'IF(AND($C{row}<>"",COUNTIF(onderdeel_lijst,$C{row})=0),"ketting niet gevonden in onderdeel_keuzes; ","")',

            f'IF(AND($C{row}<>"",{ketting_type}<>"",{ketting_type}<>"Ketting"),"gekozen onderdeel is geen ketting; ","")',

            f'IF(AND($D{row}<>"",COUNTIF(onderhoud_moment_type_values,$D{row})=0),"ongeldig moment_type; ","")',

            f'IF(AND($K{row}<>"",COUNTIF(ketting_slijtage_percentage_values,$K{row})=0),"ongeldig slijtage_percentage; ","")',

            f'IF(AND($L{row}<>"",COUNTIF(ketting_slijtage_meetmethode_values,$L{row})=0),"ongeldige meetmethode; ","")',

            f'IF(AND($D{row}="Datum",$E{row}=""),"datum ontbreekt; ","")',

            f'IF(AND($D{row}="Datum",OR($F{row}<>"",$G{row}<>"")),"bij moment_type Datum liever rit/kmstand leeg laten; ","")',

            f'IF(AND($D{row}="Km-stand",$G{row}=""),"kmstand ontbreekt; ","")',

            f'IF(AND($D{row}="Km-stand",OR($E{row}<>"",$F{row}<>"")),"bij moment_type Km-stand liever datum/rit leeg laten; ","")',

            f'IF(AND(OR($D{row}="Voor rit",$D{row}="Na rit"),$F{row}=""),"rit ontbreekt; ","")',

            f'IF(AND(OR($D{row}="Voor rit",$D{row}="Na rit"),OR($E{row}<>"",$G{row}<>"")),"bij Voor rit/Na rit liever datum/kmstand leeg laten; ","")',
        ]

        set_formula_if_blank_or_formula(
            ws.cell(row=row, column=controle_col),
            f'=IF({row_empty},"",' + "&".join(controle_parts) + ")",
        )

def add_ketting_slijtage_conditional_formatting(ws, max_rows=MAX_ROWS):
    ws.conditional_formatting._cf_rules.clear()

    gray_fill = PatternFill(
        fill_type="solid",
        start_color="FFD9D9D9",
        end_color="FFD9D9D9",
    )

    # datum alleen gebruiken bij moment_type = Datum
    ws.conditional_formatting.add(
        f"E2:E{max_rows}",
        FormulaRule(
            formula=['OR($D2="",$D2<>"Datum")'],
            fill=gray_fill,
        ),
    )

    # rit alleen gebruiken bij moment_type = Voor rit of Na rit
    ws.conditional_formatting.add(
        f"F2:F{max_rows}",
        FormulaRule(
            formula=['AND($D2<>"Voor rit",$D2<>"Na rit")'],
            fill=gray_fill,
        ),
    )

    # kmstand alleen gebruiken bij moment_type = Km-stand
    ws.conditional_formatting.add(
        f"G2:G{max_rows}",
        FormulaRule(
            formula=['OR($D2="",$D2<>"Km-stand")'],
            fill=gray_fill,
        ),
    )

    # berekende velden altijd grijs
    ws.conditional_formatting.add(
        f"H2:J{max_rows}",
        FormulaRule(
            formula=["TRUE"],
            fill=gray_fill,
        ),
    )

def apply_excel_features():
    wb = load_workbook(MAINTENANCE_XLSX)

    create_lists_sheet(wb)
    add_workbook_named_ranges(wb)
    refresh_valid_values_sheet(wb)

    for sheet_name in SHEETS:
        ws = wb[sheet_name]
        clear_data_validations(ws)
        style_header(ws)
        fit_columns_to_headers(ws)

    print("[STAP] Bikes opmaken...")
    ws = wb["bikes"]

    for col in [
        "volledige_naam",
        "id",
        "roepnaam",
        "schakel_type",
        "rem_type",
        "componenten_groep",
        "actief",
    ]:
        set_text_format(ws, col)

    set_number_format(ws, "aantal_kransjes")

    add_dropdown(ws, "schakel_type", "=schakel_type_values")
    add_dropdown(ws, "aantal_kransjes", "=speed_count_values")
    add_dropdown(ws, "rem_type", "=rem_type_values")
    add_dropdown(ws, "componenten_groep", "=componenten_groep_values")
    add_dropdown(ws, "actief", "=boolean_values")

    add_bike_formulas(ws)
    style_id_column(ws, "id")

    bike_ids_added = fill_missing_ids(
        ws=ws,
        id_column_name="id",
        prefix="FI",
        input_columns=[
            "volledige_naam",
            "roepnaam",
            "schakel_type",
            "aantal_kransjes",
            "rem_type",
            "componenten_groep",
            "actief",
            "notities",
        ],
    )

    print("[STAP] Components opmaken...")
    ws = wb["components"]

    for col in [
        "fiets",
        "soort_onderdeel",
        "onderdeel_reeks",
        "naam",
        "id",
        "status",
        "merk",
        "model",
        "cassette_range",
    ]:
        set_text_format(ws, col)

    for col in [
        "aantal_versnellingen",
        "kettingnummer",
        "aantal_schakels",
        "aantal_tanden",
    ]:
        set_number_format(ws, col)

    add_dropdown(ws, "fiets", "=fiets_lijst")
    add_dropdown(ws, "soort_onderdeel", "=soort_onderdeel_values")
    add_dropdown(
        ws,
        "onderdeel_reeks",
        '=IF($B2="",empty_reeks,INDIRECT(SUBSTITUTE(LOWER($B2)," ","_")&"_reeks"))',
    )
    add_dropdown(ws, "status", "=component_status_values")
    add_dropdown(ws, "merk", "=component_brand_values")
    add_dropdown(ws, "aantal_versnellingen", "=speed_count_values")
    add_dropdown(ws, "cassette_range", "=cassette_range_values")
    add_dropdown(ws, "kettingnummer", "=kettingnummer_values")
    add_dropdown(ws, "aantal_schakels", "=aantal_schakels_values")
    add_dropdown(ws, "aantal_tanden", "=aantal_tanden_values")

    add_component_formulas(ws)
    add_component_conditional_formatting(ws)
    style_id_column(ws, "id")

    component_ids_added = fill_missing_ids(
        ws=ws,
        id_column_name="id",
        prefix="ON",
        input_columns=[
            "fiets",
            "soort_onderdeel",
            "onderdeel_reeks",
            "status",
            "model",
            "cassette_range",
            "kettingnummer",
            "aantal_schakels",
            "aantal_tanden",
            "specificatie",
            "notities",
        ],
    )

    print("[STAP] Keuzelijsten maken...")
    add_choice_sheet_formulas(wb)

    print("[STAP] Onderhoud_logboek opmaken...")
    ws = wb["onderhoud_logboek"]

    for col in [
        "actie_id",
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "rit",
        "berekende_rit",
        "notities",
    ]:
        set_text_format(ws, col)

    set_date_format(ws, "datum")
    set_date_format(ws, "berekende_datum")
    set_number_format(ws, "kmstand")
    set_number_format(ws, "berekende_kmstand")

    add_dropdown(ws, "actie", "=onderhoud_actie_values")
    add_dropdown(ws, "fiets", "=fiets_lijst")
    add_dropdown(ws, "onderdeel", "=onderdeel_lijst")
    add_dropdown(ws, "moment_type", "=onderhoud_moment_type_values")
    add_dropdown(ws, "rit", "=rit_lijst")

    add_onderhoud_logboek_formulas(ws)
    add_onderhoud_logboek_conditional_formatting(ws)
    style_id_column(ws, "actie_id")

    onderhoud_ids_added = fill_missing_ids(
        ws=ws,
        id_column_name="actie_id",
        prefix="OH",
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

    print("[STAP] Ketting_slijtage_metingen opmaken...")
    ws = wb["ketting_slijtage_metingen"]

    for col in [
        "meting_id",
        "fiets",
        "ketting",
        "moment_type",
        "rit",
        "berekende_rit",
        "meetmethode",
        "notities",
    ]:
        set_text_format(ws, col)

    set_date_format(ws, "datum")
    set_date_format(ws, "berekende_datum")
    set_number_format(ws, "kmstand")
    set_number_format(ws, "berekende_kmstand")

    add_dropdown(ws, "fiets", "=fiets_lijst")
    add_dropdown(ws, "ketting", "=onderdeel_lijst")
    add_dropdown(ws, "moment_type", "=onderhoud_moment_type_values")
    add_dropdown(ws, "rit", "=rit_lijst")
    add_dropdown(ws, "slijtage_percentage", "=ketting_slijtage_percentage_values")
    add_dropdown(ws, "meetmethode", "=ketting_slijtage_meetmethode_values")

    style_id_column(ws, "meting_id")

    add_ketting_slijtage_formulas(ws)
    add_ketting_slijtage_conditional_formatting(ws)

    ketting_slijtage_ids_added = fill_missing_ids(
        ws=ws,
        id_column_name="meting_id",
        prefix="KS",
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

    ws = wb["fiets_rit_toewijzing"]
    add_dropdown(ws, "fiets", "=fiets_lijst")

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass

    wb.save(MAINTENANCE_XLSX)

    print("Excel-features toegevoegd.")
    print(f"Nieuwe fiets-IDs toegevoegd: {bike_ids_added}")
    print(f"Nieuwe onderdeel-IDs toegevoegd: {component_ids_added}")
    print(f"Nieuwe onderhoud-IDs toegevoegd: {onderhoud_ids_added}")
    print(f"Nieuwe ketting_slijtage_metingen-IDs toegevoegd: {ketting_slijtage_ids_added}")

def create_empty_workbook():
    MAINTENANCE_XLSX.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(MAINTENANCE_XLSX, engine="openpyxl") as writer:
        for sheet_name, columns in SHEETS.items():
            if sheet_name == "valid_values":
                df = pd.DataFrame(VALID_VALUES)
                df = df[columns]
            else:
                df = pd.DataFrame(columns=columns)

            df.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Aangemaakt: {MAINTENANCE_XLSX}")

def add_missing_sheets_to_existing_workbook():
    if not MAINTENANCE_XLSX.exists():
        return

    wb = load_workbook(MAINTENANCE_XLSX)

    try:
        added_sheets = []

        for sheet_name, expected_headers in SHEETS.items():
            if sheet_name in wb.sheetnames:
                continue

            ws = wb.create_sheet(sheet_name)

            for col_idx, header in enumerate(expected_headers, start=1):
                ws.cell(row=1, column=col_idx).value = header

            added_sheets.append(sheet_name)

        if added_sheets:
            wb.save(MAINTENANCE_XLSX)
            print(
                "[STRUCTUUR] Ontbrekende tabbladen aangemaakt: "
                + ", ".join(added_sheets)
            )

    finally:
        wb.close()

def workbook_has_expected_structure():
    if not MAINTENANCE_XLSX.exists():
        return False

    wb = load_workbook(MAINTENANCE_XLSX, read_only=True)

    try:
        for sheet_name, expected_headers in SHEETS.items():
            if sheet_name not in wb.sheetnames:
                print(f"[STRUCTUUR] Tabblad ontbreekt: {sheet_name}")
                return False

            ws = wb[sheet_name]
            actual_headers = [
                ws.cell(row=1, column=col_idx).value
                for col_idx in range(1, len(expected_headers) + 1)
            ]

            if actual_headers != expected_headers:
                print(f"[STRUCTUUR] Headers kloppen niet voor tabblad: {sheet_name}")
                print(f"Verwacht: {expected_headers}")
                print(f"Gevonden: {actual_headers}")
                return False
    finally:
        wb.close()

    return True


def main():
    if not MAINTENANCE_XLSX.exists():
        create_empty_workbook()
    else:
        add_missing_sheets_to_existing_workbook()

        if not workbook_has_expected_structure():
            raise RuntimeError(
                f"Het bestaande testbestand heeft nog een afwijkende structuur: {MAINTENANCE_XLSX}\n"
                "Een bestaand tabblad heeft andere kolommen dan verwacht. "
                "Controleer de melding hierboven."
            )

        print(
            f"Bestand bestaat al, wordt bijgewerkt zonder te overschrijven: "
            f"{MAINTENANCE_XLSX}"
        )

    apply_excel_features()

    print("Onderhoudsbestand v3-test is klaar.")


if __name__ == "__main__":
    main()