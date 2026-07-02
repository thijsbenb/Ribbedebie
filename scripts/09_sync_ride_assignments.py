from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


PROJECT_DIR = Path(r"C:\Users\thijs\garmin-project")

DASHBOARD_DATA_XLSX = PROJECT_DIR / "data" / "output" / "dashboard_data.xlsx"
MAINTENANCE_XLSX = PROJECT_DIR / "data" / "input" / "maintenance_v3_test.xlsx"

SHEET_NAME = "fiets_rit_toewijzing"
RIT_CHOICES_SHEET = "rit_keuzes"

RIT_CHOICES_HEADERS = [
    "rit_keuze",
    "file_name",
]
EXPECTED_HEADERS = [
    "file_name",
    "start_time",
    "garmin_title",
    "distance_km",
    "sport",
    "sub_sport",
    "fiets",
    "controle",
    "notities",
]

def find_header_column(ws, header_name):
    for cell in ws[1]:
        if cell.value == header_name:
            return cell.column

    return None


def style_header(ws):
    header_font = Font(color="000000", bold=True)
    header_alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=False,
    )

    for cell in ws[1]:
        cell.font = header_font
        cell.alignment = header_alignment

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def fit_columns_to_headers(ws, min_width=10, max_width=36):
    for cell in ws[1]:
        if cell.value is None:
            continue

        col_letter = get_column_letter(cell.column)
        header_text = str(cell.value)
        width = min(max(len(header_text) + 4, min_width), max_width)
        ws.column_dimensions[col_letter].width = width


def clear_data_validations(ws):
    try:
        ws.data_validations.dataValidation = []
    except Exception:
        pass


def add_dropdown(ws, column_name, formula1, max_rows):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        print(f"[WARN] Kolom niet gevonden: {SHEET_NAME}.{column_name}")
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
    validation.error = "Kies een fiets uit de dropdown of laat de cel leeg."

    ws.add_data_validation(validation)
    validation.add(f"{target_col}2:{target_col}{max_rows}")

def set_column_format(ws, column_name, number_format, max_rows):
    col_idx = find_header_column(ws, column_name)

    if col_idx is None:
        return

    col_letter = get_column_letter(col_idx)

    for row in range(2, max_rows + 1):
        ws[f"{col_letter}{row}"].number_format = number_format


def style_auto_columns(ws, max_rows):
    gray_fill = PatternFill(
        fill_type="solid",
        start_color="FFD9D9D9",
        end_color="FFD9D9D9",
    )

    auto_columns = [
        "file_name",
        "start_time",
        "garmin_title",
        "distance_km",
        "sport",
        "sub_sport",
        "controle",
    ]

    for column_name in auto_columns:
        col_idx = find_header_column(ws, column_name)

        if col_idx is None:
            continue

        col_letter = get_column_letter(col_idx)

        for row in range(1, max_rows + 1):
            ws[f"{col_letter}{row}"].fill = gray_fill

def validate_or_create_sheet(wb):
    if SHEET_NAME not in wb.sheetnames:
        ws = wb.create_sheet(SHEET_NAME)

        for col_idx, header in enumerate(EXPECTED_HEADERS, start=1):
            ws.cell(row=1, column=col_idx).value = header

        return ws

    ws = wb[SHEET_NAME]

    actual_headers = [
        ws.cell(row=1, column=col_idx).value
        for col_idx in range(1, len(EXPECTED_HEADERS) + 1)
    ]

    if actual_headers == EXPECTED_HEADERS:
        return ws

    old_headers = [
        ws.cell(row=1, column=1).value,
        ws.cell(row=1, column=2).value,
        ws.cell(row=1, column=3).value,
    ]

    if old_headers == ["file_name", "fiets", "notities"]:
        print("[MIGRATIE] Oude fiets_rit_toewijzing structuur gevonden.")
        print("[MIGRATIE] Wordt omgezet naar nieuwe structuur.")

        old_rows = []

        for row in range(2, ws.max_row + 1):
            file_name = ws.cell(row=row, column=1).value
            fiets = ws.cell(row=row, column=2).value
            notities = ws.cell(row=row, column=3).value

            if file_name is None or str(file_name).strip() == "":
                continue

            old_rows.append(
                {
                    "file_name": str(file_name).strip(),
                    "fiets": fiets if fiets is not None else "",
                    "notities": notities if notities is not None else "",
                }
            )

        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row)

        for col_idx, header in enumerate(EXPECTED_HEADERS, start=1):
            ws.cell(row=1, column=col_idx).value = header

        for row_idx, old_row in enumerate(old_rows, start=2):
            ws.cell(row=row_idx, column=1).value = old_row["file_name"]
            ws.cell(row=row_idx, column=7).value = old_row["fiets"]
            ws.cell(row=row_idx, column=9).value = old_row["notities"]

        print(f"[MIGRATIE] Bestaande toewijzingen behouden: {len(old_rows)}")

        return ws

    raise RuntimeError(
        f"Tabblad '{SHEET_NAME}' heeft niet de verwachte kolommen.\n"
        f"Verwacht: {EXPECTED_HEADERS}\n"
        f"Gevonden: {actual_headers}\n"
        "De structuur wijkt af van zowel de oude als de nieuwe versie."
    )
  
def validate_or_create_rit_choices_sheet(wb):
    if RIT_CHOICES_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(RIT_CHOICES_SHEET)

        for col_idx, header in enumerate(RIT_CHOICES_HEADERS, start=1):
            ws.cell(row=1, column=col_idx).value = header

        return ws

    ws = wb[RIT_CHOICES_SHEET]

    actual_headers = [
        ws.cell(row=1, column=col_idx).value
        for col_idx in range(1, len(RIT_CHOICES_HEADERS) + 1)
    ]

    if actual_headers != RIT_CHOICES_HEADERS:
        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row)

        for col_idx, header in enumerate(RIT_CHOICES_HEADERS, start=1):
            ws.cell(row=1, column=col_idx).value = header

    return ws

def write_rit_choices(ws, rides):
    # fast_preparsed_ride_values_v1_fix1
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for row_idx, ride in enumerate(rides.to_dict("records"), start=2):
        ws.cell(row=row_idx, column=1).value = str(
            ride.get("_rit_keuze", "") or ""
        ).strip()

        ws.cell(row=row_idx, column=2).value = str(
            ride.get("file_name", "") or ""
        ).strip()



def load_existing_manual_values(ws):
    existing = {}

    file_name_col = find_header_column(ws, "file_name")
    fiets_col = find_header_column(ws, "fiets")
    notities_col = find_header_column(ws, "notities")

    if file_name_col is None:
        return existing

    for row in range(2, ws.max_row + 1):
        file_name = ws.cell(row=row, column=file_name_col).value

        if file_name is None or str(file_name).strip() == "":
            continue

        file_name = str(file_name).strip()

        existing[file_name] = {
            "fiets": ws.cell(row=row, column=fiets_col).value if fiets_col else "",
            "notities": ws.cell(row=row, column=notities_col).value if notities_col else "",
        }

    return existing


def load_rides():
    # fast_preparsed_ride_values_v1
    if not DASHBOARD_DATA_XLSX.exists():
        raise FileNotFoundError(
            f"dashboard_data.xlsx niet gevonden: {DASHBOARD_DATA_XLSX}"
        )

    rides = pd.read_excel(
        DASHBOARD_DATA_XLSX,
        sheet_name="rides",
        engine="openpyxl",
    )

    required_cols = [
        "file_name",
        "start_time",
        "garmin_title",
        "distance_km",
        "sport",
        "sub_sport",
    ]

    for col in required_cols:
        if col not in rides.columns:
            rides[col] = ""

    rides = rides[required_cols].copy()

    rides["file_name"] = (
        rides["file_name"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    rides = rides[rides["file_name"].ne("")].copy()

    rides["_start_time_dt"] = pd.to_datetime(
        rides["start_time"],
        errors="coerce",
        format="mixed",
    )

    rides["_distance_value"] = pd.to_numeric(
        rides["distance_km"],
        errors="coerce",
    )

    rides["_garmin_title_text"] = (
        rides["garmin_title"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    rides.loc[
        rides["_garmin_title_text"].str.lower().isin(["nan", "none"]),
        "_garmin_title_text",
    ] = ""

    rides["sport"] = rides["sport"].fillna("").astype(str).str.strip()
    rides["sub_sport"] = rides["sub_sport"].fillna("").astype(str).str.strip()

    rides = rides.sort_values(
        ["_start_time_dt", "file_name"],
        ascending=[False, True],
    ).copy()

    rides = rides.drop_duplicates(
        subset=["file_name"],
        keep="first",
    ).copy()

    def format_rit_keuze(row):
        start_time = row.get("_start_time_dt")
        distance_value = row.get("_distance_value")
        garmin_title = str(row.get("_garmin_title_text", "") or "").strip()
        file_name = str(row.get("file_name", "") or "").strip()

        title_parts = []

        if pd.notna(start_time):
            title_parts.append(start_time.strftime("%Y-%m-%d"))
            title_parts.append(start_time.strftime("%H:%M"))

        if pd.notna(distance_value):
            title_parts.append(f"{float(distance_value):.1f} km")

        if garmin_title:
            title_parts.append(garmin_title)

        title_parts.append(file_name)

        return " | ".join(title_parts)

    rides["_rit_keuze"] = rides.apply(format_rit_keuze, axis=1)

    return rides



def clear_assignment_rows(ws):
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)


def write_assignments(ws, rides, existing_manual_values):
    # fast_preparsed_ride_values_v1
    clear_assignment_rows(ws)

    for row_idx, ride in enumerate(rides.to_dict("records"), start=2):
        file_name = str(ride.get("file_name", "") or "").strip()
        manual = existing_manual_values.get(file_name, {})

        start_time_value = ride.get("_start_time_dt")

        if pd.notna(start_time_value):
            start_time_value = start_time_value.to_pydatetime()
        else:
            start_time_value = None

        distance_value = ride.get("_distance_value")

        if pd.notna(distance_value):
            distance_value = float(distance_value)
        else:
            distance_value = None

        ws.cell(row=row_idx, column=1).value = file_name
        ws.cell(row=row_idx, column=2).value = start_time_value
        ws.cell(row=row_idx, column=3).value = ride.get("_garmin_title_text", "")
        ws.cell(row=row_idx, column=4).value = distance_value
        ws.cell(row=row_idx, column=5).value = ride.get("sport", "")
        ws.cell(row=row_idx, column=6).value = ride.get("sub_sport", "")
        ws.cell(row=row_idx, column=7).value = manual.get("fiets", "")

        ws.cell(row=row_idx, column=8).value = (
            f'=IF($A{row_idx}="","",'
            f'IF($G{row_idx}="","fiets ontbreekt; ",'
            f'IF(COUNTIF(fiets_lijst,$G{row_idx})=0,'
            f'"fiets niet gevonden in fiets_keuzes; ","")))'
        )

        ws.cell(row=row_idx, column=9).value = manual.get("notities", "")



def main():
    if not MAINTENANCE_XLSX.exists():
        raise FileNotFoundError(
            f"maintenance workbook niet gevonden: {MAINTENANCE_XLSX}"
        )

    rides = load_rides()

    wb = load_workbook(MAINTENANCE_XLSX)
    ws = validate_or_create_sheet(wb)
    ws_rit = validate_or_create_rit_choices_sheet(wb)

    existing_manual_values = load_existing_manual_values(ws)

    write_assignments(ws, rides, existing_manual_values)
    write_rit_choices(ws_rit, rides)

    max_rows = max(len(rides) + 20, 100)

    clear_data_validations(ws)
    add_dropdown(ws, "fiets", "=fiets_lijst", max_rows=max_rows)

    set_column_format(ws, "file_name", "@", max_rows)
    set_column_format(ws, "start_time", "yyyy-mm-dd hh:mm:ss", max_rows)
    set_column_format(ws, "garmin_title", "@", max_rows)
    set_column_format(ws, "distance_km", "0.0", max_rows)
    set_column_format(ws, "sport", "@", max_rows)
    set_column_format(ws, "sub_sport", "@", max_rows)
    set_column_format(ws, "fiets", "@", max_rows)
    set_column_format(ws, "controle", "@", max_rows)
    set_column_format(ws, "notities", "@", max_rows)

    style_header(ws)
    fit_columns_to_headers(ws)
    style_auto_columns(ws, max_rows)
    style_header(ws_rit)
    fit_columns_to_headers(ws_rit)

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass

    wb.save(MAINTENANCE_XLSX)

    assigned_count = sum(
        1
        for value in existing_manual_values.values()
        if value.get("fiets") not in [None, ""]
    )

    print("Klaar.")
    print(f"Ritten gevonden in dashboard_data.xlsx: {len(rides)}")
    print(f"Bestaande fiets-toewijzingen behouden: {assigned_count}")
    print(f"Bijgewerkt tabblad: {SHEET_NAME}")
    print(f"Bestand: {MAINTENANCE_XLSX}")


if __name__ == "__main__":
    main()