from pathlib import Path
import re
import pandas as pd

PROJECT_DIR = Path(r"C:\Users\thijs\garmin-project")
MAINTENANCE_FILE = PROJECT_DIR / "data" / "input" / "maintenance_v3_test.xlsx"
OUTPUT_FILE = PROJECT_DIR / "data" / "output" / "audit_acties_per_onderdeel.xlsx"

def clean(value):
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    text = str(value).strip()

    if text.lower() in {"", "nan", "none", "nat", "-"}:
        return ""

    return text

def extract_component_id(value):
    text = clean(value)

    if not text:
        return ""

    matches = re.findall(r"\(([^()]+)\)", text)

    if not matches:
        return ""

    return matches[-1].strip()

def date_value(row):
    for col in ["datum", "berekende_datum", "effectieve_datum", "datum_berekend"]:
        if col not in row.index:
            continue

        value = row.get(col)

        if clean(value):
            parsed = pd.to_datetime(value, errors="coerce")

            if pd.notna(parsed):
                return parsed

    return pd.NaT

def display_date(value):
    parsed = pd.to_datetime(value, errors="coerce")

    if pd.isna(parsed):
        return ""

    return parsed.strftime("%d-%m-%Y")

def display_km(value):
    parsed = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]

    if pd.isna(parsed):
        return ""

    return f"{float(parsed):,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")

def main():
    if not MAINTENANCE_FILE.exists():
        raise FileNotFoundError(MAINTENANCE_FILE)

    print(f"Lees: {MAINTENANCE_FILE}")

    components = pd.read_excel(MAINTENANCE_FILE, sheet_name="components")
    usage = pd.read_excel(MAINTENANCE_FILE, sheet_name="component_usage")
    log = pd.read_excel(MAINTENANCE_FILE, sheet_name="onderhoud_logboek")

    for df in [components, usage, log]:
        for col in df.columns:
            df[col] = df[col].where(df[col].notna(), "")

    # Componentbasis uit component_usage, met fallback op components.
    for col in [
        "component_id",
        "weergavenaam",
        "onderdeel",
        "soort_onderdeel",
        "fiets_component",
        "status_berekend",
        "huidige_fiets",
    ]:
        if col not in usage.columns:
            usage[col] = ""

    usage["component_id"] = usage["component_id"].apply(clean)

    component_rows = []

    for _, row in usage.iterrows():
        component_id = clean(row.get("component_id"))

        if not component_id:
            continue

        component_rows.append(
            {
                "component_id": component_id,
                "onderdeel": clean(row.get("weergavenaam")) or clean(row.get("onderdeel")) or component_id,
                "soort_onderdeel": clean(row.get("soort_onderdeel")),
                "fiets": clean(row.get("fiets_component")) or clean(row.get("huidige_fiets")),
                "status_berekend": clean(row.get("status_berekend")),
            }
        )

    component_df = pd.DataFrame(component_rows).drop_duplicates("component_id")

    # Logboek normaliseren.
    for col in [
        "actie_id",
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "berekende_datum",
        "berekende_kmstand",
        "notities",
    ]:
        if col not in log.columns:
            log[col] = ""

    log = log.copy()
    log["_rij"] = log.index + 2
    log["component_id"] = log["onderdeel"].apply(extract_component_id)
    log["_datum_sort"] = log.apply(date_value, axis=1)

    action_rows = []

    for _, row in log.iterrows():
        component_id = clean(row.get("component_id"))

        if not component_id:
            continue

        action_rows.append(
            {
                "component_id": component_id,
                "rij": int(row.get("_rij")),
                "actie_id": clean(row.get("actie_id")),
                "actie": clean(row.get("actie")),
                "fiets_logboek": clean(row.get("fiets")),
                "onderdeel_logboek": clean(row.get("onderdeel")),
                "moment_type": clean(row.get("moment_type")),
                "datum": display_date(row.get("_datum_sort")),
                "rit": clean(row.get("rit")),
                "kmstand": display_km(row.get("kmstand")) or display_km(row.get("berekende_kmstand")),
                "notities": clean(row.get("notities")),
            }
        )

    actions_df = pd.DataFrame(action_rows)

    if actions_df.empty:
        print("Geen onderhoudsacties met component_id gevonden.")
        return

    # Timeline per onderdeel.
    timeline = actions_df.merge(
        component_df,
        on="component_id",
        how="left",
    )

    timeline = timeline.sort_values(
        ["fiets", "soort_onderdeel", "onderdeel", "rij"],
        kind="stable",
    )

    # Samenvatting per onderdeel.
    summary_rows = []

    for component_id, group in timeline.groupby("component_id", sort=False):
        group = group.sort_values("rij", kind="stable")

        component_info = group.iloc[0]

        acties = group["actie"].fillna("").astype(str).str.strip()

        counts = acties.value_counts().to_dict()

        ordered_actions = []

        for _, action in group.iterrows():
            action_text = clean(action.get("actie"))
            date_text = clean(action.get("datum"))
            row_text = action.get("rij")

            label = f"rij {row_text}: {action_text}"

            if date_text:
                label += f" ({date_text})"

            ordered_actions.append(label)

        has_bestellen = int(counts.get("Bestellen", 0))
        has_aanschaffen = int(counts.get("Aanschaffen", 0))
        has_op_voorraad = int(counts.get("Op voorraad", 0))
        has_installeren = int(counts.get("Installeren", 0))
        has_demonteren = int(counts.get("Demonteren", 0))

        status = clean(component_info.get("status_berekend"))

        advies = ""

        if has_aanschaffen:
            advies = "Legacy: Aanschaffen kan waarschijnlijk Op voorraad worden"
        elif has_bestellen and not has_op_voorraad and not has_installeren:
            advies = "Nog Besteld; alleen aanpassen naar Op voorraad als dit onderdeel binnen is"
        elif has_bestellen and has_installeren and not has_op_voorraad:
            advies = "Besteld en later geïnstalleerd; ontvangstactie ontbreekt mogelijk, maar huidige status kan al logisch zijn"
        elif has_bestellen and has_op_voorraad:
            advies = "Bestelling heeft expliciete Op voorraad-actie"
        else:
            advies = "Geen bestel/voorraad-actie nodig zichtbaar"

        summary_rows.append(
            {
                "component_id": component_id,
                "onderdeel": clean(component_info.get("onderdeel")),
                "soort_onderdeel": clean(component_info.get("soort_onderdeel")),
                "fiets": clean(component_info.get("fiets")),
                "status_berekend": status,
                "aantal_acties": len(group),
                "Bestellen": has_bestellen,
                "Aanschaffen": has_aanschaffen,
                "Op voorraad": has_op_voorraad,
                "Installeren": has_installeren,
                "Demonteren": has_demonteren,
                "advies": advies,
                "actie_tijdlijn": " | ".join(ordered_actions),
            }
        )

    summary = pd.DataFrame(summary_rows)

    # Kandidaten apart.
    candidates = summary[
        (summary["Bestellen"] > 0)
        | (summary["Aanschaffen"] > 0)
        | (summary["Op voorraad"] > 0)
    ].copy()

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="per_onderdeel_samenvatting", index=False)
        timeline.to_excel(writer, sheet_name="alle_acties_tijdlijn", index=False)
        candidates.to_excel(writer, sheet_name="bestel_voorraad_kandidaten", index=False)

    print()
    print("Audit gemaakt:")
    print(OUTPUT_FILE)
    print()
    print("Kandidaten met Bestellen / Aanschaffen / Op voorraad:")
    print()

    display_cols = [
        "onderdeel",
        "soort_onderdeel",
        "fiets",
        "status_berekend",
        "Bestellen",
        "Aanschaffen",
        "Op voorraad",
        "Installeren",
        "Demonteren",
        "advies",
    ]

    if candidates.empty:
        print("Geen kandidaten gevonden.")
    else:
        print(candidates[display_cols].to_string(index=False))

    print()
    print("Open vooral sheet: bestel_voorraad_kandidaten")
    print("Daar zie je per onderdeel welke acties al gedaan zijn.")

if __name__ == "__main__":
    main()
