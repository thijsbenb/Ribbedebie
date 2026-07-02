from pathlib import Path
import pandas as pd

SOURCE_XLSX = Path(
    r"C:\Users\thijs\garmin-project\data\output\rides_combined.xlsx"
)
OUTPUT_XLSX = Path(
    r"C:\Users\thijs\garmin-project\data\output\dashboard_data.xlsx"
)

MAINTENANCE_XLSX = Path(
    r"C:\Users\thijs\garmin-project\data\input\maintenance_v3_test.xlsx"
)

GARMIN_ACTIVITIES_XLSX = Path(
    r"C:\Users\thijs\garmin-project\data\input\Garmin_activities.xlsx"
)


def parse_datetime_mixed(values):
    """
    Parse datums veilig voor gemengde input:
    - ISO / dashboard: 2026-04-29T09:24:34 of 2026-04-29 09:24:34
    - NL / Garmin export: 17-4-2026 09:25:52
    - echte Excel datetime-cellen
    """
    if isinstance(values, pd.Series):
        s = values.copy()
    else:
        s = pd.Series(values)

    parsed = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    text = s.astype("string").str.strip()

    iso_mask = text.str.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}", na=False)
    dmy_mask = text.str.match(r"^\d{1,2}[-/]\d{1,2}[-/]\d{4}", na=False)
    other_mask = ~(iso_mask | dmy_mask)

    def parse_part(mask, dayfirst):
        if not mask.any():
            return

        try:
            result = pd.to_datetime(
                s.loc[mask],
                errors="coerce",
                format="mixed",
                dayfirst=dayfirst,
            )
        except TypeError:
            result = pd.to_datetime(
                s.loc[mask],
                errors="coerce",
                dayfirst=dayfirst,
            )

        parsed.loc[mask] = result

    parse_part(iso_mask, dayfirst=False)
    parse_part(dmy_mask, dayfirst=True)
    parse_part(other_mask, dayfirst=False)

    missing = parsed.isna() & s.notna()

    if missing.any():
        try:
            fallback = pd.to_datetime(
                s.loc[missing],
                errors="coerce",
                format="mixed",
                dayfirst=True,
            )
        except TypeError:
            fallback = pd.to_datetime(
                s.loc[missing],
                errors="coerce",
                dayfirst=True,
            )

        parsed.loc[missing] = fallback

    return parsed


def weighted_mean(series, weights):
    valid = series.notna() & weights.notna() & (weights > 0)
    if not valid.any():
        return float("nan")
    return (series[valid] * weights[valid]).sum() / weights[valid].sum()


def add_garmin_activity_titles(rides):
    rides = rides.copy()

    rides["garmin_title"] = ""
    rides["garmin_match_offset"] = ""

    if not GARMIN_ACTIVITIES_XLSX.exists():
        print(f"Garmin activities bestand niet gevonden: {GARMIN_ACTIVITIES_XLSX}")
        return rides

    garmin = pd.read_excel(GARMIN_ACTIVITIES_XLSX)

    required_cols = ["Datum", "Titel"]

    for col in required_cols:
        if col not in garmin.columns:
            raise RuntimeError(
                f"Kolom '{col}' ontbreekt in {GARMIN_ACTIVITIES_XLSX.name}"
            )

    garmin = garmin.copy()

    garmin["garmin_datetime"] = parse_datetime_mixed(
        garmin["Datum"]
    ).dt.floor("s")

    garmin["garmin_title"] = garmin["Titel"].fillna("").astype(str).str.strip()

    garmin = garmin[
        garmin["garmin_datetime"].notna()
        & garmin["garmin_title"].ne("")
    ].copy()

    garmin["_garmin_order"] = range(len(garmin))

    garmin_lookup = garmin[
        ["garmin_datetime", "garmin_title", "_garmin_order"]
    ].copy()

    garmin_lookup = garmin_lookup.sort_values("_garmin_order")

    # Dubbele regels in Garmin Connect export mogen bestaan.
    # Voor dezelfde datum/tijd nemen we de eerste titel.
    garmin_lookup = garmin_lookup.drop_duplicates(
        subset=["garmin_datetime"],
        keep="first",
    )

    rides["_row_id"] = rides.index

    rides["start_time_match"] = parse_datetime_mixed(
        rides["start_time"]
    ).dt.floor("s")

    # Offset betekent:
    # +2h = Garmin Connect tijd is 2 uur later dan de FIT/dashboard tijd.
    # Bijvoorbeeld FIT 09:24:34 matcht Garmin 11:24:34.
    offsets_to_try = [0, 1, 2, -1, -2]
    match_counts = {}

    for offset_hours in offsets_to_try:
        shifted_lookup = garmin_lookup.copy()

        shifted_lookup["match_time"] = (
            shifted_lookup["garmin_datetime"] - pd.Timedelta(hours=offset_hours)
        )

        shifted_lookup = shifted_lookup.drop_duplicates(
            subset=["match_time"],
            keep="first",
        )

        missing_mask = (
            rides["garmin_title"].eq("")
            & rides["start_time_match"].notna()
        )

        if not missing_mask.any():
            match_counts[offset_hours] = 0
            continue

        candidates = rides.loc[
            missing_mask,
            ["_row_id", "start_time_match"],
        ].merge(
            shifted_lookup[["match_time", "garmin_title"]],
            left_on="start_time_match",
            right_on="match_time",
            how="left",
        )

        matches = candidates.dropna(subset=["garmin_title"]).copy()
        matches = matches[
            matches["garmin_title"].astype(str).str.strip().ne("")
        ].copy()

        matches = matches.drop_duplicates(
            subset=["_row_id"],
            keep="first",
        )

        label = "0h" if offset_hours == 0 else f"{offset_hours:+d}h"

        if not matches.empty:
            row_ids = matches["_row_id"].to_numpy()

            rides.loc[row_ids, "garmin_title"] = matches[
                "garmin_title"
            ].to_numpy()

            rides.loc[row_ids, "garmin_match_offset"] = label

        match_counts[offset_hours] = len(matches)

    rides = rides.drop(
        columns=[
            "_row_id",
            "start_time_match",
        ],
        errors="ignore",
    )

    matched_count = int((rides["garmin_title"] != "").sum())

    print(f"Garmin titels gekoppeld: {matched_count}/{len(rides)}")
    print("Matches per offset:")

    for offset_hours in offsets_to_try:
        label = "0h" if offset_hours == 0 else f"{offset_hours:+d}h"
        print(f"  {label}: {match_counts.get(offset_hours, 0)}")

    return rides

def add_bike_assignments(rides):
    rides = rides.copy()

    if "fiets" in rides.columns:
        rides = rides.drop(columns=["fiets"])

    if not MAINTENANCE_XLSX.exists():
        print(f"Maintenance bestand niet gevonden: {MAINTENANCE_XLSX}")
        rides["fiets"] = ""
        return rides

    try:
        assignments = pd.read_excel(
            MAINTENANCE_XLSX,
            sheet_name="fiets_rit_toewijzing",
        )
    except Exception as e:
        print(f"Fiets-rit-toewijzing kon niet worden gelezen: {e}")
        rides["fiets"] = ""
        return rides

    required_cols = ["file_name", "fiets"]

    for col in required_cols:
        if col not in assignments.columns:
            print(f"Kolom '{col}' ontbreekt in fiets_rit_toewijzing.")
            rides["fiets"] = ""
            return rides

    assignments = assignments[["file_name", "fiets"]].copy()

    assignments["file_name"] = (
        assignments["file_name"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    assignments["fiets"] = (
        assignments["fiets"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    assignments = assignments[
        assignments["file_name"].ne("")
    ].copy()

    assignments = assignments.drop_duplicates(
        subset=["file_name"],
        keep="last",
    )

    rides["file_name"] = (
        rides["file_name"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    rides = rides.merge(
        assignments,
        on="file_name",
        how="left",
    )

    rides["fiets"] = rides["fiets"].fillna("").astype(str).str.strip()

    assigned_count = int(rides["fiets"].ne("").sum())
    print(f"Fiets-toewijzingen gekoppeld: {assigned_count}/{len(rides)}")

    return rides

def prepare_rides(df):
    df = df.copy()

    df["start_time_dt"] = parse_datetime_mixed(df["start_time"])

    df["year"] = df["start_time_dt"].dt.year

    iso = df["start_time_dt"].dt.isocalendar()
    df["iso_year"] = iso.year
    df["iso_week"] = iso.week

    df["month"] = df["start_time_dt"].dt.month
    df["year_month"] = df["start_time_dt"].dt.strftime("%Y-%m")

    df["week_start"] = df["start_time_dt"].dt.to_period("W-MON").apply(
        lambda p: p.start_time if pd.notna(p) else pd.NaT
    )

    df["month_start"] = df["start_time_dt"].dt.to_period("M").dt.start_time

    numeric_cols = [
        "distance_km",
        "elapsed_time_min",
        "timer_time_min",
        "avg_speed_kmh",
        "max_speed_kmh",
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
        "moving_avg_speed_estimated_kmh",
        "moving_time_final_seconds",
        "has_power",
        "has_heart_rate",
        "has_cadence",
    ]

    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    df["elapsed_time_hours"] = (
        df["elapsed_time_min"] / 60
        if "elapsed_time_min" in df.columns
        else float("nan")
    )

    df["timer_time_hours"] = (
        df["timer_time_min"] / 60
        if "timer_time_min" in df.columns
        else float("nan")
    )

    if "moving_time_final_seconds" in df.columns:
        df["moving_time_final_seconds"] = pd.to_numeric(
            df["moving_time_final_seconds"],
            errors="coerce",
        )
        df["moving_time_hours"] = df["moving_time_final_seconds"] / 3600
    else:
        df["moving_time_hours"] = float("nan")

    df["weight_hours"] = df["moving_time_hours"]

    mask_missing_weight = df["weight_hours"].isna() | (df["weight_hours"] <= 0)
    df.loc[mask_missing_weight, "weight_hours"] = df.loc[
        mask_missing_weight,
        "timer_time_hours",
    ]

    mask_missing_weight = df["weight_hours"].isna() | (df["weight_hours"] <= 0)
    df.loc[mask_missing_weight, "weight_hours"] = df.loc[
        mask_missing_weight,
        "elapsed_time_hours",
    ]

    if "has_power" in df.columns:
        df["has_power"] = df["has_power"].fillna(0).astype(int)
    else:
        df["has_power"] = 0

    if "has_heart_rate" in df.columns:
        df["has_heart_rate"] = df["has_heart_rate"].fillna(0).astype(int)
    else:
        df["has_heart_rate"] = 0

    if "has_cadence" in df.columns:
        df["has_cadence"] = df["has_cadence"].fillna(0).astype(int)
    else:
        df["has_cadence"] = 0

    if "device_label" not in df.columns:
        df["device_label"] = ""

    return df


def build_summary(df, group_cols):
    group_cols = list(group_cols)

    sum_cols = {
        "distance_km": "distance_km_sum",
        "elapsed_time_hours": "elapsed_time_hours_sum",
        "timer_time_hours": "timer_time_hours_sum",
        "moving_time_hours": "moving_time_hours_sum",
        "training_stress_score": "tss_sum",
        "total_work_kj": "work_kj_sum",
        "total_ascent_m": "ascent_m_sum",
        "total_descent_m": "descent_m_sum",
    }

    mean_cols = {
        "normalized_power": "normalized_power_mean",
        "intensity_factor": "intensity_factor_mean",
        "max_heart_rate": "max_heart_rate_mean",
    }

    weighted_cols = {
        "avg_speed_kmh": "avg_speed_kmh_mean",
        "moving_avg_speed_estimated_kmh": "moving_avg_speed_estimated_kmh_mean",
        "avg_power": "avg_power_mean",
        "avg_heart_rate": "avg_heart_rate_mean",
        "avg_cadence": "avg_cadence_mean",
    }

    grouped = df.groupby(group_cols, dropna=False, sort=True)

    summary = grouped.size().reset_index(name="activities_count")

    available_sum_cols = [col for col in sum_cols if col in df.columns]

    if available_sum_cols:
        summed = (
            grouped[available_sum_cols]
            .sum(min_count=1)
            .rename(columns=sum_cols)
            .reset_index()
        )

        summary = summary.merge(
            summed,
            on=group_cols,
            how="left",
        )

    available_mean_cols = [col for col in mean_cols if col in df.columns]

    if available_mean_cols:
        means = (
            grouped[available_mean_cols]
            .mean()
            .rename(columns=mean_cols)
            .reset_index()
        )

        summary = summary.merge(
            means,
            on=group_cols,
            how="left",
        )

    if "distance_km" in df.columns:
        longest = (
            grouped["distance_km"]
            .max()
            .reset_index(name="longest_ride_km")
        )

        summary = summary.merge(
            longest,
            on=group_cols,
            how="left",
        )

    count_cols = {
        "has_power": "rides_with_power_count",
        "has_heart_rate": "rides_with_hr_count",
        "has_cadence": "rides_with_cadence_count",
    }

    available_count_cols = [col for col in count_cols if col in df.columns]

    if available_count_cols:
        counts = (
            grouped[available_count_cols]
            .sum(min_count=1)
            .rename(columns=count_cols)
            .reset_index()
        )

        summary = summary.merge(
            counts,
            on=group_cols,
            how="left",
        )

    if "moving_time_final_seconds" in df.columns:
        moving_time_counts = (
            df.assign(
                _rides_with_moving_time_count=(
                    df["moving_time_final_seconds"].notna().astype(int)
                )
            )
            .groupby(group_cols, dropna=False, sort=True)[
                "_rides_with_moving_time_count"
            ]
            .sum()
            .reset_index(name="rides_with_moving_time_count")
        )

        summary = summary.merge(
            moving_time_counts,
            on=group_cols,
            how="left",
        )

    available_weighted_cols = [
        col
        for col in weighted_cols
        if col in df.columns and "weight_hours" in df.columns
    ]

    if available_weighted_cols:
        work_cols = group_cols + ["weight_hours"] + available_weighted_cols
        work = df[work_cols].copy()

        valid_weight = work["weight_hours"].notna() & (work["weight_hours"] > 0)

        numerator_cols = []
        denominator_cols = []

        for value_col in available_weighted_cols:
            output_col = weighted_cols[value_col]
            numerator_col = f"__num_{output_col}"
            denominator_col = f"__den_{output_col}"

            valid = valid_weight & work[value_col].notna()

            work[numerator_col] = (
                work[value_col] * work["weight_hours"]
            ).where(valid)

            work[denominator_col] = work["weight_hours"].where(valid)

            numerator_cols.append(numerator_col)
            denominator_cols.append(denominator_col)

        weighted_sums = (
            work.groupby(group_cols, dropna=False, sort=True)[
                numerator_cols + denominator_cols
            ]
            .sum(min_count=1)
            .reset_index()
        )

        for value_col in available_weighted_cols:
            output_col = weighted_cols[value_col]
            numerator_col = f"__num_{output_col}"
            denominator_col = f"__den_{output_col}"

            weighted_sums[output_col] = (
                weighted_sums[numerator_col] / weighted_sums[denominator_col]
            )

        weighted_output_cols = [
            weighted_cols[col]
            for col in available_weighted_cols
        ]

        summary = summary.merge(
            weighted_sums[group_cols + weighted_output_cols],
            on=group_cols,
            how="left",
        )

    numeric_summary_cols = [
        "distance_km_sum",
        "elapsed_time_hours_sum",
        "timer_time_hours_sum",
        "moving_time_hours_sum",
        "tss_sum",
        "work_kj_sum",
        "ascent_m_sum",
        "descent_m_sum",
        "avg_speed_kmh_mean",
        "moving_avg_speed_estimated_kmh_mean",
        "avg_power_mean",
        "normalized_power_mean",
        "intensity_factor_mean",
        "avg_heart_rate_mean",
        "max_heart_rate_mean",
        "avg_cadence_mean",
        "rides_with_power_count",
        "rides_with_hr_count",
        "rides_with_cadence_count",
        "rides_with_moving_time_count",
        "longest_ride_km",
    ]

    for col in numeric_summary_cols:
        if col in summary.columns:
            summary[col] = pd.to_numeric(summary[col], errors="coerce")

    round_cols_1 = [
        "distance_km_sum",
        "elapsed_time_hours_sum",
        "timer_time_hours_sum",
        "moving_time_hours_sum",
        "tss_sum",
        "work_kj_sum",
        "ascent_m_sum",
        "descent_m_sum",
        "longest_ride_km",
    ]

    round_cols_2 = [
        "avg_speed_kmh_mean",
        "moving_avg_speed_estimated_kmh_mean",
        "avg_power_mean",
        "normalized_power_mean",
        "avg_heart_rate_mean",
        "max_heart_rate_mean",
        "avg_cadence_mean",
    ]

    round_cols_3 = ["intensity_factor_mean"]

    for col in round_cols_1:
        if col in summary.columns:
            summary[col] = summary[col].round(1)

    for col in round_cols_2:
        if col in summary.columns:
            summary[col] = summary[col].round(2)

    for col in round_cols_3:
        if col in summary.columns:
            summary[col] = summary[col].round(3)

    return summary



def main():
    rides = pd.read_excel(SOURCE_XLSX)

    rides = prepare_rides(rides)
    rides = add_garmin_activity_titles(rides)
    rides = add_bike_assignments(rides)

    rides_export_cols = [
        "file_name",
        "start_time",
        "end_time",
        "sport",
        "sub_sport",
        "device_label",
        "garmin_title",
        "garmin_match_offset",
        "fiets",
        "distance_km",
        "elapsed_time_min",
        "moving_avg_speed_estimated_kmh",
        "timer_time_min",
        "moving_time_implied_hms",
        "moving_time_final_hms",
        "moving_time_source",
        "moving_time_hours",
        "avg_speed_kmh",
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
        "year",
        "iso_year",
        "iso_week",
        "month",
        "year_month",
        "week_start",
        "month_start",
    ]

    rides_export_cols = [c for c in rides_export_cols if c in rides.columns]
    rides_export = rides[rides_export_cols].copy()

    weekly = build_summary(
        rides,
        ["iso_year", "iso_week", "week_start", "sport", "sub_sport"],
    )

    monthly = build_summary(
        rides,
        ["year", "month", "month_start", "year_month", "sport", "sub_sport"],
    )

    yearly = build_summary(
        rides,
        ["year", "sport", "sub_sport"],
    )

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        rides_export.to_excel(writer, sheet_name="rides", index=False)
        weekly.to_excel(writer, sheet_name="weekly", index=False)
        monthly.to_excel(writer, sheet_name="monthly", index=False)
        yearly.to_excel(writer, sheet_name="yearly", index=False)

    print(f"Klaar: {OUTPUT_XLSX}")
    print(f"Rides rows: {len(rides_export)}")
    print(f"Weekly rows: {len(weekly)}")
    print(f"Monthly rows: {len(monthly)}")
    print(f"Yearly rows: {len(yearly)}")


if __name__ == "__main__":
    main()