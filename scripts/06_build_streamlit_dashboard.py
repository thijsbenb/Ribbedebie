# meedere parameters in te stellen vanaf regel 282
from pathlib import Path
import base64
import shutil
import calendar
import time
import subprocess
import sys
import secrets
import string
import re
from rb_fit_compat_v1 import FitFile
import folium
from streamlit_folium import st_folium
from openpyxl import load_workbook
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
# === STARTUP PERFORMANCE DIAGNOSE ===
APP_STARTUP_PERF_START = time.perf_counter()
APP_STARTUP_PERF_LAST = APP_STARTUP_PERF_START
APP_STARTUP_PERF_ROWS = []
def app_startup_perf_mark(label):
    global APP_STARTUP_PERF_LAST
    now = time.perf_counter()
    delta_ms = (now - APP_STARTUP_PERF_LAST) * 1000
    total_ms = (now - APP_STARTUP_PERF_START) * 1000
    APP_STARTUP_PERF_ROWS.append(
        {
            "stap": label,
            "duur_ms": delta_ms,
            "totaal_ms": total_ms,
        }
    )
    APP_STARTUP_PERF_LAST = now
def render_app_startup_perf_log():
    if not APP_STARTUP_PERF_ROWS:
        return
    total_ms = APP_STARTUP_PERF_ROWS[-1]["totaal_ms"]
    lines = [
        "Startup diagnose",
        "",
        f"Totaal script-run: {total_ms:.0f} ms",
        "",
        "Stap                                    duur       totaal",
        "----------------------------------------------------------",
    ]
    for row in APP_STARTUP_PERF_ROWS:
        lines.append(
            f"{row['stap'][:38]:38} "
            f"{row['duur_ms']:7.0f} ms "
            f"{row['totaal_ms']:8.0f} ms"
        )
    with st.expander(
        f"⏱ Startup diagnose ({total_ms:.0f} ms)",
        expanded=False,
    ):
        st.code("\n".join(lines), language="text")
    print("\n".join(lines))
app_startup_perf_mark("script gestart na imports")
# === EINDE STARTUP PERFORMANCE DIAGNOSE ===
PROJECT_DIR = Path(r"C:\Users\thijs\garmin-project")
DATA_FILE = PROJECT_DIR / "data" / "output" / "dashboard_data.xlsx"
MAINTENANCE_FILE = PROJECT_DIR / "data" / "input" / "maintenance_v3_test.xlsx"
SCRIPT_DIR = PROJECT_DIR / "scripts"
REFRESH_SCRIPTS = [
    SCRIPT_DIR / "run_fit_pipeline_1_5.py",
    SCRIPT_DIR / "09_sync_ride_assignments.py",
    SCRIPT_DIR / "10_update_component_usage.py",
]
DESIGN_DIR = PROJECT_DIR / "design"
LANDING_DIR = DESIGN_DIR / "landing"
PARTS_DIR = DESIGN_DIR / "parts"
DASHBOARD_BG = DESIGN_DIR / "dashboard_bg.png"
FIT_SELECTED_DIR = PROJECT_DIR / "fit_files" / "output" / "selected_data"
FIT_DELETED_DIR = PROJECT_DIR / "fit_files" / "deleted"
LANDING_IMAGES = [
    LANDING_DIR / "frame1.png",
    LANDING_DIR / "frame2.png",
    LANDING_DIR / "frame3.png",
    LANDING_DIR / "frame4.png",
]
EXCLUDED_SPORTS = {"training", "ice_skating"}
EXCLUDED_SUBSPORTS = {"cardio", "strength"}
ROAD_CYCLING_SPORTS = {"cycling"}
ROAD_CYCLING_SUBSPORTS = {
    "road",
    "road_biking",
    "road cycling",
    "road_cycling",
}
ANNUAL_GOAL_KM = 10000
BAR_BLUE = "#1f77b4"
DASHBOARD_START_DATE = pd.Timestamp("2013-04-23")
DISTANCE_HIST_BIN_KM = 10   # breedte van de afstand-bins in km, bv 10 = 0-10, 10-20, 20-30
ASCENT_HIST_BIN_M = 100     # breedte van de hoogtemeter-bins in meters, bv 100 = 0-100, 100-200
CHAIN_FIRST_CHECK_GREEN_MAX_KM = 750
CHAIN_FIRST_CHECK_ORANGE_MAX_KM = 1000
CHAIN_RECHECK_GREEN_MAX_KM = 250
CHAIN_RECHECK_ORANGE_MAX_KM = 500
MONTH_LABELS_NL = {
    1: "Jan",
    2: "Feb",
    3: "Mrt",
    4: "Apr",
    5: "Mei",
    6: "Jun",
    7: "Jul",
    8: "Aug",
    9: "Sep",
    10: "Okt",
    11: "Nov",
    12: "Dec",
}
st.set_page_config(
    page_title="Garmin Dashboard",
    layout="wide",
)
if "refresh_success" in st.session_state:
    refresh_message = st.session_state.get("refresh_message", "")
    if st.session_state.refresh_success:
        st.success(refresh_message or "Data succesvol ververst.")
        if refresh_message and hasattr(st, "toast"):
            st.toast(refresh_message, icon="✅")
    else:
        st.error(refresh_message or "Data verversen is mislukt.")
    with st.expander("Refresh-log bekijken"):
        st.code(st.session_state.get("refresh_log", ""), language="text")
    del st.session_state.refresh_success
    del st.session_state.refresh_log
    if "refresh_message" in st.session_state:
        del st.session_state.refresh_message
@st.cache_data
def image_to_base64(path: Path):
    if not path.exists():
        return None
    return base64.b64encode(path.read_bytes()).decode()
def file_cache_key(path: Path):
    if not path.exists():
        return str(path), None, None
    stat = path.stat()
    return str(path), stat.st_size, stat.st_mtime_ns
@st.cache_data
def load_landing_images_cached(cache_keys):
    images = []
    for path_string, _, _ in cache_keys:
        encoded = image_to_base64(Path(path_string))
        if encoded:
            images.append(encoded)
    return images
def load_landing_images():
    cache_keys = [file_cache_key(path) for path in LANDING_IMAGES]
    return load_landing_images_cached(cache_keys)
@st.cache_data
def load_dashboard_bg_cached(cache_key):
    path_string, _, _ = cache_key
    return image_to_base64(Path(path_string))
def load_dashboard_bg():
    return load_dashboard_bg_cached(file_cache_key(DASHBOARD_BG))
def existing_selected_fit_names():
    # fast_delete_no_xlsx_saves_v1
    if not FIT_SELECTED_DIR.exists():
        return set()
    return {
        path.name
        for path in FIT_SELECTED_DIR.glob("*.fit")
    }
def filter_rows_to_existing_selected_fits(df, file_col="file_name"):
    # fast_delete_no_xlsx_saves_v1
    if df is None or df.empty or file_col not in df.columns:
        return df
    selected_files = existing_selected_fit_names()
    if not selected_files:
        return df
    out = df.copy()
    file_names = (
        out[file_col]
        .fillna("")
        .astype(str)
        .map(lambda value: Path(value).name.strip())
    )
    return out[file_names.isin(selected_files)].copy()
def filter_ride_choice_options_to_existing_fits(values):
    # fast_delete_no_xlsx_saves_v1
    selected_files = existing_selected_fit_names()
    if not selected_files:
        return values
    filtered = []
    for value in values:
        text = str(value or "").strip()
        if not text:
            continue
        matches = re.findall(r"([A-Za-z0-9_.-]+\.fit)", text)
        # Als er geen FIT-naam in de optie staat, laten we hem staan.
        # Normale rit_keuzes eindigen wel met een FIT-bestandsnaam.
        if not matches:
            filtered.append(text)
            continue
        if Path(matches[-1]).name.strip() in selected_files:
            filtered.append(text)
    return filtered
@st.cache_data
def load_data():
    # fast_delete_no_xlsx_saves_v1
    rides = pd.read_excel(DATA_FILE, sheet_name="rides")
    weekly = pd.read_excel(DATA_FILE, sheet_name="weekly")
    monthly = pd.read_excel(DATA_FILE, sheet_name="monthly")
    yearly = pd.read_excel(DATA_FILE, sheet_name="yearly")
    rides = filter_rows_to_existing_selected_fits(rides)
    for df in [rides, weekly, monthly, yearly]:
        for col in ["start_time", "end_time", "week_start", "month_start"]:
            if col in df.columns:
                df[col] = pd.to_datetime(
                    df[col],
                    errors="coerce",
                    format="mixed",
                )
    if "device_label" not in rides.columns:
        rides["device_label"] = ""
    return rides, weekly, monthly, yearly
@st.cache_data
def load_maintenance_data_cached(cache_key):
    path_string, _, _ = cache_key
    path = Path(path_string)
    if not path.exists():
        return pd.DataFrame()
    try:
        component_usage = pd.read_excel(
            path,
            sheet_name="component_usage",
        )
    except Exception:
        return pd.DataFrame()
    return component_usage
def load_maintenance_data():
    return load_maintenance_data_cached(file_cache_key(MAINTENANCE_FILE))
def component_asset_path(filename):
    path = PARTS_DIR / filename
    if path.exists():
        return path
    fallback = PARTS_DIR / "fallback.svg"
    if fallback.exists():
        return fallback
    return None
def is_real_fiets_filter(value):
    text = str(value or "").strip()
    return text not in {"", "Alle", "Kies fiets", "None", "nan", "NaN"}
def load_raw_component_usage_for_forms():
    df = load_maintenance_input_sheet("component_usage")
    if df is None:
        return pd.DataFrame()
    return df.copy()
def apply_global_maintenance_fiets_filter(df):
    # onderhoud-fiets-filter-component-fallback-v1
    selected_fiets = st.session_state.get(
        "maintenance_filter_fiets",
        "Kies fiets",
    )
    if not is_real_fiets_filter(selected_fiets):
        return df
    if df is None or df.empty:
        return df
    out = df.copy()
    selected = str(selected_fiets).strip()
    direct_columns = [
        "fiets",
        "fiets_component",
        "huidige_fiets",
        "_filter_fiets",
        "bike",
    ]
    has_component_reference = any(
        col in out.columns
        for col in ["component_id", "onderdeel", "ketting"]
    )
    direct_mask = pd.Series(False, index=out.index)
    has_direct_column_with_real_values = False
    for col in direct_columns:
        if col not in out.columns:
            continue
        values = (
            out[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        real_values = values[~values.str.lower().isin(["", "nan", "none", "nat"])]
        if not real_values.empty:
            has_direct_column_with_real_values = True
        direct_mask = direct_mask | values.eq(selected)
    # Zonder componentverwijzing kunnen we alleen direct op fiets filteren.
    if not has_component_reference:
        if has_direct_column_with_real_values:
            return out[direct_mask].copy()
        return out
    try:
        usage = load_maintenance_input_sheet("component_usage")
    except Exception:
        if has_direct_column_with_real_values:
            return out[direct_mask].copy()
        return out
    if usage is None or usage.empty:
        if has_direct_column_with_real_values:
            return out[direct_mask].copy()
        return out
    for col in ["component_id", "fiets_component"]:
        if col not in usage.columns:
            if has_direct_column_with_real_values:
                return out[direct_mask].copy()
            return out
    usage = usage.copy()
    usage["component_id"] = (
        usage["component_id"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    usage["fiets_component"] = (
        usage["fiets_component"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    selected_ids = (
        usage.loc[
            usage["fiets_component"].eq(selected),
            "component_id",
        ]
        .dropna()
        .astype(str)
        .str.strip()
    )
    selected_ids = [
        value
        for value in selected_ids
        if value
    ]
    component_mask = pd.Series(False, index=out.index)
    if selected_ids:
        selected_id_set = set(selected_ids)
        if "component_id" in out.columns:
            values = (
                out["component_id"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            component_mask = component_mask | values.isin(selected_id_set)
        for col in ["onderdeel", "ketting"]:
            if col not in out.columns:
                continue
            values = (
                out[col]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            extracted_ids = values.apply(extract_component_id_from_label)
            component_mask = component_mask | extracted_ids.isin(selected_id_set)
            for component_id in selected_ids:
                component_mask = component_mask | values.str.contains(
                    "(" + component_id + ")",
                    case=False,
                    regex=False,
                    na=False,
                )
                component_mask = component_mask | values.str.contains(
                    component_id,
                    case=False,
                    regex=False,
                    na=False,
                )
    combined_mask = direct_mask | component_mask
    if bool(combined_mask.any()):
        return out[combined_mask].copy()
    return out.iloc[0:0].copy()
def rb_component_tile_toggle(filter_key, filter_value):
    choice = (filter_key, str(filter_value))
    if st.session_state.get("rb_component_tile_filter") == choice:
        st.session_state.pop("rb_component_tile_filter", None)
    else:
        st.session_state["rb_component_tile_filter"] = choice
    st.session_state["rb_component_tile_revision"] = st.session_state.get("rb_component_tile_revision", 0) + 1
    st.session_state["component_delete_selected_id"] = ""


def rb_component_tile_clear():
    if st.session_state.get("rb_component_tile_filter") is not None:
        st.session_state.pop("rb_component_tile_filter", None)
        st.session_state["rb_component_tile_revision"] = st.session_state.get("rb_component_tile_revision", 0) + 1
        st.session_state["component_delete_selected_id"] = ""


def rb_component_tile_filter(df):
    choice = st.session_state.get("rb_component_tile_filter")
    columns = {"maintenance_filter_status": "status_berekend", "maintenance_filter_soort_onderdeel": "soort_onderdeel", "maintenance_filter_rotatiegroep": "rotatiegroep"}
    if not isinstance(choice, (tuple, list)) or len(choice) != 2:
        return df
    column = columns.get(choice[0])
    if column not in df.columns:
        return df
    return df.loc[df[column].fillna("").astype(str).str.strip().eq(str(choice[1]).strip())].copy()


def component_summary_card_rows(items, columns=4):
    # rb-component-summary-click-v4
    if not items:
        st.info("Geen onderdelen voor deze samenvatting.")
        return
    # Do not let an old selection hide all data when the source has changed.
    available = {(item.get("filter_key"), str(item.get("filter_value"))) for item in items}
    active = st.session_state.get("rb_component_tile_filter")
    if active is not None and tuple(active) not in available:
        rb_component_tile_clear()
        active = None
    for start in range(0, len(items), columns):
        cols = st.columns(columns)
        for col, item in zip(cols, items[start:start + columns]):
            title = item.get("title", "-")
            count = int(item.get("count", 0))
            subtitle = item.get("subtitle", "onderdelen")
            image = item.get("image", "fallback.svg")
            accent = item.get("accent", "#475569")
            image_path = component_asset_path(image)
            filter_key = item.get("filter_key")
            filter_value = item.get("filter_value")
            can_click = bool(filter_key and filter_value)
            selected = can_click and active == (filter_key, str(filter_value))
            # Native Streamlit button is layered over the decorative tile, not a JS event.
            tile_key = "rb_summary_tile_" + component_safe_key(str(filter_key)) + "_" + str(start + items[start:start + columns].index(item))
            scope = ".st-key-" + tile_key
            outline = accent if selected else "#d6dee6"
            fill = accent + "0D" if selected else "#ffffff80"
            with col:
                with st.container(key=tile_key, border=True):
                    if can_click:
                        render_safe_html(f"""<style>
                        {scope} {{position:relative!important;isolation:isolate;border:1px solid {outline}!important;
                            background:{fill}!important;border-radius:12px!important;cursor:pointer;
                            box-shadow:{'inset 0 0 0 1px ' + accent if selected else '0 2px 6px #15243b08'}!important;}}
                        {scope}:hover {{border-color:{accent}!important;box-shadow:0 3px 12px #15243b21!important;}}
                        {scope}:has(button:focus-visible) {{outline:2px solid {accent}!important;outline-offset:3px;}}
                        {scope} [data-testid="stElementContainer"]:has([data-testid="stButton"]) {{position:absolute!important;inset:0!important;width:100%!important;height:100%!important;min-height:0!important;margin:0!important;z-index:10!important;}}
                        {scope} [data-testid="stButton"] {{position:absolute!important;inset:0!important;width:100%!important;height:100%!important;}}
                        {scope} [data-testid="stButton"] button {{position:absolute!important;inset:0!important;width:100%!important;height:100%!important;min-height:0!important;padding:0!important;
                            margin:0!important;background:transparent!important;border:0!important;box-shadow:none!important;color:transparent!important;cursor:pointer!important;}}
                        {scope} [data-testid="stButton"] button * {{opacity:0!important;}}
                        </style>""")
                    text_col, image_col = st.columns([1.25, 1])
                    with text_col:
                        active_hint = ' <span style="font-size:.77rem;" aria-hidden="true">&#10003;</span>' if selected else ""
                        render_safe_html(f"""
                        <div style="font-size:0.84rem;font-weight:950;color:{accent};letter-spacing:0.03em;text-transform:uppercase;">
                            {component_html_escape(title)}{active_hint}
                        </div>
                        <div style="font-size:2.00rem;font-weight:950;line-height:1.05;color:#111827;margin-top:0.15rem;">{count}</div>
                        <div style="font-size:0.84rem;color:#475569;margin-top:0.18rem;">{component_html_escape(subtitle)}</div>
                        """)
                    with image_col:
                        if image_path is not None:
                            st.image(str(image_path), width="stretch")
                    if can_click:
                        st.button(
                            f"Wis filter {title}" if selected else f"Toon alleen {title}",
                            key=tile_key + "_select",
                            width="stretch",
                            on_click=rb_component_tile_toggle,
                            args=(filter_key, filter_value),
                            help="Klik opnieuw om de selectie te wissen" if selected else f"Filter onderdelen op {title}",
                        )
                                        # Filterknoppen op samenvattingskaarten verwijderd.

def render_component_summary_cards(component_usage):
    if component_usage is None:
        component_usage = pd.DataFrame()
    summary_df = component_usage.copy()
    for col in ["status_berekend", "soort_onderdeel", "rotatiegroep", "fiets_component"]:
        if col not in summary_df.columns:
            summary_df[col] = ""
    summary_mode = st.radio(
        "Kaarten tonen voor",
        ["Status", "Onderdeelsoort", "Rotatiegroep"],
        horizontal=True,
        key="component_usage_summary_mode",
        label_visibility="collapsed",
    )
    selected_fiets = st.session_state.get("maintenance_filter_fiets", "Kies fiets")
    if is_real_fiets_filter(selected_fiets):
        summary_df = summary_df[
            summary_df["fiets_component"].fillna("").astype(str).eq(selected_fiets)
        ].copy()
    mode_filter_map = {
        "Status": "maintenance_filter_status",
        "Onderdeelsoort": "maintenance_filter_soort_onderdeel",
        "Rotatiegroep": "maintenance_filter_rotatiegroep",
    }
    active_filter_key = mode_filter_map.get(summary_mode)
    tile_choice = st.session_state.get("rb_component_tile_filter")
    if tile_choice and tile_choice[0] != active_filter_key:
        rb_component_tile_clear()
    if summary_mode == "Status":
        status_cards = [
            {
                "value": "Gemonteerd",
                "image": "mounted.svg",
                "accent": "#15803d",
                "subtitle": "actief op de fiets",
            },
            {
                "value": "Gedemonteerd",
                "image": "demounted.svg",
                "accent": "#ea580c",
                "subtitle": "los of vervangen",
            },
            {
                "value": "Op voorraad",
                "image": "stock.svg",
                "accent": "#2563eb",
                "subtitle": "beschikbaar",
            },
            {
                "value": "Besteld",
                "image": "ordered.svg",
                "accent": "#7e22ce",
                "subtitle": "onderweg",
            },
        ]
        counts = (
            summary_df["status_berekend"]
            .fillna("")
            .astype(str)
            .str.strip()
            .value_counts()
        )
        items = []
        for card in status_cards:
            value = card["value"]
            items.append(
                {
                    "title": value,
                    "count": int(counts.get(value, 0)),
                    "subtitle": card["subtitle"],
                    "image": card["image"],
                    "accent": card["accent"],
                    "filter_key": "maintenance_filter_status",
                    "filter_value": value,
                    "clear_keys": [
                        "maintenance_filter_soort_onderdeel",
                        "maintenance_filter_rotatiegroep",
                    ],
                }
            )
        component_summary_card_rows(items, columns=4)
        return summary_mode
    if summary_mode == "Onderdeelsoort":
        values = (
            summary_df["soort_onderdeel"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        counts = values[values.ne("")].value_counts()
        items = []
        for value, count in counts.items():
            items.append(
                {
                    "title": value,
                    "count": int(count),
                    "subtitle": "onderdelen",
                    "image": component_image_filename_for_type(value),
                    "accent": "#334155",
                    "filter_key": "maintenance_filter_soort_onderdeel",
                    "filter_value": value,
                    "clear_keys": [
                        "maintenance_filter_status",
                        "maintenance_filter_rotatiegroep",
                    ],
                }
            )
        component_summary_card_rows(items, columns=4)
        return summary_mode
    values = (
        summary_df["rotatiegroep"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    counts = values[values.ne("")].value_counts()
    items = []
    for value, count in counts.items():
        _bg, fg = component_group_color(value)
        items.append(
            {
                "title": value,
                "count": int(count),
                "subtitle": "onderdelen in groep",
                "image": "chainring.svg",
                "accent": fg,
                "filter_key": "maintenance_filter_rotatiegroep",
                "filter_value": value,
                "clear_keys": [
                    "maintenance_filter_status",
                    "maintenance_filter_soort_onderdeel",
                ],
            }
        )
    component_summary_card_rows(items, columns=4)
    return summary_mode
def render_component_status_cards(component_usage):
    if component_usage is None:
        component_usage = pd.DataFrame()
    if "status_berekend" not in component_usage.columns:
        component_usage = component_usage.copy()
        component_usage["status_berekend"] = ""
    status_counts = (
        component_usage["status_berekend"]
        .fillna("")
        .astype(str)
        .str.strip()
        .value_counts()
    )
    status_cards = [
        {
            "status": "Gemonteerd",
            "image": "mounted.svg",
            "accent": "#15803d",
            "caption": "Actief op de fiets",
        },
        {
            "status": "Gedemonteerd",
            "image": "demounted.svg",
            "accent": "#ea580c",
            "caption": "Los of vervangen",
        },
        {
            "status": "Op voorraad",
            "image": "stock.svg",
            "accent": "#2563eb",
            "caption": "Beschikbaar",
        },
        {
            "status": "Besteld",
            "image": "ordered.svg",
            "accent": "#7e22ce",
            "caption": "Onderweg",
        },
    ]
    st.markdown("### Onderdelenstatus")
    cols = st.columns(4)
    for col, card in zip(cols, status_cards):
        status = card["status"]
        count = int(status_counts.get(status, 0))
        image_path = component_asset_path(card["image"])
        with col:
            with st.container(border=True):
                text_col, image_col = st.columns([1.2, 1])
                with text_col:
                    render_safe_html(
                        f"""
                        <div style="font-size:0.82rem;font-weight:850;color:{card['accent']};letter-spacing:0.02em;text-transform:uppercase;">
                            {status}
                        </div>
                        <div style="font-size:2.15rem;font-weight:950;line-height:1.05;color:#111827;margin-top:0.15rem;">
                            {count}
                        </div>
                        <div style="font-size:0.88rem;color:#475569;margin-top:0.2rem;">
                            onderdelen
                        </div>
                        <div style="font-size:0.84rem;color:#64748b;margin-top:0.55rem;">
                            {card['caption']}
                        </div>
                        """
                    )
                with image_col:
                    if image_path is not None:
                        st.image(str(image_path), width="stretch")
                button_key = (
                    "component_status_card_filter_"
                    + status.lower().replace(" ", "_")
                )
                if st.button(
                    f"Toon {status.lower()}",
                    key=button_key,
                    width="stretch",
                ):
                    st.session_state["maintenance_filter_status"] = status
                    st.rerun()
def component_image_filename_for_type(soort_onderdeel):
    text = str(soort_onderdeel or "").strip().lower()
    if "cassette" in text:
        return "cassette_mockup.png"
    if "kettingblad" in text:
        return "chainring_mockup.png"
    if text == "ketting" or "ketting " in text:
        return "chain_mockup.png"
    if "remschijf" in text:
        return "brake_disc.svg"
    if "remblok" in text:
        return "brake_pads.svg"
    if "band" in text:
        return "tire_gp5000.jpg"
    return "fallback.svg"
def component_status_badge_style(status):
    status_text = str(status or "").strip().lower()
    if status_text == "gemonteerd":
        return "#dcfce7", "#166534"
    if status_text == "gedemonteerd":
        return "#ffedd5", "#9a3412"
    if status_text == "op voorraad":
        return "#dbeafe", "#1d4ed8"
    if status_text == "besteld":
        return "#f3e8ff", "#7e22ce"
    if status_text == "definitief uit gebruik":
        return "#e5e7eb", "#374151"
    return "#f1f5f9", "#475569"
def component_text_value(row, column, fallback="-"):
    if column not in row.index:
        return fallback
    value = row.get(column, "")
    if pd.isna(value):
        return fallback
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return fallback
    return text
def component_km_value(row, column):
    if column not in row.index:
        return "-"
    value = pd.to_numeric(pd.Series([row.get(column)]), errors="coerce").iloc[0]
    if pd.isna(value):
        return "-"
    return f"{value:,.0f} km".replace(",", ".")
def component_percentage_value(row, column):
    if column not in row.index:
        return "-"
    value = pd.to_numeric(pd.Series([row.get(column)]), errors="coerce").iloc[0]
    if pd.isna(value):
        return "-"
    return f"{value:.2f}%".replace(".", ",")
def component_group_color(value):
    text = str(value or "").strip().lower()
    palette = [
        ("alpha", "#dbeafe", "#1d4ed8"),
        ("beta", "#f3e8ff", "#7e22ce"),
        ("gamma", "#dcfce7", "#166534"),
        ("delta", "#ffedd5", "#c2410c"),
        ("epsilon", "#fef9c3", "#a16207"),
        ("zeta", "#ccfbf1", "#0f766e"),
        ("eta", "#fae8ff", "#a21caf"),
        ("theta", "#e0f2fe", "#0369a1"),
        ("iota", "#fee2e2", "#b91c1c"),
        ("kappa", "#ede9fe", "#5b21b6"),
        ("lambda", "#fce7f3", "#be185d"),
        ("mu", "#ecfccb", "#4d7c0f"),
        ("nu", "#cffafe", "#0e7490"),
        ("xi", "#e5e7eb", "#374151"),
        ("omicron", "#dcfce7", "#15803d"),
        ("pi", "#fef3c7", "#b45309"),
        ("rho", "#e0e7ff", "#4338ca"),
        ("sigma", "#ffe4e6", "#be123c"),
        ("tau", "#f1f5f9", "#334155"),
        ("omega", "#ede9fe", "#6d28d9"),
    ]
    for key, bg, fg in palette:
        if text.startswith(key):
            return bg, fg
    if not text or text == "-":
        return "#f1f5f9", "#475569"
    return "#e5e7eb", "#374151"
def render_safe_html(html):
    if hasattr(st, "html"):
        st.html(html)
    else:
        st.markdown(html, unsafe_allow_html=True)
def component_html_escape(value):
    text = str(value or "")
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )
def component_safe_key(value):
    text = str(value or "").strip().lower()
    chars = []
    for char in text:
        if char.isalnum():
            chars.append(char)
        else:
            chars.append("_")
    key = "".join(chars).strip("_")
    return key or "onderdeel"
def component_date_value(row, column):
    if column not in row.index:
        return "-"
    value = row.get(column)
    if pd.isna(value):
        return "-"
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        text = str(value).strip()
        return text if text and text.lower() != "nan" else "-"
    return parsed.strftime("%d-%m-%Y")
def component_days_since(row, column):
    if column not in row.index:
        return "-"
    value = row.get(column)
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return "-"
    today = pd.Timestamp.today().normalize()
    days = int((today - parsed.normalize()).days)
    if days < 0:
        return "-"
    if days == 0:
        return "vandaag"
    if days == 1:
        return "1 dag"
    if days < 31:
        return f"{days} dagen"
    months = round(days / 30.4375, 1)
    if months < 12:
        return f"{str(months).replace('.', ',')} mnd"
    years = round(days / 365.25, 1)
    return f"{str(years).replace('.', ',')} jaar"
def component_float_from_value(value):
    parsed = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
    if pd.isna(parsed):
        return None
    return float(parsed)
def component_km_text_from_number(value):
    if value is None:
        return "-"
    return f"{value:,.0f} km".replace(",", ".")
def normalize_component_match_value(value):
    text = str(value or "").strip()
    if not text or text.lower() == "nan":
        return ""
    return text.lower()
def extract_component_id_from_label(value):
    text = str(value or "").strip()
    if text.endswith(")") and "(" in text:
        return text.rsplit("(", 1)[1].replace(")", "").strip()
    return ""
def build_component_history_mask(df, component_id, label, onderdeel, title):
    if df is None or df.empty:
        return pd.Series(False, index=df.index)
    mask = pd.Series(False, index=df.index)
    component_id_norm = normalize_component_match_value(component_id)
    component_cols = [
        col
        for col in df.columns
        if (
            "component" in str(col).lower()
            or "onderdeel" in str(col).lower()
        )
    ]
    if not component_cols:
        component_cols = ["onderdeel"]
    # 1. Strikt matchen op component_id.
    if component_id_norm:
        for col in component_cols:
            values = df[col].fillna("").astype(str).str.strip()
            mask = mask | values.str.lower().eq(component_id_norm)
            # Onderdeelvelden bevatten vaak "... (ON-ABC123)".
            extracted_ids = values.apply(extract_component_id_from_label)
            mask = mask | extracted_ids.str.lower().eq(component_id_norm)
            # Ook expliciet zoeken naar "(component_id)" als substring.
            mask = mask | values.str.lower().str.contains(
                "(" + component_id_norm + ")",
                regex=False,
                na=False,
            )
    # 2. Alleen als component_id niets vindt: exact match op label/onderdeel/title.
    if not bool(mask.any()):
        candidates = [
            normalize_component_match_value(value)
            for value in [onderdeel, label, title]
            if normalize_component_match_value(value)
        ]
        for col in component_cols:
            values_norm = (
                df[col]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
            )
            for candidate in candidates:
                if len(candidate) < 4:
                    continue
                mask = mask | values_norm.eq(candidate)
    return mask
def history_is_blank(value):
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except Exception:
        pass
    text = str(value).strip()
    return text == "" or text.lower() in {"nan", "none", "nat", "-"}
def history_first_value(row, columns):
    for col in columns:
        if col not in row.index:
            continue
        value = row.get(col)
        if not history_is_blank(value):
            return value
    return ""
def history_effective_date(row):
    value = history_first_value(
        row,
        [
            "datum",
            "berekende_datum",
            "effectieve_datum",
            "datum_berekend",
            "rit_datum",
            "start_time",
            "starttijd",
        ],
    )
    if history_is_blank(value):
        return "-"
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.notna(parsed):
        return parsed.strftime("%d-%m-%Y")
    return str(value).strip()
def component_current_reference_km(row):
    install_km = component_float_from_value(row.get("laatste_installatie_kmstand"))
    since_install_km = component_float_from_value(row.get("km_sinds_laatste_installatie"))
    if install_km is not None and since_install_km is not None:
        return install_km + since_install_km
    demount_km = component_float_from_value(row.get("laatste_demontage_kmstand"))
    if demount_km is not None:
        return demount_km
    return None
def component_last_cleaned_summary(row):
    component_id = component_text_value(row, "component_id", "")
    label = component_text_value(row, "weergavenaam", "")
    onderdeel = component_text_value(row, "onderdeel", "")
    title = component_text_value(row, "type_nummer", "")
    status = component_text_value(row, "status_berekend", "")
    install_km = component_float_from_value(row.get("laatste_installatie_kmstand"))
    current_reference_km = component_current_reference_km(row)
    km_since_install = component_float_from_value(row.get("km_sinds_laatste_installatie"))
    if install_km is None or current_reference_km is None:
        return "-"
    # Een gemonteerd onderdeel telt als schoon vanaf montage.
    # Alleen als er daarna een schoonmaak/wax/smeeractie is, gebruiken we die als nieuw nulpunt.
    default_since_clean = km_since_install
    if default_since_clean is None:
        default_since_clean = current_reference_km - install_km
    if default_since_clean is None or default_since_clean < 0:
        default_text = "-"
    else:
        default_text = component_km_text_from_number(default_since_clean)
    df = load_maintenance_input_sheet("onderhoud_logboek")
    df = apply_global_maintenance_fiets_filter(df)
    if df is None or df.empty:
        if str(status).strip().lower() == "gemonteerd":
            return default_text
        return "-"
    out = df.copy()
    for col in [
        "actie",
        "onderdeel",
        "component_id",
        "berekende_datum",
        "datum",
        "berekende_kmstand",
        "kmstand",
    ]:
        if col not in out.columns:
            out[col] = ""
    action_text = out["actie"].fillna("").astype(str).str.lower()
    clean_mask = (
        action_text.str.contains("schoon", regex=False, na=False)
        | action_text.str.contains("clean", regex=False, na=False)
        | action_text.str.contains("wax", regex=False, na=False)
        | action_text.str.contains("smeren", regex=False, na=False)
    )
    match_mask = build_component_history_mask(
        out,
        component_id=component_id,
        label=label,
        onderdeel=onderdeel,
        title=title,
    )
    out = out[clean_mask & match_mask].copy()
    if out.empty:
        if str(status).strip().lower() == "gemonteerd":
            return default_text
        return "-"
    out["_datum_effectief"] = out.apply(history_effective_date, axis=1)
    out["_km_effectief_raw"] = out.apply(
        lambda r: history_first_value(
            r,
            [
                "berekende_kmstand",
                "kmstand",
                "effectieve_kmstand",
                "kmstand_berekend",
            ],
        ),
        axis=1,
    )
    out["_clean_km"] = out["_km_effectief_raw"].apply(component_float_from_value)
    # Alleen schoonmaakacties ná laatste montage en vóór/óp huidige referentiestand tellen.
    out = out[
        out["_clean_km"].notna()
        & out["_clean_km"].ge(install_km)
        & out["_clean_km"].le(current_reference_km)
    ].copy()
    if out.empty:
        if str(status).strip().lower() == "gemonteerd":
            return default_text
        return "-"
    out["_datum_sort"] = pd.to_datetime(
        out["_datum_effectief"],
        errors="coerce",
        dayfirst=True,
    )
    out["_row_number"] = out.index + 2
    out = out.sort_values(
        ["_clean_km", "_datum_sort", "_row_number"],
        ascending=[False, False, False],
        kind="stable",
    )
    last = out.iloc[0]
    last_clean_km = component_float_from_value(last.get("_clean_km"))
    if last_clean_km is None:
        if str(status).strip().lower() == "gemonteerd":
            return default_text
        return "-"
    km_since_clean = current_reference_km - last_clean_km
    if km_since_clean < 0:
        return "-"
    total_used = component_float_from_value(row.get("km_totaal_in_gebruik"))
    if km_since_install is not None and km_since_clean > km_since_install:
        return default_text
    if total_used is not None and km_since_clean > total_used:
        return "-"
    return component_km_text_from_number(km_since_clean)
def rb_open_component_edit_v5(component_id):
    # Native callbacks run before the next page render, not halfway through a grid.
    selected_choice = component_choice_by_id(component_id)
    if not selected_choice:
        st.session_state["rb_component_edit_error_v5"] = (
            "Kon het geselecteerde onderdeel niet koppelen aan het bewerkformulier."
        )
        return
    st.session_state.pop("rb_component_edit_error_v5", None)
    st.session_state.show_component_entry_form = False
    st.session_state.show_component_edit_form = True
    st.session_state.component_edit_choice = selected_choice
    st.session_state.component_delete_selected_id = ""


def component_render_small_card(row, compact=False):
    # component-card-design-fullwidth-overlay-v1

    def first_component_note():
        note_cols = [
            "component_notities",
            "component_notitie",
            "component_opmerkingen",
            "component_opmerking",
            "onderdeel_notities",
            "onderdeel_notitie",
            "onderdeel_opmerkingen",
            "onderdeel_opmerking",
            "notities_onderdeel",
            "notitie_onderdeel",
            "opmerkingen_onderdeel",
            "opmerking_onderdeel",
        ]

        for col in note_cols:
            value = component_text_value(row, col, "")
            if value and value != "-":
                return value

        return ""

    def first_text(columns, fallback="-"):
        for col in columns:
            value = component_text_value(row, col, "")
            if value and value != "-":
                return value
        return fallback

    def clean_display_text(value):
        text = str(value or "").strip()

        if not text or text == "-":
            return "-"

        if " (" in text:
            text = text.split(" (", 1)[0].strip()

        return text or "-"

    def normalize_spaces(text):
        return " ".join(str(text or "").split()).strip()

    def strip_known_parts(text, parts):
        result = normalize_spaces(text)

        for part in parts:
            part = normalize_spaces(part)
            if not part or part == "-":
                continue
            result = result.replace(part, " ")

        result = result.replace("  ", " ")
        result = normalize_spaces(result)
        return result

    def group_header_style(group):
        text = str(group or "").strip().lower()

        if "alpha" in text:
            return {
                "bg": "#2563eb",
                "soft": "#dbeafe",
                "border": "#60a5fa",
                "button": "#2563eb",
            }

        if "beta" in text:
            return {
                "bg": "#16a34a",
                "soft": "#dcfce7",
                "border": "#86efac",
                "button": "#15803d",
            }

        if "gamma" in text:
            return {
                "bg": "#f97316",
                "soft": "#ffedd5",
                "border": "#fdba74",
                "button": "#ea580c",
            }

        if "delta" in text:
            return {
                "bg": "#7c3aed",
                "soft": "#ede9fe",
                "border": "#c4b5fd",
                "button": "#6d28d9",
            }

        return {
            "bg": "#64748b",
            "soft": "#f1f5f9",
            "border": "#cbd5e1",
            "button": "#475569",
        }

    def metric_html(icon, label, value, accent="#111827"):
        return f"""
        <div class="rb-component-metric">
            <div class="rb-component-metric-icon">{component_html_escape(icon)}</div>
            <div class="rb-component-metric-label">{component_html_escape(label)}</div>
            <div class="rb-component-metric-value" style="color:{accent};">{component_html_escape(value)}</div>
        </div>
        """

    def image_data_uri(path):
        if path is None:
            return ""

        try:
            import base64
            import mimetypes

            mime = mimetypes.guess_type(str(path))[0] or "image/png"

            with open(path, "rb") as f:
                raw = f.read()

            return "data:" + mime + ";base64," + base64.b64encode(raw).decode("ascii")
        except Exception:
            return ""

    soort = component_text_value(row, "soort_onderdeel", "Onderdeel")
    image_path = component_asset_path(component_image_filename_for_type(soort))

    status = component_text_value(row, "status_berekend", "Onbekend")
    badge_bg, badge_fg = component_status_badge_style(status)

    rotation = component_text_value(row, "rotatiegroep", "-")
    bike_raw = first_text(["huidige_fiets", "fiets_component", "fiets"], "-")

    group_label = clean_display_text(rotation)
    bike = clean_display_text(bike_raw)
    group_style = group_header_style(rotation)

    weergavenaam = component_text_value(row, "weergavenaam", "")
    onderdeel = component_text_value(row, "onderdeel", "")
    type_nummer = component_text_value(row, "type_nummer", "")
    merk = component_text_value(row, "merk", "")
    model = component_text_value(row, "model", "")
    cassette_range = component_text_value(row, "cassette_range", "")

    component_id = component_text_value(row, "component_id", "")

    if not component_id or component_id == "-":
        component_id = component_text_value(row, "id", "")

    installed_km = component_km_value(row, "km_sinds_laatste_installatie")
    total_km = component_km_value(row, "km_totaal_in_gebruik")
    wear = component_percentage_value(row, "slijtage_rek_percentage")
    km_since_cleaned = component_last_cleaned_summary(row)

    notes = first_component_note()
    notes_text = notes if notes else "Geen onderdeelnotities."

    has_component_id = bool(component_id and component_id != "-")

    generic_names = {
        "onderdeel",
        "cassette",
        "ketting",
        "kettingblad",
        "groot kettingblad",
        "klein kettingblad",
        "band",
        "schakelkabel voor",
        "schakelkabel achter",
        "remblok",
        "remschijf",
    }

    def derive_display_title():
        candidates = [
            weergavenaam,
            type_nummer,
            onderdeel,
        ]

        cleaned_candidates = []

        for candidate in candidates:
            txt = clean_display_text(candidate)
            txt = strip_known_parts(
                txt,
                [
                    bike,
                    cassette_range,
                    rotation,
                    "ROQA",
                    "FI-NG3D1P",
                    "FLYER",
                    "FI-WQ0M1A",
                ],
            )
            txt = normalize_spaces(txt)

            if txt and txt != "-" and txt not in cleaned_candidates:
                cleaned_candidates.append(txt)

        for candidate in cleaned_candidates:
            lower = candidate.lower()
            if lower not in generic_names:
                return candidate

        for candidate in cleaned_candidates:
            if candidate and candidate != "-":
                return candidate

        return clean_display_text(soort)

    display_title = derive_display_title()

    def title_with_group(title, group):
        title_text = normalize_spaces(title)
        group_text = clean_display_text(group)

        if not title_text or title_text == "-":
            title_text = clean_display_text(soort)

        if not group_text or group_text == "-":
            return title_text

        if group_text.lower() in title_text.lower():
            return title_text

        parts = title_text.split()

        # Voorbeeld: "Ketting 3" -> "Ketting Gamma 3"
        if len(parts) >= 2 and parts[-1].isdigit():
            return " ".join(parts[:-1] + [group_text, parts[-1]])

        # Voorbeeld: "Cassette" -> "Cassette Gamma"
        return f"{title_text} {group_text}"

    overlay_title = display_title

    overlay_meta_parts = []

    if group_label and group_label != "-":
        overlay_meta_parts.append(group_label)

    if bike and bike != "-":
        overlay_meta_parts.append(bike)

    overlay_meta = ""

    subtitle_parts = []

    if cassette_range and cassette_range != "-":
        subtitle_parts.append(cassette_range)

    for value in [merk, model]:
        if value and value != "-":
            subtitle_parts.append(value)

    subtitle = " · ".join(subtitle_parts) if subtitle_parts else ""

    card_key_source = component_id or display_title or weergavenaam or type_nummer or onderdeel or str(getattr(row, "name", ""))
    card_key = component_safe_key(card_key_source)

    img_uri = image_data_uri(image_path)

    # rb-compact-component-cards-v1
    # rb-premium-component-cards-v2
    # rb-component-metric-icons-v3
    esc = component_html_escape
    is_mounted = status.strip().lower() == "gemonteerd"
    status_color = {
        "gemonteerd": "#eab308",
        "gedemonteerd": "#c56a16",
        "op voorraad": "#2563eb",
        "besteld": "#9333ea",
        "definitief uit gebruik": "#64748b",
    }.get(status.strip().lower(), "#64748b")
    # Light yellow/orange need dark text; blue/purple/gray need white text.
    status_ink = "#111111" if status.strip().lower() in ("gemonteerd", "gedemonteerd") else "#ffffff"
    status_shade = "white" if status_ink == "#111111" else "black"
    group_color = group_style["bg"]
    # Retain the established card colors; extend to previously neutral groups.
    if group_color == "#64748b" and group_label not in ("", "-"):
        _, group_color = component_group_color(group_label)
    outer_color = "#eab308" if is_mounted else "transparent"
    header_text = " | ".join(str(v) for v in (group_label, cassette_range, bike)
                             if v and v != "-") or "Onderdeel"
    overlay_title = title_with_group(display_title, group_label)
    full_title = " | ".join(v for v in (overlay_title, merk, model) if v and v != "-")

    # The canonical notes live in components, not in calculated component_usage.
    if has_component_id:
        component_rows = load_maintenance_input_sheet("components")
        if component_rows is not None and not component_rows.empty and "id" in component_rows.columns:
            matched = component_rows.loc[component_rows["id"].fillna("").astype(str).str.strip().eq(component_id)]
            if len(matched) == 1 and "notities" in matched.columns:
                notes = component_text_value(matched.iloc[0], "notities", "")
    notes = str(notes or "").strip()
    if notes == "-":
        notes = ""
    notes_html = ""
    if notes:
        notes_html = f'''<div class="rb-card-note" tabindex="0" title="{esc(notes)}">
            <div class="rb-card-note-title">&#9635; Notities</div>
            <div class="rb-card-note-text">{esc(notes)}</div>
        </div>'''
    photo_html = (f'<img src="{img_uri}" alt="{esc(overlay_title)}">' if img_uri
                  else '<div class="rb-card-no-image">Geen afbeelding</div>')
    scope = f".st-key-rb_compact_card_{card_key}"

    with st.container(key=f"rb_compact_card_{card_key}", border=False):
        card_css = f'''<style>

        {scope} {{
            box-sizing:border-box!important; width:280px!important; max-width:100%!important;
            align-self:flex-start!important; border:4px solid {outer_color}!important;
            box-shadow:inset 0 0 0 3px #fff,inset 0 0 0 6px {group_color},0 4px 11px #15243b12!important;
            background:linear-gradient(180deg,#fff 60%,#f7f9fc)!important; border-radius:17px!important;
            padding:6px!important; gap:0.20rem!important; color:#111827!important;
        }}
        {scope}:hover {{box-shadow:inset 0 0 0 3px #fff,inset 0 0 0 6px {group_color},0 7px 20px #15243b26!important;}}
        {scope} .rb-card-body {{box-sizing:border-box;width:100%;overflow:hidden;background:linear-gradient(180deg,#fff 60%,#f7f9fc);border-radius:11px;}}
        {scope} .rb-card-header {{height:34px;box-sizing:border-box;background:linear-gradient(155deg,color-mix(in srgb,{group_color},white 11%),{group_color} 65%,color-mix(in srgb,{group_color},black 11%));color:#fff;
            display:flex;align-items:center;justify-content:center;padding:0 4px;font-size:14px;font-weight:750;letter-spacing:.025em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}}
        {scope} .rb-card-photo {{height:169px;position:relative;display:flex;align-items:center;overflow:hidden;isolation:isolate;
            background:radial-gradient(ellipse at 42% 34%,#f8fafc 0%,#e0e8ec 44%,#a7bac3 100%);}}
        {scope} .rb-card-photo::before {{content:"";position:absolute;inset:0;z-index:-1;background:linear-gradient(151deg,transparent 11%,#fff5 11.4%,#fff1 37%,#708d9b40 37.5%,transparent 67%),linear-gradient(169deg,transparent 70%,#f5f9fbcc 70.5%,#a5bac3 100%);}}
        {scope} .rb-card-photo::after {{content:"";position:absolute;z-index:-1;left:8%;right:19%;bottom:14%;height:14px;background:#25364342;filter:blur(8px);border-radius:50%;}}
        {scope} .rb-card-photo img {{display:block;width:calc(100% - 25px);height:100%;object-fit:contain;object-position:center;padding:7px 6px;box-sizing:border-box;filter:drop-shadow(0 6px 5px #14212c49);}}
        {scope} .rb-card-no-image {{width:calc(100% - 25px);display:flex;align-items:center;justify-content:center;color:#64748b;font-size:12px;}}
        {scope} .rb-card-status {{position:absolute;right:0;top:0;bottom:0;width:25px;display:flex;align-items:center;justify-content:center;
            background:linear-gradient(165deg,color-mix(in srgb,{status_color},{status_shade} 12%),{status_color});color:{status_ink}!important;box-shadow:-2px 1px 5px #18212d26;}}
        {scope} .rb-card-status span {{color:{status_ink}!important;-webkit-text-fill-color:{status_ink}!important;text-shadow:none!important;writing-mode:vertical-rl;transform:rotate(180deg);white-space:nowrap;font-size:11px;font-weight:850;letter-spacing:.4px;}}
        {scope} .rb-card-details {{padding:7px 9px 0;background:transparent;}}
        {scope} .rb-card-title {{height:37px;display:block;font-size:24px;font-weight:800;line-height:37px;letter-spacing:-.65px;color:#111827;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin-bottom:5px;}}
        {scope} .rb-card-metrics {{padding:1px 5px;}}
        {scope} .rb-card-metric {{display:grid;grid-template-columns:16px minmax(0,1fr) max-content;gap:4px;align-items:center;height:34px;border-bottom:1px solid #edf1f5;}}
        {scope} .rb-card-metric:last-child {{border:0;}}
        {scope} .rb-card-metric-icon {{grid-column:1;grid-row:1;display:block;width:16px;height:16px;background-color:#475569;mask-repeat:no-repeat;mask-size:contain;mask-position:center;-webkit-mask-repeat:no-repeat;-webkit-mask-size:contain;-webkit-mask-position:center;}}
        {scope} .rb-card-metric-label {{grid-column:2;grid-row:1;min-width:0;font-size:16px;color:#334155;font-weight:550;white-space:nowrap;line-height:1.15;letter-spacing:-.3px;}}
        {scope} .rb-card-metric-label-long {{font-size:15px;letter-spacing:-.35px;}}
        {scope} .rb-card-metric-value {{grid-column:3;grid-row:1;font-size:18px;font-weight:780;color:#111827;white-space:nowrap;text-align:right;font-variant-numeric:tabular-nums;letter-spacing:-.4px;}}
        {scope} .rb-card-icon-total {{mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22M5%2021%209%203m10%2018L15%203M12%205v3m0%204v3m0%204v2%22%2F%3E%3C%2Fsvg%3E");-webkit-mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22M5%2021%209%203m10%2018L15%203M12%205v3m0%204v3m0%204v2%22%2F%3E%3C%2Fsvg%3E");}}
        {scope} .rb-card-icon-mount {{mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22M14%206%2018%202a7%207%200%200%201-8%209L4%2018a2%202%200%200%200%203%203l7-7a7%207%200%200%200%208-8l-4%204z%22%2F%3E%3C%2Fsvg%3E");-webkit-mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22M14%206%2018%202a7%207%200%200%201-8%209L4%2018a2%202%200%200%200%203%203l7-7a7%207%200%200%200%208-8l-4%204z%22%2F%3E%3C%2Fsvg%3E");}}
        {scope} .rb-card-icon-clean {{mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22m12%202%202.5%207.5L22%2012l-7.5%202.5L12%2022l-2.5-7.5L2%2012l7.5-2.5L12%202z%22%2F%3E%3C%2Fsvg%3E");-webkit-mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22m12%202%202.5%207.5L22%2012l-7.5%202.5L12%2022l-2.5-7.5L2%2012l7.5-2.5L12%202z%22%2F%3E%3C%2Fsvg%3E");background-color:#ca9200;}}
        {scope} .rb-card-icon-wear {{mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22m12%203%2010%205-10%205L2%208l10-5zM2%2012l10%205%2010-5M2%2016l10%205%2010-5%22%2F%3E%3C%2Fsvg%3E");-webkit-mask-image:url("data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%20viewBox%3D%220%200%2024%2024%22%20fill%3D%22none%22%20stroke%3D%22black%22%20stroke-width%3D%221.7%22%20stroke-linecap%3D%22round%22%20stroke-linejoin%3D%22round%22%3E%3Cpath%20d%3D%22m12%203%2010%205-10%205L2%208l10-5zM2%2012l10%205%2010-5M2%2016l10%205%2010-5%22%2F%3E%3C%2Fsvg%3E");}}
        {scope} .rb-card-note-slot {{height:65px;box-sizing:border-box;padding-top:5px;overflow:hidden;}}
        {scope} .rb-card-note {{height:60px;box-sizing:border-box;overflow:auto;background:linear-gradient(135deg,#fff9e6,#fff2ce);color:#69511a;border:1px solid #eedcaa;border-radius:7px;padding:4px 6px;font-size:13px;line-height:1.25;scrollbar-width:thin;}}
        {scope} .rb-card-note-title {{font-size:12px;font-weight:850;margin-bottom:2px;color:#63470b;}}
        {scope} .rb-card-note-text {{white-space:pre-wrap;overflow-wrap:anywhere;}}
        {scope} [data-testid="stHorizontalBlock"]:has([class*="st-key-component_card_history_button_"]) {{box-sizing:border-box;gap:4px!important;background:#f9fafc;border:1px solid #dfe6ee;border-radius:8px;margin:4px 9px 7px;width:calc(100% - 18px);}}
        {scope} [class*="st-key-component_card_history_button_"] button,
        {scope} [class*="st-key-component_card_edit_button_"] button,
        {scope} [class*="st-key-component_card_delete_button_"] button {{min-height:34px!important;height:34px!important;padding:0!important;border:0!important;background:transparent!important;box-shadow:none!important;color:#25364b!important;border-radius:6px!important;}}
        {scope} [class*="st-key-component_card_"] button [data-testid="stIconMaterial"] {{font-size:22px!important;}}
        {scope} [class*="st-key-component_card_"] button:disabled {{opacity:.38!important;}}
        {scope} [class*="st-key-component_card_history_button_"] button:hover,
        {scope} [class*="st-key-component_card_edit_button_"] button:hover {{background:#e6eefb!important;color:#1d4ed8!important;}}
        {scope} [class*="st-key-component_card_delete_button_"] button:hover {{background:#fee2e2!important;color:#b91c1c!important;}}
        </style>'''
        def compact_metric(label, value, accent="#111827"):
            icon_key = {"Totaal km": "total", "Sinds montage": "mount", "Sinds schoonmaak": "clean", "Slijtage": "wear"}[label]
            label_class = "rb-card-metric-label" + (" rb-card-metric-label-long" if icon_key == "clean" else "")
            return f'<div class="rb-card-metric"><span class="rb-card-metric-icon rb-card-icon-{icon_key}" aria-hidden="true"></span><span class="{label_class}">{esc(label)}</span><span class="rb-card-metric-value" style="color:{accent}">{esc(value)}</span></div>'

        render_safe_html(card_css + f'''<div class="rb-card-body">
            <div class="rb-card-header" title="{esc(header_text)}">{esc(header_text)}</div>
            <div class="rb-card-photo">{photo_html}
                <div class="rb-card-status"><span>{esc(status.upper())}</span></div>
            </div>
            <div class="rb-card-details">
                <div class="rb-card-title" title="{esc(full_title)}">{esc(overlay_title)}</div>
                <div class="rb-card-metrics">
                {compact_metric("Totaal km", total_km)}
                {compact_metric("Sinds montage", installed_km)}
                {compact_metric("Sinds schoonmaak", km_since_cleaned)}
                {compact_metric("Slijtage", wear, badge_fg)}
                </div>
                <div class="rb-card-note-slot">{notes_html}</div>
            </div>
        </div>''')

        card_action_cols = st.columns([1.04, 0.92, 1.00], gap="small")

        with card_action_cols[0]:
            with st.container(key=f"component_card_history_button_{card_key}"):
                if st.button(
                    ":material/history:",
                    key=f"component_card_history_{card_key}",
                    width="stretch",
                    type="secondary",
                    help="Bekijk geschiedenis",
                ):
                    st.session_state["component_history_selected"] = {
                        "component_id": component_id,
                        "label": overlay_title or display_title or weergavenaam or soort,
                        "onderdeel": onderdeel,
                        "title": overlay_title or display_title or weergavenaam or soort,
                    }
                    st.rerun()

        with card_action_cols[1]:
            with st.container(key=f"component_card_edit_button_{card_key}"):
                st.button(
                    ":material/edit:",
                    key=f"component_card_edit_{card_key}",
                    width="stretch",
                    type="secondary",
                    help="Bewerken",
                    disabled=not has_component_id,
                    on_click=rb_open_component_edit_v5,
                    args=(component_id,),
                )

        with card_action_cols[2]:
            with st.container(key=f"component_card_delete_button_{card_key}"):
                if st.button(
                    ":material/delete:",
                    key=f"component_card_delete_{card_key}",
                    width="stretch",
                    type="secondary",
                    help="Verwijderen",
                    disabled=not has_component_id,
                ):
                    st.session_state.show_component_entry_form = False
                    st.session_state.show_component_edit_form = False
                    st.session_state.component_edit_choice = ""
                    st.session_state.component_delete_selected_id = component_id
                    st.session_state.confirm_delete_selected_component = False
                    st.rerun()

        if st.session_state.get("component_delete_selected_id", "") == component_id:
            delete_choice = component_choice_by_id(component_id)

            st.warning("Controleer het geselecteerde onderdeel vóór verwijderen.")

            if delete_choice:
                st.code(delete_choice, language="text")
            else:
                st.code(component_id, language="text")

            references = component_reference_summary(component_id)
            has_references = references.get("total_count", 0) > 0

            if has_references:
                st.error(
                    references.get("summary", "Dit onderdeel heeft nog koppelingen.")
                    + "\\n\\nVerwijder eerst de gekoppelde onderhoudsacties "
                    "en/of kettingmetingen via de beheertabellen. "
                    "Daarna kun je dit onderdeel verwijderen."
                )
            else:
                st.caption(
                    "Geen gekoppelde onderhoudsacties of kettingmetingen gevonden. "
                    "Verwijderen is veilig als dit testdata of foutieve invoer was."
                )

            confirm_delete = st.checkbox(
                "Ik wil dit onderdeel verwijderen",
                key=f"component_card_confirm_delete_{card_key}",
                disabled=has_references,
            )

            delete_cols = st.columns(2)

            with delete_cols[0]:
                if st.button(
                    "🗑️ Verwijderen bevestigen",
                    key=f"component_card_confirm_delete_button_{card_key}",
                    disabled=(not confirm_delete or has_references),
                    width="stretch",
                    type="secondary",
                ):
                    try:
                        row_idx, summary = clear_component_row_by_id(component_id)

                        if row_idx is None:
                            st.info(summary)
                            return

                        log = run_maintenance_workbook_full_update()

                        st.session_state.refresh_success = True
                        st.session_state.refresh_log = (
                            f"Onderdeel verwijderd uit Excel-rij {row_idx}\\n"
                            f"{summary}\\n\\n{log}"
                        )

                        st.session_state.component_delete_selected_id = ""
                        st.session_state.show_component_entry_form = False
                        st.session_state.show_component_edit_form = False
                        st.session_state.component_edit_choice = ""

                        st.rerun()

                    except PermissionError:
                        st.error(
                            "Kon het onderhoudsbestand niet opslaan. "
                            "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                        )

                    except Exception as e:
                        st.error(f"Onderdeel verwijderen is mislukt: {e}")

            with delete_cols[1]:
                if st.button(
                    "↩️ Verwijderen annuleren",
                    key=f"component_card_cancel_delete_{card_key}",
                    width="stretch",
                    type="secondary",
                ):
                    st.session_state.component_delete_selected_id = ""
                    st.rerun()











def component_sort_cards(card_df):
    if card_df is None or card_df.empty:
        return card_df
    sort_cols = [
        col
        for col in [
            "rotatiegroep_order",
            "rotatiegroep",
            "_soort_sort",
            "kettingnummer_sort",
            "weergavenaam",
        ]
        if col in card_df.columns
    ]
    if not sort_cols:
        return card_df
    return card_df.sort_values(
        sort_cols,
        ascending=True,
        kind="stable",
    ).copy()
def render_premium_component_grid(df, grid_key):
    rows = list(df.iterrows())
    if not rows:
        return
    rows.sort(key=lambda item: str(item[1].get("status_berekend", "")).strip().lower() != "gemonteerd")
    key = "rb_premium_grid_" + component_safe_key(grid_key)
    scope = ".st-key-" + key
    with st.container(key=key):
        # Only the outer columns containing cards become a wrapping grid. Nested action columns stay native.
        selector = scope + ' [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] [class*="st-key-rb_compact_card_"])'
        render_safe_html(f"""<style>
        {selector} {{display:grid!important;grid-template-columns:repeat(auto-fill,minmax(min(100%,280px),280px))!important;gap:12px!important;justify-content:start!important;align-items:start!important;width:100%!important;}}
        {selector} > [data-testid="stColumn"] {{width:100%!important;min-width:0!important;max-width:100%!important;flex:unset!important;}}
        </style>""")
        cols = st.columns(len(rows), gap="small")
        for col, (_, row) in zip(cols, rows):
            with col:
                component_render_small_card(row, compact=True)

def render_grouped_component_cards(card_df, group_col, title_prefix=""):
    # component-card-layout-v3
    if card_df is None or card_df.empty:
        st.info("Geen onderdelen voor deze kaartweergave.")
        return

    card_df = component_sort_cards(card_df)

    groups = [
        str(value).strip()
        for value in card_df[group_col].fillna("").astype(str).unique()
        if str(value).strip()
    ]

    if not groups:
        groups = ["Onbekend"]

    for group in groups:
        if group == "Onbekend":
            group_df = card_df[
                card_df[group_col].fillna("").astype(str).str.strip().eq("")
            ].copy()
        else:
            group_df = card_df[
                card_df[group_col].fillna("").astype(str).str.strip().eq(group)
            ].copy()

        if group_df.empty:
            continue

        group_bg, group_fg = component_group_color(group)
        if group_col == "rotatiegroep":
            group_fg = {"alpha": "#2563eb", "beta": "#16a34a", "gamma": "#f97316", "delta": "#7c3aed"}.get(str(group).split()[0].lower(), group_fg)
            group_bg = group_fg + "18"

        render_safe_html(
            f"""
            <div style="margin-top:0.9rem;margin-bottom:0.55rem;">
                <span style="
                    display:inline-block;
                    padding:0.30rem 0.78rem;
                    border-radius:999px;
                    background:{group_bg};
                    color:{group_fg};
                    font-size:0.94rem;
                    font-weight:950;
                ">
                    {component_html_escape(title_prefix)}{component_html_escape(group)}
                </span>
                <span style="
                    font-size:0.82rem;
                    color:#64748b;
                    margin-left:0.45rem;
                    font-weight:750;
                ">
                    {len(group_df)} onderdelen
                </span>
            </div>
            """
        )

        render_premium_component_grid(group_df, group_col + "_" + group)


def render_status_component_board(card_df):
    # component-status-board-no-second-summary-row-v1
    # Alleen de vier statuskolommen met kaarten tonen.
    # De extra gekleurde samenvattingsrij boven de kaarten is bewust verwijderd.

    if card_df is None or card_df.empty:
        st.info("Geen onderdelen gevonden voor deze selectie.")
        return

    card_df = component_sort_cards(card_df)

    status_order = [
        "Gemonteerd",
        "Gedemonteerd",
        "Op voorraad",
        "Besteld",
    ]

    status_col = "status_berekend"

    if status_col not in card_df.columns:
        st.info("Geen statusinformatie gevonden voor deze onderdelen.")
        return

    status_series = (
        card_df[status_col]
        .astype(str)
        .str.strip()
        .str.lower()
    )

    for label in status_order + ["Overige status"]:
        mask = (status_series == label.lower()) if label != "Overige status" else ~status_series.isin([s.lower() for s in status_order])
        subset = card_df.loc[mask].copy()
        if subset.empty:
            continue
        st.markdown(f"#### {label} ({len(subset)})")
        render_premium_component_grid(subset, "status_" + label)






def render_selected_component_history_panel():
    selection = st.session_state.get("component_history_selected")
    if not selection:
        return
    component_id = str(selection.get("component_id", "") or "").strip()
    title = str(selection.get("title", "") or "").strip()
    label = str(selection.get("label", "") or "").strip()
    onderdeel = str(selection.get("onderdeel", "") or "").strip()
    def esc(value):
        value = str(value or "")
        return (
            value.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )
    def html(block):
        if hasattr(st, "html"):
            st.html(block)
        else:
            render_safe_html(block)
    def blank(value):
        if value is None:
            return True
        try:
            if pd.isna(value):
                return True
        except Exception:
            pass
        value = str(value).strip()
        return value == "" or value.lower() in {"nan", "none", "nat", "-"}
    def date_text(value):
        if blank(value):
            return "-"
        parsed = pd.to_datetime(value, errors="coerce")
        if pd.notna(parsed):
            return parsed.strftime("%d-%m-%Y")
        return str(value).strip()
    def km_text(value):
        if blank(value):
            return "-"
        parsed = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
        if pd.notna(parsed):
            return f"{float(parsed):,.1f} km".replace(",", "X").replace(".", ",").replace("X", ".")
        return str(value).strip()
    html(
        f"""
        <div style="
            margin:0.8rem 0 0.6rem 0;
            padding:0.9rem 1rem;
            border-radius:1.2rem;
            background:linear-gradient(135deg,#f8fafc,#eef2ff);
            border:1px solid #e2e8f0;
        ">
            <div style="font-size:0.84rem;color:#64748b;font-weight:900;text-transform:uppercase;letter-spacing:0.04em;">
                Onderhoudsgeschiedenis
            </div>
            <div style="font-size:1.25rem;font-weight:950;color:#111827;margin-top:0.15rem;">
                {esc(title or label or component_id or "Geselecteerd onderdeel")}
            </div>
            <div style="font-size:0.82rem;color:#64748b;margin-top:0.10rem;">
                {esc(component_id)}
            </div>
        </div>
        """
    )
    close_col, _ = st.columns([1, 5])
    with close_col:
        if st.button(
            "Sluiten",
            key="component_history_close",
            width="stretch",
            type="secondary",
        ):
            st.session_state.pop("component_history_selected", None)
            st.rerun()
    try:
        df = load_maintenance_input_sheet("onderhoud_logboek")
        df = apply_global_maintenance_fiets_filter(df)
    except Exception as e:
        st.warning(f"Onderhoudslogboek kon niet worden geladen: {e}")
        return
    if df is None or df.empty:
        st.info("Geen onderhoudslogboek gevonden.")
        return
    out = df.copy()
    for col in [
        "actie",
        "fiets",
        "onderdeel",
        "component_id",
        "datum",
        "kmstand",
        "berekende_datum",
        "berekende_kmstand",
        "rit",
        "moment_type",
        "notities",
    ]:
        if col not in out.columns:
            out[col] = ""
    mask = pd.Series(False, index=out.index)
    # Strikt matchen: eerst component_id, ook als die tussen haakjes in onderdeel staat.
    if component_id:
        component_norm = component_id.lower()
        for col in ["component_id", "onderdeel"]:
            values = out[col].fillna("").astype(str).str.strip()
            mask = mask | values.str.lower().eq(component_norm)
            mask = mask | values.str.lower().str.contains(
                "(" + component_norm + ")",
                regex=False,
                na=False,
            )
    # Alleen als component_id niets vindt: exact op onderdeel/label/title.
    if not bool(mask.any()):
        candidates = [
            str(value or "").strip().lower()
            for value in [onderdeel, label, title]
            if str(value or "").strip()
        ]
        for candidate in candidates:
            if len(candidate) < 4:
                continue
            values = out["onderdeel"].fillna("").astype(str).str.strip().str.lower()
            mask = mask | values.eq(candidate)
    out = out[mask].copy()
    if out.empty:
        st.info("Geen onderhoudsgeschiedenis gevonden voor dit onderdeel.")
        return
    out["_datum_effectief"] = out["datum"]
    if "berekende_datum" in out.columns:
        empty_date = out["_datum_effectief"].apply(blank)
        out.loc[empty_date, "_datum_effectief"] = out.loc[empty_date, "berekende_datum"]
    out["_km_effectief"] = out["kmstand"]
    if "berekende_kmstand" in out.columns:
        empty_km = out["_km_effectief"].apply(blank)
        out.loc[empty_km, "_km_effectief"] = out.loc[empty_km, "berekende_kmstand"]
    out["_datum_sort"] = pd.to_datetime(out["_datum_effectief"], errors="coerce")
    out["_row_number"] = out.index + 2
    out = out.sort_values(
        ["_datum_sort", "_row_number"],
        ascending=[False, False],
        kind="stable",
    )
    st.caption(f"{len(out)} acties gevonden")
    for _, row in out.iterrows():
        actie = str(row.get("actie", "") or "Actie").strip()
        actie_l = actie.lower()
        if any(word in actie_l for word in ["install", "monteer", "monteren"]):
            icon = "🔧"
            bg = "#dcfce7"
            fg = "#166534"
            border = "#86efac"
            label_text = "Montage"
        elif any(word in actie_l for word in ["demon", "gedemonteerd"]):
            icon = "🛠️"
            bg = "#ffedd5"
            fg = "#9a3412"
            border = "#fdba74"
            label_text = "Demontage"
        elif any(word in actie_l for word in ["schoon", "wax", "smeer"]):
            icon = "✨"
            bg = "#fef9c3"
            fg = "#a16207"
            border = "#fde68a"
            label_text = "Verzorging"
        elif any(word in actie_l for word in ["bestel"]):
            icon = "📦"
            bg = "#f3e8ff"
            fg = "#7e22ce"
            border = "#d8b4fe"
            label_text = "Bestelling"
        else:
            icon = "📋"
            bg = "#f1f5f9"
            fg = "#475569"
            border = "#cbd5e1"
            label_text = "Actie"
        datum = date_text(row.get("_datum_effectief"))
        km = km_text(row.get("_km_effectief"))
        fiets = str(row.get("_fiets_visueel", row.get("fiets", "")) or "-").strip()
        onderdeel_text = str(row.get("onderdeel", "") or "-").strip()
        moment = str(row.get("moment_type", "") or "").strip()
        rit = str(row.get("rit", "") or "").strip()
        notities = str(row.get("notities", "") or "").strip()
        subline_parts = []
        if moment and moment.lower() != "nan":
            subline_parts.append(moment)
        if rit and rit.lower() != "nan":
            subline_parts.append(rit)
        subline = " · ".join(subline_parts) if subline_parts else "Geen extra momentdetails"
        note_html = ""
        if notities and notities.lower() != "nan":
            note_html = f"""
            <div style="
                margin-top:0.55rem;
                padding:0.45rem 0.55rem;
                background:rgba(255,255,255,0.72);
                border-radius:0.75rem;
                font-size:0.84rem;
                color:#475569;
            ">
                {esc(notities)}
            </div>
            """
        html(
            f"""
            <div style="
                max-width:980px;
                border:1px solid {border};
                background:linear-gradient(135deg,{bg},#ffffff);
                color:{fg};
                border-radius:1.25rem;
                padding:0.85rem 0.95rem;
                margin:0.65rem 0;
                box-shadow:0 8px 24px rgba(15,23,42,0.08);
            ">
                <div style="display:grid;grid-template-columns:72px 1fr 128px 128px;gap:0.85rem;align-items:center;">
                    <div style="
                        width:58px;
                        height:58px;
                        border-radius:1.1rem;
                        display:flex;
                        align-items:center;
                        justify-content:center;
                        background:{fg};
                        color:#ffffff;
                        font-size:1.9rem;
                        box-shadow:0 8px 18px rgba(15,23,42,0.16);
                    ">
                        {esc(icon)}
                    </div>
                    <div>
                        <div style="font-size:0.74rem;font-weight:950;text-transform:uppercase;letter-spacing:0.04em;color:{fg};">
                            {esc(label_text)}
                        </div>
                        <div style="font-size:1.08rem;font-weight:950;color:#111827;margin-top:0.16rem;line-height:1.15;">
                            {esc(actie)}
                        </div>
                        <div style="font-size:0.88rem;font-weight:850;color:#334155;margin-top:0.20rem;line-height:1.20;">
                            {esc(onderdeel_text)}
                        </div>
                        <div style="font-size:0.76rem;color:#64748b;margin-top:0.22rem;line-height:1.25;">
                            {esc(fiets)} · {esc(subline)}
                        </div>
                        {note_html}
                    </div>
                    <div style="
                        background:#ffffff;
                        border:1px solid {border};
                        border-radius:1rem;
                        padding:0.55rem 0.60rem;
                        text-align:center;
                        min-height:76px;
                    ">
                        <div style="font-size:1.45rem;line-height:1;">📅</div>
                        <div style="font-size:0.72rem;color:#64748b;font-weight:900;text-transform:uppercase;margin-top:0.18rem;">
                            Datum
                        </div>
                        <div style="font-size:1.10rem;color:#111827;font-weight:950;line-height:1.10;margin-top:0.13rem;">
                            {esc(datum)}
                        </div>
                    </div>
                    <div style="
                        background:#ffffff;
                        border:1px solid {border};
                        border-radius:1rem;
                        padding:0.55rem 0.60rem;
                        text-align:center;
                        min-height:76px;
                    ">
                        <div style="font-size:1.45rem;line-height:1;">🚴</div>
                        <div style="font-size:0.72rem;color:#64748b;font-weight:900;text-transform:uppercase;margin-top:0.18rem;">
                            Km
                        </div>
                        <div style="font-size:1.10rem;color:#111827;font-weight:950;line-height:1.10;margin-top:0.13rem;">
                            {esc(km)}
                        </div>
                    </div>
                </div>
            </div>
            """
        )
def render_component_card_grid(filtered, group_mode=None):
    if filtered is None or filtered.empty:
        return
    if not group_mode:
        group_mode = st.session_state.get(
            "component_usage_summary_mode",
            "Status",
        )
    render_selected_component_history_panel()
    card_df = filtered.copy()
    for col in [
        "status_berekend",
        "soort_onderdeel",
        "rotatiegroep",
        "weergavenaam",
    ]:
        if col not in card_df.columns:
            card_df[col] = ""
    if group_mode == "Status":
        render_status_component_board(card_df)
    elif group_mode == "Onderdeelsoort":
        render_grouped_component_cards(
            card_df,
            "soort_onderdeel",
        )
    else:
        render_grouped_component_cards(
            card_df,
            "rotatiegroep",
            title_prefix="Groep ",
        )
@st.cache_data
def load_chain_condition_segments_cached(cache_key):
    path_string, _, _ = cache_key
    path = Path(path_string)
    if not path.exists():
        return pd.DataFrame()
    try:
        segments = pd.read_excel(
            path,
            sheet_name="ketting_conditie_segmenten",
        )
    except Exception:
        return pd.DataFrame()
    return segments
def load_chain_condition_segments():
    return load_chain_condition_segments_cached(file_cache_key(MAINTENANCE_FILE))
def choice_id_from_label(value):
    text = str(value).strip()
    if not text:
        return ""
    if text.endswith(")") and "(" in text:
        return text.rsplit("(", 1)[1].replace(")", "").strip()
    return text
GREEK_ROTATION_ORDER = [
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
GREEK_ROTATION_SORT = {
    value: index
    for index, value in enumerate(GREEK_ROTATION_ORDER, start=1)
}
def rotatiegroep_sort_key(value):
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return 9999
    # Bijvoorbeeld: "Beta (ROQA)" -> "beta"
    group_name = text.split("(", 1)[0].strip().lower()
    return GREEK_ROTATION_SORT.get(group_name, 5000)
@st.cache_data
def load_maintenance_form_options_cached(cache_key):
    path_string, _, _ = cache_key
    path = Path(path_string)
    options = {
        "acties": [],
        "moment_types": [],
        "fietsen": [],
        "onderdelen": [],
        "kettingen": [],
        "ritten": [],
        "slijtage_values": ["0.00", "0.50", "0.75"],
        "meetmethodes": [],
        "component_fiets_id_by_choice": {},
        "chain_fiets_id_by_choice": {},
        "component_types": [],
        "component_statuses": [],
        "component_brands": [],
        "speed_counts": [],
        "cassette_ranges": [],
        "kettingnummers": [],
        "aantal_schakels_values": [],
        "aantal_tanden_values": [],
        "component_reeksen": [
            "",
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
        ],
        "chainring_reeksen": [
            "",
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
        ],
    }
    if not path.exists():
        return options
    try:
        valid_values = pd.read_excel(
            path,
            sheet_name="valid_values",
        )
        if {"category", "value"}.issubset(valid_values.columns):
            options["acties"] = (
                valid_values.loc[
                    valid_values["category"].astype(str).eq("onderhoud_actie"),
                    "value",
                ]
                .dropna()
                .astype(str)
                .str.strip()
                .tolist()
            )
            options["moment_types"] = (
                valid_values.loc[
                    valid_values["category"].astype(str).eq("onderhoud_moment_type"),
                    "value",
                ]
                .dropna()
                .astype(str)
                .str.strip()
                .tolist()
            )
            options["meetmethodes"] = (
                valid_values.loc[
                    valid_values["category"]
                    .astype(str)
                    .eq("ketting_slijtage_meetmethode"),
                    "value",
                ]
                .dropna()
                .astype(str)
                .str.strip()
                .tolist()
            )
            def values_for_category(category):
                values = (
                    valid_values.loc[
                        valid_values["category"].astype(str).eq(category),
                        "value",
                    ]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .loc[lambda items: items.ne("")]
                    .tolist()
                )
                return list(dict.fromkeys(values))
            options["component_types"] = values_for_category("soort_onderdeel")
            options["component_statuses"] = values_for_category("component_status")
            options["component_brands"] = values_for_category("component_brand")
            options["speed_counts"] = values_for_category("speed_count")
            options["cassette_ranges"] = values_for_category("cassette_range")
            options["kettingnummers"] = values_for_category("kettingnummer")
            options["aantal_schakels_values"] = values_for_category("aantal_schakels")
            options["aantal_tanden_values"] = values_for_category("aantal_tanden")
    except Exception:
        pass
    fallback_acties = [
        "Bestellen",
        "Aanschaffen",
        "Installeren",
        "Demonteren",
        "Vervangen",
        "Schoonmaken",
        "Waxen",
        "Smeren",
        "Inspecteren",
        "Repareren",
        "Afstellen",
        "Beurt fietsenmaker",
        "Definitief uit gebruik",
    ]
    fallback_moment_types = [
        "Datum",
        "Km-stand",
        "Voor rit",
        "Na rit",
        "Onbekend",
    ]
    if not options["acties"]:
        options["acties"] = fallback_acties
    if not options["moment_types"]:
        options["moment_types"] = fallback_moment_types
    if not options["meetmethodes"]:
        options["meetmethodes"] = [
            "Kettingchecker",
            "Digitale meter",
            "Schuifmaat",
            "Anders",
        ]
    if not options["component_types"]:
        options["component_types"] = [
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
        ]
    if not options["component_statuses"]:
        options["component_statuses"] = [
            "Besteld",
            "Op voorraad",
            "Gemonteerd",
            "Gedemonteerd",
            "Definitief uit gebruik",
            "Onbekend",
        ]
    if not options["component_brands"]:
        options["component_brands"] = [
            "Shimano",
            "SRAM",
            "Campagnolo",
            "KMC",
            "Wippermann Connex",
            "YBN",
            "SunRace",
            "Microshift",
        ]
    sheet_config = {
        "fiets_keuzes": ("fiets_keuze", "fietsen"),
        "onderdeel_keuzes": ("onderdeel_keuze", "onderdelen"),
        "rit_keuzes": ("rit_keuze", "ritten"),
    }
    for sheet_name, (column_name, option_key) in sheet_config.items():
        try:
            df = pd.read_excel(
                path,
                sheet_name=sheet_name,
            )
            if column_name in df.columns:
                options[option_key] = (
                    df[column_name]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .loc[lambda values: values.ne("")]
                    .tolist()
                )
        except Exception:
            pass
    # Robuuste fallback: bouw fiets-keuzes direct uit bikes.
    # Dit voorkomt afhankelijkheid van gecachete Excel-formules in fiets_keuzes.
    try:
        bikes = pd.read_excel(
            path,
            sheet_name="bikes",
        )
        for col in ["volledige_naam", "id", "roepnaam"]:
            if col not in bikes.columns:
                bikes[col] = ""
        bikes["volledige_naam"] = (
            bikes["volledige_naam"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        bikes["id"] = (
            bikes["id"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        bikes["roepnaam"] = (
            bikes["roepnaam"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        bike_name = bikes["roepnaam"].where(
            bikes["roepnaam"].ne(""),
            bikes["volledige_naam"],
        )
        bike_options = (
            bike_name.str.upper()
            + " ("
            + bikes["id"]
            + ")"
        )
        bike_options = bike_options[
            bike_name.ne("")
            & bikes["id"].ne("")
        ].tolist()
        if bike_options:
            options["fietsen"] = bike_options
    except Exception:
        pass
    # Voorkeursbron voor onderdelen en kettingen:
    # component_usage bevat de genormaliseerde weergavenaam uit 10_update_component_usage.py.
    # Daardoor tonen dropdowns dezelfde nette namen als de onderhoudstabellen.
    try:
        component_usage = pd.read_excel(
            path,
            sheet_name="component_usage",
        )
        for col in [
            "component_id",
            "weergavenaam",
            "onderdeel",
            "soort_onderdeel",
            "fiets_component",
        ]:
            if col not in component_usage.columns:
                component_usage[col] = ""
            component_usage[col] = (
                component_usage[col]
                .fillna("")
                .astype(str)
                .str.strip()
            )
        valid_usage = component_usage[
            component_usage["component_id"].ne("")
        ].copy()
        def component_usage_choice_label(row):
            component_id = str(row.get("component_id", "")).strip()
            weergavenaam = str(row.get("weergavenaam", "")).strip()
            onderdeel = str(row.get("onderdeel", "")).strip()
            label = weergavenaam or onderdeel or "Onderdeel"
            return f"{label} ({component_id})"
        valid_usage["choice_label"] = valid_usage.apply(
            component_usage_choice_label,
            axis=1,
        )
        valid_usage["fiets_id"] = valid_usage["fiets_component"].apply(
            choice_id_from_label
        )
        component_options = (
            valid_usage["choice_label"]
            .dropna()
            .astype(str)
            .str.strip()
            .loc[lambda values: values.ne("")]
            .tolist()
        )
        if component_options:
            options["onderdelen"] = component_options
            options["component_fiets_id_by_choice"] = dict(
                zip(
                    valid_usage["choice_label"].astype(str),
                    valid_usage["fiets_id"].astype(str),
                )
            )
        chain_usage = valid_usage[
            valid_usage["soort_onderdeel"].eq("Ketting")
        ].copy()
        chain_options = (
            chain_usage["choice_label"]
            .dropna()
            .astype(str)
            .str.strip()
            .loc[lambda values: values.ne("")]
            .tolist()
        )
        if chain_options:
            options["kettingen"] = chain_options
            options["chain_fiets_id_by_choice"] = dict(
                zip(
                    chain_usage["choice_label"].astype(str),
                    chain_usage["fiets_id"].astype(str),
                )
            )
    except Exception:
        pass
    # Fallback-bron voor onderdelen en kettingen:
    # direct uit components, niet uit onderdeel_keuzes-formules.
    # Alleen id is verplicht; naam kan leeg zijn als Excel-formulecache ontbreekt.
    try:
        components = pd.read_excel(
            path,
            sheet_name="components",
        )
        for col in [
            "fiets",
            "soort_onderdeel",
            "onderdeel_reeks",
            "naam",
            "id",
            "cassette_range",
            "kettingnummer",
            "aantal_schakels",
            "aantal_tanden",
            "merk",
            "model",
        ]:
            if col not in components.columns:
                components[col] = ""
            components[col] = (
                components[col]
                .fillna("")
                .astype(str)
                .str.strip()
            )
        def clean_component_number(value):
            text = str(value).strip()
            if not text:
                return ""
            try:
                number = float(text)
            except ValueError:
                return text
            if number.is_integer():
                return str(int(number))
            return str(number)
        def component_choice_label(row):
            component_id = str(row.get("id", "")).strip()
            naam = str(row.get("naam", "")).strip()
            if naam and not naam.startswith("="):
                return f"{naam} ({component_id})"
            soort = str(row.get("soort_onderdeel", "")).strip()
            reeks = str(row.get("onderdeel_reeks", "")).strip()
            fiets = str(row.get("fiets", "")).strip()
            cassette_range = str(row.get("cassette_range", "")).strip()
            kettingnummer = clean_component_number(row.get("kettingnummer", ""))
            aantal_schakels = clean_component_number(row.get("aantal_schakels", ""))
            aantal_tanden = clean_component_number(row.get("aantal_tanden", ""))
            label_parts = []
            if fiets:
                label_parts.append(fiets.split("(", 1)[0].strip())
            if soort:
                label_parts.append(soort)
            if reeks:
                label_parts.append(reeks)
            spec_parts = []
            if soort == "Cassette" and cassette_range:
                spec_parts.append(cassette_range.replace("–", "-"))
            elif soort == "Ketting":
                if kettingnummer:
                    spec_parts.append(kettingnummer)
                if aantal_schakels:
                    spec_parts.append(f"{aantal_schakels}L")
            elif soort in {"Groot kettingblad", "Klein kettingblad"}:
                if aantal_tanden:
                    spec_parts.append(f"{aantal_tanden}T")
            label = " ".join(part for part in label_parts if part)
            if spec_parts:
                label = f"{label} ({' - '.join(spec_parts)})"
            if not label:
                label = "Onderdeel"
            return f"{label} ({component_id})"
        valid_components = components[
            components["id"].ne("")
        ].copy()
        valid_components["choice_label"] = valid_components.apply(
            component_choice_label,
            axis=1,
        )
        valid_components["fiets_id"] = valid_components["fiets"].apply(
            choice_id_from_label
        )
        component_options = (
            valid_components["choice_label"]
            .dropna()
            .astype(str)
            .str.strip()
            .loc[lambda values: values.ne("")]
            .tolist()
        )
        if not options["component_fiets_id_by_choice"]:
            options["component_fiets_id_by_choice"] = dict(
                zip(
                    valid_components["choice_label"].astype(str),
                    valid_components["fiets_id"].astype(str),
                )
            )
        if component_options and not options["onderdelen"]:
            options["onderdelen"] = component_options
        chain_components = valid_components[
            valid_components["soort_onderdeel"].eq("Ketting")
        ].copy()
        chain_options = (
            chain_components["choice_label"]
            .dropna()
            .astype(str)
            .str.strip()
            .loc[lambda values: values.ne("")]
            .tolist()
        )
        if not options["chain_fiets_id_by_choice"]:
            options["chain_fiets_id_by_choice"] = dict(
                zip(
                    chain_components["choice_label"].astype(str),
                    chain_components["fiets_id"].astype(str),
                )
            )
        if chain_options and not options["kettingen"]:
            options["kettingen"] = chain_options
    except Exception:
        pass
    options["ritten"] = filter_ride_choice_options_to_existing_fits(
        options.get("ritten", [])
    )
    if not options["kettingen"]:
        options["kettingen"] = options["onderdelen"]
    return options
def load_maintenance_form_options():
    return load_maintenance_form_options_cached(file_cache_key(MAINTENANCE_FILE))
@st.cache_data
def load_maintenance_input_sheet_cached(cache_key, sheet_name):
    path_string, _, _ = cache_key
    path = Path(path_string)
    if not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_excel(
            path,
            sheet_name=sheet_name,
        )
    except Exception:
        return pd.DataFrame()
def load_maintenance_input_sheet(sheet_name):
    return load_maintenance_input_sheet_cached(
        file_cache_key(MAINTENANCE_FILE),
        sheet_name,
    )
def prepare_recent_input_rows(df, input_columns, max_rows=10):
    if df is None or df.empty:
        return pd.DataFrame()
    out = df.copy()
    out["_rij"] = out.index + 2
    for col in input_columns:
        if col not in out.columns:
            out[col] = ""
    has_input = pd.Series(False, index=out.index)
    for col in input_columns:
        has_input = has_input | (
            out[col]
            .fillna("")
            .astype(str)
            .str.strip()
            .ne("")
        )
    out = out[has_input].copy()
    if out.empty:
        return out
    return (
        out.sort_values("_rij", ascending=False)
        .head(max_rows)
        .reset_index(drop=True)
    )
def excel_cell_has_real_value(cell):
    value = cell.value
    if value is None:
        return False
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return False
        if stripped.startswith("="):
            return False
    return True
def find_first_empty_maintenance_log_row(ws):
    input_columns = {
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "notities",
    }
    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }
    input_col_indexes = [
        header_to_col[column_name]
        for column_name in input_columns
        if column_name in header_to_col
    ]
    for row_idx in range(2, max(ws.max_row + 2, 502)):
        row_has_input = any(
            excel_cell_has_real_value(ws.cell(row=row_idx, column=col_idx))
            for col_idx in input_col_indexes
        )
        if not row_has_input:
            return row_idx
    return ws.max_row + 1
def generate_maintenance_action_id(existing_ids):
    alphabet = string.ascii_uppercase + string.digits
    while True:
        suffix = "".join(secrets.choice(alphabet) for _ in range(6))
        action_id = f"OH-{suffix}"
        if action_id not in existing_ids:
            return action_id
def append_maintenance_log_row(
    actie,
    fiets,
    onderdeel,
    moment_type,
    datum,
    rit,
    kmstand,
    notities,
):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["onderhoud_logboek"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "actie_id" not in header_to_col:
            raise ValueError("Kolom actie_id ontbreekt in onderhoud_logboek.")
        existing_ids = set()
        actie_id_col = header_to_col["actie_id"]
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=actie_id_col).value
            if value is not None and str(value).strip():
                existing_ids.add(str(value).strip())
        row_idx = find_first_empty_maintenance_log_row(ws)
        actie_id = generate_maintenance_action_id(existing_ids)
        values = {
            "actie_id": actie_id,
            "actie": actie,
            "fiets": fiets,
            "onderdeel": onderdeel,
            "moment_type": moment_type,
            "datum": datum,
            "rit": rit,
            "kmstand": kmstand,
            "berekende_datum": None,
            "berekende_rit": None,
            "berekende_kmstand": None,
            "controle": None,
            "notities": notities,
        }
        for column_name, value in values.items():
            if column_name not in header_to_col:
                continue
            ws.cell(
                row=row_idx,
                column=header_to_col[column_name],
            ).value = value
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return actie_id
def maintenance_action_choices():
    df = load_maintenance_input_sheet("onderhoud_logboek")
    df = apply_global_maintenance_fiets_filter(df)
    if df is None or df.empty:
        return []
    for col in [
        "actie_id",
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
    ]:
        if col not in df.columns:
            df[col] = ""
    out = df.copy()
    out["_rij"] = out.index + 2
    out["actie_id"] = (
        out["actie_id"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    out = out[out["actie_id"].ne("")].copy()
    if out.empty:
        return []
    out = out.sort_values("_rij", ascending=False)
    choices = []
    for row in out.to_dict("records"):
        actie_id = str(row.get("actie_id", "")).strip()
        actie = str(row.get("actie", "")).strip()
        fiets = str(row.get("fiets", "")).strip()
        onderdeel = str(row.get("onderdeel", "")).strip()
        moment_type = str(row.get("moment_type", "")).strip()
        datum_value = pd.to_datetime(
            row.get("datum"),
            errors="coerce",
        )
        if pd.notna(datum_value):
            moment_label = datum_value.strftime("%d-%m-%Y")
        else:
            rit = str(row.get("rit", "")).strip()
            kmstand = str(row.get("kmstand", "")).strip()
            if rit:
                moment_label = rit
            elif kmstand:
                moment_label = f"{kmstand} km"
            else:
                moment_label = moment_type or "moment onbekend"
        label_parts = [
            f"rij {row['_rij']}",
            actie or "Actie",
            onderdeel or fiets,
            moment_label,
        ]
        label = " | ".join(
            part for part in label_parts
            if str(part).strip()
        )
        choices.append(f"{label} ({actie_id})")
    return choices
def maintenance_action_choice_by_id(actie_id):
    actie_id = str(actie_id).strip()
    if not actie_id:
        return ""
    for choice in maintenance_action_choices():
        if choice_id_from_label(choice) == actie_id:
            return choice
    return ""
def get_maintenance_action_row_for_edit(action_choice):
    actie_id = choice_id_from_label(action_choice)
    if not actie_id:
        return None
    wb = load_workbook(MAINTENANCE_FILE, data_only=False)
    try:
        ws = wb["onderhoud_logboek"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "actie_id" not in header_to_col:
            return None
        id_col = header_to_col["actie_id"]
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() != actie_id:
                continue
            row_data = {
                "_row_idx": row_idx,
                "_actie_id": actie_id,
            }
            for column_name in [
                "actie",
                "fiets",
                "onderdeel",
                "moment_type",
                "datum",
                "rit",
                "kmstand",
                "notities",
            ]:
                col_idx = header_to_col.get(column_name)
                if col_idx is None:
                    row_data[column_name] = ""
                    continue
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if cell_value is None:
                    row_data[column_name] = ""
                elif isinstance(cell_value, str) and cell_value.startswith("="):
                    row_data[column_name] = ""
                else:
                    row_data[column_name] = cell_value
            return row_data
    finally:
        wb.close()
    return None
def update_maintenance_action_row(
    actie_id,
    actie,
    fiets,
    onderdeel,
    moment_type,
    datum,
    rit,
    kmstand,
    notities,
):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["onderhoud_logboek"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "actie_id" not in header_to_col:
            raise ValueError("Kolom actie_id ontbreekt in onderhoud_logboek.")
        id_col = header_to_col["actie_id"]
        target_row = None
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() == actie_id:
                target_row = row_idx
                break
        if target_row is None:
            raise ValueError(f"Onderhoudsactie niet gevonden: {actie_id}")
        values = {
            "actie": actie,
            "fiets": fiets,
            "onderdeel": onderdeel,
            "moment_type": moment_type,
            "datum": datum,
            "rit": rit,
            "kmstand": kmstand,
            "berekende_datum": None,
            "berekende_rit": None,
            "berekende_kmstand": None,
            "controle": None,
            "notities": notities,
        }
        for column_name, value in values.items():
            col_idx = header_to_col.get(column_name)
            if col_idx is None:
                continue
            ws.cell(row=target_row, column=col_idx).value = value
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return target_row
def clear_maintenance_action_row_by_id(actie_id):
    actie_id = str(actie_id).strip()
    if not actie_id:
        return None, "Geen onderhoudsactie geselecteerd."
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["onderhoud_logboek"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "actie_id" not in header_to_col:
            raise ValueError("Kolom actie_id ontbreekt in onderhoud_logboek.")
        id_col = header_to_col["actie_id"]
        target_row = None
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() == actie_id:
                target_row = row_idx
                break
        if target_row is None:
            return None, f"Onderhoudsactie niet gevonden: {actie_id}"
        summary = get_row_summary(
            ws,
            target_row,
            preferred_columns=[
                "actie_id",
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
        clear_workbook_row(ws, target_row)
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return target_row, summary
def find_first_empty_chain_wear_row(ws):
    input_columns = {
        "fiets",
        "ketting",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "slijtage_percentage",
        "meetmethode",
        "notities",
    }
    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }
    input_col_indexes = [
        header_to_col[column_name]
        for column_name in input_columns
        if column_name in header_to_col
    ]
    for row_idx in range(2, max(ws.max_row + 2, 502)):
        row_has_input = any(
            excel_cell_has_real_value(ws.cell(row=row_idx, column=col_idx))
            for col_idx in input_col_indexes
        )
        if not row_has_input:
            return row_idx
    return ws.max_row + 1
def generate_chain_wear_measurement_id(existing_ids):
    alphabet = string.ascii_uppercase + string.digits
    while True:
        suffix = "".join(secrets.choice(alphabet) for _ in range(6))
        measurement_id = f"KS-{suffix}"
        if measurement_id not in existing_ids:
            return measurement_id
def append_chain_wear_measurement_row(
    fiets,
    ketting,
    moment_type,
    datum,
    rit,
    kmstand,
    slijtage_percentage,
    meetmethode,
    notities,
):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["ketting_slijtage_metingen"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "meting_id" not in header_to_col:
            raise ValueError("Kolom meting_id ontbreekt in ketting_slijtage_metingen.")
        existing_ids = set()
        meting_id_col = header_to_col["meting_id"]
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=meting_id_col).value
            if value is not None and str(value).strip():
                existing_ids.add(str(value).strip())
        row_idx = find_first_empty_chain_wear_row(ws)
        meting_id = generate_chain_wear_measurement_id(existing_ids)
        values = {
            "meting_id": meting_id,
            "fiets": fiets,
            "ketting": ketting,
            "moment_type": moment_type,
            "datum": datum,
            "rit": rit,
            "kmstand": kmstand,
            "berekende_datum": None,
            "berekende_rit": None,
            "berekende_kmstand": None,
            "slijtage_percentage": float(slijtage_percentage),
            "meetmethode": meetmethode,
            "controle": None,
            "notities": notities,
        }
        for column_name, value in values.items():
            if column_name not in header_to_col:
                continue
            ws.cell(
                row=row_idx,
                column=header_to_col[column_name],
            ).value = value
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return meting_id
def format_chain_wear_label(value):
    text = str(value).strip()
    if text in {"0", "0.0", "0.00"}:
        return "< 0,50% rek"
    if text in {"0.5", "0.50"}:
        return "0,50% rek"
    if text in {"0.75", "0.750"}:
        return "0,75% rek"
    return text
def chain_wear_measurement_choices():
    df = load_maintenance_input_sheet("ketting_slijtage_metingen")
    df = apply_global_maintenance_fiets_filter(df)
    if df is None or df.empty:
        return []
    for col in [
        "meting_id",
        "fiets",
        "ketting",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "slijtage_percentage",
        "meetmethode",
    ]:
        if col not in df.columns:
            df[col] = ""
    out = df.copy()
    out["_rij"] = out.index + 2
    out["meting_id"] = (
        out["meting_id"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    out = out[out["meting_id"].ne("")].copy()
    if out.empty:
        return []
    out = out.sort_values("_rij", ascending=False)
    choices = []
    for row in out.to_dict("records"):
        meting_id = str(row.get("meting_id", "")).strip()
        ketting = str(row.get("ketting", "")).strip()
        fiets = str(row.get("fiets", "")).strip()
        moment_type = str(row.get("moment_type", "")).strip()
        slijtage = format_chain_wear_label(row.get("slijtage_percentage", ""))
        meetmethode = str(row.get("meetmethode", "")).strip()
        datum_value = pd.to_datetime(
            row.get("datum"),
            errors="coerce",
        )
        if pd.notna(datum_value):
            moment_label = datum_value.strftime("%d-%m-%Y")
        else:
            rit = str(row.get("rit", "")).strip()
            kmstand = str(row.get("kmstand", "")).strip()
            if rit:
                moment_label = rit
            elif kmstand:
                moment_label = f"{kmstand} km"
            else:
                moment_label = moment_type or "moment onbekend"
        label_parts = [
            f"rij {row['_rij']}",
            ketting or fiets or "Kettingmeting",
            slijtage,
            meetmethode,
            moment_label,
        ]
        label = " | ".join(
            part for part in label_parts
            if str(part).strip()
        )
        choices.append(f"{label} ({meting_id})")
    return choices
def chain_wear_measurement_choice_by_id(meting_id):
    meting_id = str(meting_id).strip()
    if not meting_id:
        return ""
    for choice in chain_wear_measurement_choices():
        if choice_id_from_label(choice) == meting_id:
            return choice
    return ""
def get_chain_wear_measurement_row_for_edit(measurement_choice):
    meting_id = choice_id_from_label(measurement_choice)
    if not meting_id:
        return None
    wb = load_workbook(MAINTENANCE_FILE, data_only=False)
    try:
        ws = wb["ketting_slijtage_metingen"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "meting_id" not in header_to_col:
            return None
        id_col = header_to_col["meting_id"]
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() != meting_id:
                continue
            row_data = {
                "_row_idx": row_idx,
                "_meting_id": meting_id,
            }
            for column_name in [
                "fiets",
                "ketting",
                "moment_type",
                "datum",
                "rit",
                "kmstand",
                "slijtage_percentage",
                "meetmethode",
                "notities",
            ]:
                col_idx = header_to_col.get(column_name)
                if col_idx is None:
                    row_data[column_name] = ""
                    continue
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if cell_value is None:
                    row_data[column_name] = ""
                elif isinstance(cell_value, str) and cell_value.startswith("="):
                    row_data[column_name] = ""
                else:
                    row_data[column_name] = cell_value
            return row_data
    finally:
        wb.close()
    return None
def update_chain_wear_measurement_row(
    meting_id,
    fiets,
    ketting,
    moment_type,
    datum,
    rit,
    kmstand,
    slijtage_percentage,
    meetmethode,
    notities,
):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["ketting_slijtage_metingen"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "meting_id" not in header_to_col:
            raise ValueError("Kolom meting_id ontbreekt in ketting_slijtage_metingen.")
        id_col = header_to_col["meting_id"]
        target_row = None
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() == meting_id:
                target_row = row_idx
                break
        if target_row is None:
            raise ValueError(f"Kettingmeting niet gevonden: {meting_id}")
        values = {
            "fiets": fiets,
            "ketting": ketting,
            "moment_type": moment_type,
            "datum": datum,
            "rit": rit,
            "kmstand": kmstand,
            "berekende_datum": None,
            "berekende_rit": None,
            "berekende_kmstand": None,
            "slijtage_percentage": float(slijtage_percentage),
            "meetmethode": meetmethode,
            "controle": None,
            "notities": notities,
        }
        for column_name, value in values.items():
            col_idx = header_to_col.get(column_name)
            if col_idx is None:
                continue
            ws.cell(row=target_row, column=col_idx).value = value
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return target_row
def clear_chain_wear_measurement_row_by_id(meting_id):
    meting_id = str(meting_id).strip()
    if not meting_id:
        return None, "Geen kettingmeting geselecteerd."
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["ketting_slijtage_metingen"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "meting_id" not in header_to_col:
            raise ValueError("Kolom meting_id ontbreekt in ketting_slijtage_metingen.")
        id_col = header_to_col["meting_id"]
        target_row = None
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() == meting_id:
                target_row = row_idx
                break
        if target_row is None:
            return None, f"Kettingmeting niet gevonden: {meting_id}"
        summary = get_row_summary(
            ws,
            target_row,
            preferred_columns=[
                "meting_id",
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
        clear_workbook_row(ws, target_row)
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return target_row, summary
def find_first_empty_component_row(ws):
    input_columns = {
        "fiets",
        "soort_onderdeel",
        "onderdeel_reeks",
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
    }
    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }
    input_col_indexes = [
        header_to_col[column_name]
        for column_name in input_columns
        if column_name in header_to_col
    ]
    for row_idx in range(2, max(ws.max_row + 2, 502)):
        row_has_input = any(
            excel_cell_has_real_value(ws.cell(row=row_idx, column=col_idx))
            for col_idx in input_col_indexes
        )
        if not row_has_input:
            return row_idx
    return ws.max_row + 1
def generate_unique_component_id(ws, header_to_col):
    import random
    import string
    id_col = header_to_col.get("id")
    if id_col is None:
        raise ValueError("Kolom id ontbreekt in components.")
    existing_ids = set()
    for row_idx in range(2, ws.max_row + 1):
        value = ws.cell(row=row_idx, column=id_col).value
        if value is None:
            continue
        text = str(value).strip()
        if text:
            existing_ids.add(text)
    for _ in range(1000):
        suffix = "".join(
            random.choice(string.ascii_uppercase + string.digits)
            for _ in range(6)
        )
        candidate = f"ON-{suffix}"
        if candidate not in existing_ids:
            return candidate
    raise RuntimeError("Kon geen unieke component-id genereren.")
def append_component_row(
    fiets,
    soort_onderdeel,
    onderdeel_reeks,
    status,
    merk,
    model,
    aantal_versnellingen,
    cassette_range,
    kettingnummer,
    aantal_schakels,
    aantal_tanden,
    specificatie,
    notities,
):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["components"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        row_idx = find_first_empty_component_row(ws)
        values = {
            "fiets": fiets,
            "soort_onderdeel": soort_onderdeel,
            "onderdeel_reeks": onderdeel_reeks,
            "naam": None,
            "id": generate_unique_component_id(ws, header_to_col),
            "status": status,
            "merk": merk,
            "model": model,
            "aantal_versnellingen": aantal_versnellingen,
            "cassette_range": cassette_range,
            "kettingnummer": kettingnummer,
            "aantal_schakels": aantal_schakels,
            "aantal_tanden": aantal_tanden,
            "specificatie": specificatie,
            "notities": notities,
            "controle": None,
        }
        for column_name, value in values.items():
            if column_name not in header_to_col:
                continue
            ws.cell(
                row=row_idx,
                column=header_to_col[column_name],
            ).value = value
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return row_idx
def component_choice_by_id(component_id):
    component_id = str(component_id).strip()
    if not component_id:
        return ""
    options = load_maintenance_form_options()
    for choice in options.get("onderdelen", []):
        if choice_id_from_label(choice) == component_id:
            return choice
    return ""
def get_component_row_for_edit(component_choice):
    component_id = choice_id_from_label(component_choice)
    if not component_id:
        return None
    wb = load_workbook(MAINTENANCE_FILE, data_only=False)
    try:
        ws = wb["components"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "id" not in header_to_col:
            return None
        id_col = header_to_col["id"]
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() != component_id:
                continue
            row_data = {
                "_row_idx": row_idx,
                "_component_id": component_id,
            }
            for column_name in [
                "fiets",
                "soort_onderdeel",
                "onderdeel_reeks",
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
            ]:
                col_idx = header_to_col.get(column_name)
                if col_idx is None:
                    row_data[column_name] = ""
                    continue
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if cell_value is None:
                    row_data[column_name] = ""
                elif isinstance(cell_value, str) and cell_value.startswith("="):
                    row_data[column_name] = ""
                else:
                    row_data[column_name] = str(cell_value).strip()
            return row_data
    finally:
        wb.close()
    return None
def update_component_row(
    component_id,
    fiets,
    soort_onderdeel,
    onderdeel_reeks,
    status,
    merk,
    model,
    aantal_versnellingen,
    cassette_range,
    kettingnummer,
    aantal_schakels,
    aantal_tanden,
    specificatie,
    notities,
):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["components"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "id" not in header_to_col:
            raise ValueError("Kolom id ontbreekt in components.")
        id_col = header_to_col["id"]
        target_row = None
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() == component_id:
                target_row = row_idx
                break
        if target_row is None:
            raise ValueError(f"Onderdeel niet gevonden: {component_id}")
        values = {
            "fiets": fiets,
            "soort_onderdeel": soort_onderdeel,
            "onderdeel_reeks": onderdeel_reeks,
            "status": status,
            "merk": merk,
            "model": model,
            "aantal_versnellingen": aantal_versnellingen,
            "cassette_range": cassette_range,
            "kettingnummer": kettingnummer,
            "aantal_schakels": aantal_schakels,
            "aantal_tanden": aantal_tanden,
            "specificatie": specificatie,
            "notities": notities,
        }
        for column_name, value in values.items():
            col_idx = header_to_col.get(column_name)
            if col_idx is None:
                continue
            ws.cell(row=target_row, column=col_idx).value = value
        # Naam, merk en aantal_versnellingen kunnen formules zijn.
        # Script 07 zet die daarna opnieuw goed.
        for formula_column in ["naam", "controle"]:
            col_idx = header_to_col.get(formula_column)
            if col_idx is not None:
                ws.cell(row=target_row, column=col_idx).value = None
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return target_row
def component_reference_summary(component_id):
    component_id = str(component_id).strip()
    if not component_id:
        return {
            "maintenance_count": 0,
            "chain_wear_count": 0,
            "total_count": 0,
            "summary": "",
        }
    wb = load_workbook(MAINTENANCE_FILE, data_only=False)
    try:
        maintenance_count = 0
        chain_wear_count = 0
        examples = []
        if "onderhoud_logboek" in wb.sheetnames:
            ws = wb["onderhoud_logboek"]
            header_to_col = {
                cell.value: cell.column
                for cell in ws[1]
                if cell.value
            }
            onderdeel_col = header_to_col.get("onderdeel")
            actie_id_col = header_to_col.get("actie_id")
            if onderdeel_col is not None:
                for row_idx in range(2, ws.max_row + 1):
                    value = ws.cell(row=row_idx, column=onderdeel_col).value
                    if choice_id_from_label(value) != component_id:
                        continue
                    maintenance_count += 1
                    if len(examples) < 5:
                        actie_id = ""
                        if actie_id_col is not None:
                            actie_id = ws.cell(
                                row=row_idx,
                                column=actie_id_col,
                            ).value
                        examples.append(
                            f"onderhoud_logboek rij {row_idx}"
                            + (f" ({actie_id})" if actie_id else "")
                        )
        if "ketting_slijtage_metingen" in wb.sheetnames:
            ws = wb["ketting_slijtage_metingen"]
            header_to_col = {
                cell.value: cell.column
                for cell in ws[1]
                if cell.value
            }
            ketting_col = header_to_col.get("ketting")
            meting_id_col = header_to_col.get("meting_id")
            if ketting_col is not None:
                for row_idx in range(2, ws.max_row + 1):
                    value = ws.cell(row=row_idx, column=ketting_col).value
                    if choice_id_from_label(value) != component_id:
                        continue
                    chain_wear_count += 1
                    if len(examples) < 5:
                        meting_id = ""
                        if meting_id_col is not None:
                            meting_id = ws.cell(
                                row=row_idx,
                                column=meting_id_col,
                            ).value
                        examples.append(
                            f"ketting_slijtage_metingen rij {row_idx}"
                            + (f" ({meting_id})" if meting_id else "")
                        )
    finally:
        wb.close()
    total_count = maintenance_count + chain_wear_count
    summary = (
        f"Dit onderdeel heeft nog historie: "
        f"{maintenance_count} onderhoudsactie(s), "
        f"{chain_wear_count} kettingmeting(en)."
    )
    if examples:
        summary += "\nVoorbeelden:\n- " + "\n- ".join(examples)
    return {
        "maintenance_count": maintenance_count,
        "chain_wear_count": chain_wear_count,
        "total_count": total_count,
        "summary": summary,
    }
def clear_component_row_by_id(component_id):
    component_id = str(component_id).strip()
    if not component_id:
        return None, "Geen onderdeel geselecteerd."
    references = component_reference_summary(component_id)
    if references["total_count"] > 0:
        return None, (
            references["summary"]
            + "\n\nVerwijder of corrigeer eerst deze historie, "
            "of zet het onderdeel op 'Definitief uit gebruik' in plaats van verwijderen."
        )
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["components"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "id" not in header_to_col:
            raise ValueError("Kolom id ontbreekt in components.")
        id_col = header_to_col["id"]
        target_row = None
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=id_col).value
            if value is None:
                continue
            if str(value).strip() == component_id:
                target_row = row_idx
                break
        if target_row is None:
            return None, f"Onderdeel niet gevonden: {component_id}"
        summary = get_row_summary(
            ws,
            target_row,
            preferred_columns=[
                "id",
                "naam",
                "fiets",
                "soort_onderdeel",
                "onderdeel_reeks",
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
            ],
        )
        clear_workbook_row(ws, target_row)
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return target_row, summary
def find_last_input_row(ws, input_columns):
    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }
    input_col_indexes = [
        header_to_col[column_name]
        for column_name in input_columns
        if column_name in header_to_col
    ]
    for row_idx in range(ws.max_row, 1, -1):
        row_has_input = any(
            excel_cell_has_real_value(ws.cell(row=row_idx, column=col_idx))
            for col_idx in input_col_indexes
        )
        if row_has_input:
            return row_idx
    return None
def clear_workbook_row(ws, row_idx):
    for col_idx in range(1, ws.max_column + 1):
        ws.cell(row=row_idx, column=col_idx).value = None
def get_row_summary(ws, row_idx, preferred_columns):
    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }
    def summary_value(value):
        if value is None:
            return ""
        text = str(value).strip()
        if not text:
            return ""
        if text.lower() == "nan":
            return ""
        # Formules niet tonen in de preview.
        # Anders krijg je bij components.naam / merk / aantal_versnellingen
        # enorme Excel-formules te zien.
        if text.startswith("="):
            return ""
        return text
    summary_parts = []
    for column_name in preferred_columns:
        col_idx = header_to_col.get(column_name)
        if col_idx is None:
            continue
        value = summary_value(
            ws.cell(row=row_idx, column=col_idx).value
        )
        if not value:
            continue
        summary_parts.append(f"{column_name}: {value}")
    return " | ".join(summary_parts)
def get_last_input_row_preview(sheet_name, input_columns, preferred_columns):
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb[sheet_name]
        row_idx = find_last_input_row(
            ws,
            input_columns=input_columns,
        )
        if row_idx is None:
            return None, ""
        summary = get_row_summary(
            ws,
            row_idx,
            preferred_columns=preferred_columns,
        )
        return row_idx, summary
    finally:
        wb.close()
def preview_last_maintenance_log_row():
    return get_last_input_row_preview(
        sheet_name="onderhoud_logboek",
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
        preferred_columns=[
            "actie_id",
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
def preview_last_chain_wear_measurement_row():
    return get_last_input_row_preview(
        sheet_name="ketting_slijtage_metingen",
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
        preferred_columns=[
            "meting_id",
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
def preview_last_component_row():
    return get_last_input_row_preview(
        sheet_name="components",
        input_columns=[
            "fiets",
            "soort_onderdeel",
            "onderdeel_reeks",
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
        ],
        preferred_columns=[
            "id",
            "naam",
            "fiets",
            "soort_onderdeel",
            "onderdeel_reeks",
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
        ],
    )
def clear_last_maintenance_log_row():
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["onderhoud_logboek"]
        row_idx = find_last_input_row(
            ws,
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
        if row_idx is None:
            return None, "Geen onderhoudsactie gevonden om te verwijderen."
        summary = get_row_summary(
            ws,
            row_idx,
            preferred_columns=[
                "actie_id",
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
        clear_workbook_row(ws, row_idx)
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return row_idx, summary
def clear_last_chain_wear_measurement_row():
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["ketting_slijtage_metingen"]
        row_idx = find_last_input_row(
            ws,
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
        if row_idx is None:
            return None, "Geen kettingmeting gevonden om te verwijderen."
        summary = get_row_summary(
            ws,
            row_idx,
            preferred_columns=[
                "meting_id",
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
        clear_workbook_row(ws, row_idx)
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return row_idx, summary
def clear_last_component_row():
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        ws = wb["components"]
        row_idx = find_last_input_row(
            ws,
            input_columns=[
                "fiets",
                "soort_onderdeel",
                "onderdeel_reeks",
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
            ],
        )
        if row_idx is None:
            return None, "Geen onderdeel gevonden om te verwijderen."
        summary = get_row_summary(
            ws,
            row_idx,
            preferred_columns=[
                "id",
                "naam",
                "fiets",
                "soort_onderdeel",
                "onderdeel_reeks",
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
            ],
        )
        clear_workbook_row(ws, row_idx)
        wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return row_idx, summary
def run_maintenance_usage_update():
    script_path = SCRIPT_DIR / "10_update_component_usage.py"
    if not script_path.exists():
        raise FileNotFoundError(f"Script niet gevonden: {script_path}")
    result = subprocess.run(
        [sys.executable, str(script_path)],
        cwd=str(PROJECT_DIR),
        capture_output=True,
        text=True,
    )
    log_parts = []
    if result.stdout:
        log_parts.append(result.stdout)
    if result.stderr:
        log_parts.append(result.stderr)
    if result.returncode != 0:
        raise RuntimeError(
            f"{script_path.name} is mislukt met exitcode {result.returncode}\n"
            + "\n".join(log_parts)
        )
    st.cache_data.clear()
    return "\n".join(log_parts)
def run_maintenance_workbook_full_update():
    script_paths = [
        SCRIPT_DIR / "07_create_maintenance_workbook_v3E.py",
        SCRIPT_DIR / "10_update_component_usage.py",
    ]
    log_parts = []
    for script_path in script_paths:
        if not script_path.exists():
            raise FileNotFoundError(f"Script niet gevonden: {script_path}")
        result = subprocess.run(
            [sys.executable, str(script_path)],
            cwd=str(PROJECT_DIR),
            capture_output=True,
            text=True,
        )
        log_parts.append(f"--- {script_path.name} ---")
        if result.stdout:
            log_parts.append(result.stdout)
        if result.stderr:
            log_parts.append(result.stderr)
        if result.returncode != 0:
            raise RuntimeError(
                f"{script_path.name} is mislukt met exitcode {result.returncode}\n"
                + "\n".join(log_parts)
            )
    st.cache_data.clear()
    return "\n".join(log_parts)
def component_status_summary_for_form(component_choice):
    component_id = choice_id_from_label(component_choice)
    if not component_id:
        return None
    component_usage = load_maintenance_data()
    if component_usage is None or component_usage.empty:
        return None
    if "component_id" not in component_usage.columns:
        return None
    component_rows = component_usage[
        component_usage["component_id"]
        .fillna("")
        .astype(str)
        .str.strip()
        .eq(component_id)
    ].copy()
    if component_rows.empty:
        return None
    row = component_rows.iloc[0]
    def format_km(value):
        value = pd.to_numeric(
            pd.Series([value]),
            errors="coerce",
        ).iloc[0]
        if pd.isna(value):
            return "—"
        return f"{float(value):.0f} km"
    def display_text(value):
        if value is None or pd.isna(value):
            return ""
        text = str(value).strip()
        if text.lower() == "nan":
            return ""
        return text
    status = display_text(row.get("status_berekend")) or "—"
    soort = display_text(row.get("soort_onderdeel")) or "—"
    fiets = (
        display_text(row.get("huidige_fiets"))
        or display_text(row.get("fiets_component"))
        or "—"
    )
    totaal_km = format_km(row.get("km_totaal_in_gebruik"))
    huidige_montage_km = format_km(row.get("km_sinds_laatste_installatie"))
    summary_parts = [
        f"Type: {soort}",
        f"Status: {status}",
        f"Fiets: {fiets}",
        f"Totaal: {totaal_km}",
    ]
    if status == "Gemonteerd":
        summary_parts.append(f"Huidige montage: {huidige_montage_km}")
    if soort == "Ketting":
        check_text, _ = chain_check_text_and_color(row)
        summary_parts.append(check_text)
    return " · ".join(summary_parts)
def reset_component_entry_form_state():
    keys = [
        "component_form_fiets",
        "component_form_soort_onderdeel",
        "component_form_status",
        "component_form_merk",
        "component_form_model",
        "component_form_onderdeel_reeks",
        "component_form_aantal_versnellingen",
        "component_form_cassette_range",
        "component_form_kettingnummer",
        "component_form_aantal_schakels",
        "component_form_aantal_tanden",
        "component_form_specificatie",
        "component_form_notities",
    ]
    for key in keys:
        st.session_state.pop(key, None)
def reset_maintenance_entry_form_state():
    keys = [
        "maintenance_form_actie",
        "maintenance_form_fiets",
        "maintenance_form_onderdeel",
        "maintenance_form_moment_type",
        "maintenance_form_datum",
        "maintenance_form_rit",
        "maintenance_form_kmstand",
        "maintenance_form_notities",
    ]
    for key in keys:
        st.session_state.pop(key, None)
def reset_chain_wear_entry_form_state():
    keys = [
        "chain_wear_form_fiets",
        "chain_wear_form_ketting",
        "chain_wear_form_slijtage_percentage",
        "chain_wear_form_moment_type",
        "chain_wear_form_datum",
        "chain_wear_form_rit",
        "chain_wear_form_kmstand",
        "chain_wear_form_meetmethode",
        "chain_wear_form_notities",
    ]
    for key in keys:
        st.session_state.pop(key, None)
def render_component_management_table(show_toggle=True):
    if show_toggle:
        show_table = st.toggle(
            "Onderdelen beheren",
            key="show_component_management_table",
        )
        if not show_table:
            return
    df = load_maintenance_input_sheet("components")
    if df is None or df.empty:
        with st.container(border=True):
            st.info("Nog geen onderdelen gevonden.")
            if st.button(
                "Nieuw onderdeel toevoegen",
                key="component_table_open_new_empty",
                use_container_width=True,
            ):
                st.session_state.show_component_entry_form = True
                st.session_state.show_component_edit_form = False
                st.session_state.component_delete_selected_id = ""
                st.rerun()
        return
    table_df = df.copy()
    table_df["_rij"] = table_df.index + 2
    for col in [
        "id",
        "naam",
        "fiets",
        "soort_onderdeel",
        "onderdeel_reeks",
        "status",
        "merk",
        "model",
        "aantal_versnellingen",
        "cassette_range",
        "kettingnummer",
        "aantal_schakels",
        "aantal_tanden",
        "specificatie",
        "controle",
        "notities",
    ]:
        if col not in table_df.columns:
            table_df[col] = ""
    table_df["id"] = (
        table_df["id"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    table_df = table_df[
        table_df["id"].ne("")
    ].copy()
    if table_df.empty:
        with st.container(border=True):
            st.info("Nog geen onderdelen gevonden.")
            if st.button(
                "Nieuw onderdeel toevoegen",
                key="component_table_open_new_no_rows",
                use_container_width=True,
            ):
                st.session_state.show_component_entry_form = True
                st.rerun()
        return
    for col in [
        "naam",
        "merk",
        "aantal_versnellingen",
        "controle",
    ]:
        table_df[col] = (
            table_df[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        table_df.loc[
            table_df[col].str.startswith("="),
            col,
        ] = ""
    table_df["_soort_sort"] = (
        table_df["soort_onderdeel"]
        .astype(str)
        .map(
            {
                "Cassette": 1,
                "Ketting": 2,
                "Groot kettingblad": 3,
                "Klein kettingblad": 4,
                "Voorband": 5,
                "Achterband": 6,
            }
        )
        .fillna(99)
    )
    table_df["_rotatiegroep_sort"] = (
        table_df["onderdeel_reeks"]
        .apply(rotatiegroep_sort_key)
    )
    table_df["_kettingnummer_sort"] = pd.to_numeric(
        table_df["kettingnummer"],
        errors="coerce",
    ).fillna(999)
    table_df = table_df.sort_values(
        [
            "fiets",
            "_soort_sort",
            "_rotatiegroep_sort",
            "onderdeel_reeks",
            "_kettingnummer_sort",
            "naam",
            "id",
        ],
        ascending=True,
        kind="stable",
    ).reset_index(drop=True)
    display_cols = [
        "_rij",
        "id",
        "naam",
        "fiets",
        "soort_onderdeel",
        "onderdeel_reeks",
        "status",
        "merk",
        "model",
        "aantal_versnellingen",
        "cassette_range",
        "kettingnummer",
        "aantal_schakels",
        "aantal_tanden",
        "specificatie",
        "controle",
        "notities",
    ]
    display_cols = [
        col for col in display_cols
        if col in table_df.columns
    ]
    with st.container(border=True):
        st.markdown("**Onderdelen**")
        event = st.dataframe(
            table_df[display_cols],
            width="stretch",
            hide_index=True,
            key="component_management_dataframe",
            on_select="rerun",
            selection_mode="single-row",
            column_config={
                "_rij": st.column_config.NumberColumn(
                    "Rij",
                    width="small",
                ),
                "id": st.column_config.TextColumn(
                    "ID",
                    width="small",
                ),
                "naam": st.column_config.TextColumn(
                    "Naam",
                    width="large",
                ),
                "fiets": st.column_config.TextColumn(
                    "Fiets",
                    width="medium",
                ),
                "soort_onderdeel": st.column_config.TextColumn(
                    "Type",
                    width="medium",
                ),
                "onderdeel_reeks": st.column_config.TextColumn(
                    "Reeks",
                    width="small",
                ),
                "status": st.column_config.TextColumn(
                    "Status",
                    width="medium",
                ),
                "merk": st.column_config.TextColumn(
                    "Merk",
                    width="medium",
                ),
                "model": st.column_config.TextColumn(
                    "Model",
                    width="medium",
                ),
                "aantal_versnellingen": st.column_config.TextColumn(
                    "Speed",
                    width="small",
                ),
                "cassette_range": st.column_config.TextColumn(
                    "Range",
                    width="small",
                ),
                "kettingnummer": st.column_config.TextColumn(
                    "Nr",
                    width="small",
                ),
                "aantal_schakels": st.column_config.TextColumn(
                    "Schakels",
                    width="small",
                ),
                "aantal_tanden": st.column_config.TextColumn(
                    "Tanden",
                    width="small",
                ),
                "specificatie": st.column_config.TextColumn(
                    "Specificatie",
                    width="large",
                ),
                "controle": st.column_config.TextColumn(
                    "Controle",
                    width="large",
                ),
                "notities": st.column_config.TextColumn(
                    "Notities",
                    width="large",
                ),
            },
        )
        selected_rows = []
        try:
            selected_rows = event.selection.rows
        except AttributeError:
            try:
                selected_rows = event["selection"]["rows"]
            except Exception:
                selected_rows = []
        selected_component_id = ""
        if selected_rows:
            selected_index = selected_rows[0]
            selected_component_id = str(
                table_df.iloc[selected_index]["id"]
            ).strip()
        c1, c2, c3 = st.columns(3)
        with c1:
            if st.button(
                "Nieuw onderdeel toevoegen",
                key="component_table_open_new",
                use_container_width=True,
            ):
                st.session_state.show_component_entry_form = True
                st.session_state.show_component_edit_form = False
                st.session_state.component_delete_selected_id = ""
                st.rerun()
        with c2:
            if st.button(
                "Geselecteerd onderdeel bewerken",
                key="component_table_open_edit",
                disabled=not selected_component_id,
                use_container_width=True,
            ):
                selected_choice = component_choice_by_id(
                    selected_component_id
                )
                if not selected_choice:
                    st.error(
                        "Kon het geselecteerde onderdeel niet koppelen "
                        "aan het bewerkformulier."
                    )
                    return
                st.session_state.show_component_entry_form = False
                st.session_state.show_component_edit_form = True
                st.session_state.component_edit_choice = selected_choice
                st.session_state.component_delete_selected_id = ""
                st.rerun()
        with c3:
            if st.button(
                "Geselecteerd onderdeel verwijderen",
                key="component_table_prepare_delete",
                disabled=not selected_component_id,
                use_container_width=True,
            ):
                st.session_state.component_delete_selected_id = selected_component_id
                st.session_state.confirm_delete_selected_component = False
                st.rerun()
        delete_component_id = st.session_state.get(
            "component_delete_selected_id",
            "",
        )
        if delete_component_id:
            delete_choice = component_choice_by_id(delete_component_id)
            st.warning("Controleer het geselecteerde onderdeel vóór verwijderen.")
            if delete_choice:
                st.code(delete_choice, language="text")
            else:
                st.code(delete_component_id, language="text")
            references = component_reference_summary(delete_component_id)
            has_references = references["total_count"] > 0
            if has_references:
                st.error(
                    references["summary"]
                    + "\n\nVerwijder eerst de gekoppelde onderhoudsacties "
                    "en/of kettingmetingen via de beheertabellen. "
                    "Daarna kun je dit onderdeel verwijderen."
                )
            else:
                st.caption(
                    "Geen gekoppelde onderhoudsacties of kettingmetingen gevonden. "
                    "Verwijderen is veilig als dit testdata of foutieve invoer was."
                )
            confirm_delete = st.checkbox(
                "Ik wil dit geselecteerde onderdeel verwijderen",
                key="confirm_delete_selected_component",
                disabled=has_references,
            )
            c_delete_1, c_delete_2 = st.columns(2)
            with c_delete_1:
                if st.button(
                    "Verwijderen bevestigen",
                    key="component_table_confirm_delete",
                    disabled=(not confirm_delete or has_references),
                    use_container_width=True,
                ):
                    try:
                        row_idx, summary = clear_component_row_by_id(
                            delete_component_id
                        )
                        if row_idx is None:
                            st.info(summary)
                            return
                        log = run_maintenance_workbook_full_update()
                        st.session_state.refresh_success = True
                        st.session_state.refresh_log = (
                            f"Onderdeel verwijderd uit Excel-rij {row_idx}\n"
                            f"{summary}\n\n{log}"
                        )
                        st.session_state.component_delete_selected_id = ""
                        st.rerun()
                    except PermissionError:
                        st.error(
                            "Kon het onderhoudsbestand niet opslaan. "
                            "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                        )
                    except Exception as e:
                        st.error(f"Onderdeel verwijderen is mislukt: {e}")
            with c_delete_2:
                if st.button(
                    "Verwijderen annuleren",
                    key="component_table_cancel_delete",
                    use_container_width=True,
                ):
                    st.session_state.component_delete_selected_id = ""
                    st.rerun()
def render_component_edit_form(show_toggle=True):
    options = load_maintenance_form_options()
    if show_toggle:
        show_form = st.toggle(
            "Bestaand onderdeel bijwerken",
            key="show_component_edit_form",
        )
    else:
        show_form = st.session_state.get("show_component_edit_form", False)
    if not show_form:
        return
    component_options = options["onderdelen"]
    if not component_options:
        st.info("Geen onderdelen gevonden om bij te werken.")
        return
    with st.container(border=True):
        st.markdown("### ✏️ Onderdeel bewerken")
        top_left, top_right = st.columns([2, 1])
        with top_left:
            component_choice = st.selectbox(
                "Onderdeel",
                [""] + component_options,
                format_func=lambda value: (
                    "Kies onderdeel"
                    if value == ""
                    else value
                ),
                key="component_edit_choice",
            )
        row_data = get_component_row_for_edit(component_choice)
        if row_data is None:
            st.info("Kies eerst een onderdeel.")
            return
        component_id = row_data["_component_id"]
        key_suffix = component_id.replace("-", "_")
        with top_right:
            st.caption(
                f"Onderdeel-ID: {component_id} · Excel-rij {row_data['_row_idx']}"
            )
        row1 = st.columns(5)
        row2 = st.columns(5)
        with row1[0]:
            fiets_options = [""] + options["fietsen"]
            current_fiets = row_data.get("fiets", "")
            fiets_index = (
                fiets_options.index(current_fiets)
                if current_fiets in fiets_options
                else 0
            )
            fiets = st.selectbox(
                "Fiets",
                fiets_options,
                index=fiets_index,
                format_func=lambda value: (
                    "Kies fiets"
                    if value == ""
                    else value
                ),
                key=f"component_edit_fiets_{key_suffix}",
            )
        with row1[1]:
            type_options = [""] + options["component_types"]
            current_type = row_data.get("soort_onderdeel", "")
            type_index = (
                type_options.index(current_type)
                if current_type in type_options
                else 0
            )
            soort_onderdeel = st.selectbox(
                "Soort onderdeel",
                type_options,
                index=type_index,
                format_func=lambda value: (
                    "Kies onderdeeltype"
                    if value == ""
                    else value
                ),
                key=f"component_edit_soort_{key_suffix}",
            )
        with row1[2]:
            status_options = options["component_statuses"]
            current_status = row_data.get("status", "")
            status_index = (
                status_options.index(current_status)
                if current_status in status_options
                else 0
            )
            status = st.selectbox(
                "Status",
                status_options,
                index=status_index,
                key=f"component_edit_status_{key_suffix}",
            )
        with row1[3]:
            brand_options = [""] + options["component_brands"]
            current_brand = row_data.get("merk", "")
            brand_index = (
                brand_options.index(current_brand)
                if current_brand in brand_options
                else 0
            )
            merk = st.selectbox(
                "Merk",
                brand_options,
                index=brand_index,
                format_func=lambda value: (
                    "Onbekend / leeg"
                    if value == ""
                    else value
                ),
                key=f"component_edit_merk_{key_suffix}",
            )
        with row1[4]:
            model = st.text_input(
                "Model",
                value=row_data.get("model", ""),
                key=f"component_edit_model_{key_suffix}",
            )
        reeks_options = [""]
        if soort_onderdeel in {"Cassette", "Ketting"}:
            reeks_options = options["component_reeksen"]
        elif soort_onderdeel in {"Groot kettingblad", "Klein kettingblad"}:
            reeks_options = options["chainring_reeksen"]
        aantal_versnellingen = ""
        cassette_range = ""
        kettingnummer = ""
        aantal_schakels = ""
        aantal_tanden = ""
        with row2[0]:
            current_reeks = row_data.get("onderdeel_reeks", "")
            reeks_index = (
                reeks_options.index(current_reeks)
                if current_reeks in reeks_options
                else 0
            )
            onderdeel_reeks = st.selectbox(
                "Reeks / groep",
                reeks_options,
                index=reeks_index,
                format_func=lambda value: (
                    "Nog niet indelen"
                    if value == ""
                    else value
                ),
                key=f"component_edit_reeks_{key_suffix}",
            )
        with row2[1]:
            if soort_onderdeel in {"Cassette", "Ketting"}:
                speed_options = [""] + options["speed_counts"]
                current_speed = row_data.get("aantal_versnellingen", "")
                speed_index = (
                    speed_options.index(current_speed)
                    if current_speed in speed_options
                    else 0
                )
                aantal_versnellingen = st.selectbox(
                    "Versnellingen",
                    speed_options,
                    index=speed_index,
                    format_func=lambda value: (
                        "Afleiden / leeg"
                        if value == ""
                        else value
                    ),
                    key=f"component_edit_speed_{key_suffix}",
                )
            else:
                st.caption("Versnellingen")
                st.caption("—")
        with row2[2]:
            if soort_onderdeel == "Cassette":
                range_options = [""] + options["cassette_ranges"]
                current_range = row_data.get("cassette_range", "")
                range_index = (
                    range_options.index(current_range)
                    if current_range in range_options
                    else 0
                )
                cassette_range = st.selectbox(
                    "Range",
                    range_options,
                    index=range_index,
                    format_func=lambda value: (
                        "Later invullen"
                        if value == ""
                        else value
                    ),
                    key=f"component_edit_cassette_range_{key_suffix}",
                )
            elif soort_onderdeel == "Ketting":
                number_options = [""] + options["kettingnummers"]
                current_number = row_data.get("kettingnummer", "")
                number_index = (
                    number_options.index(current_number)
                    if current_number in number_options
                    else 0
                )
                kettingnummer = st.selectbox(
                    "Kettingnr",
                    number_options,
                    index=number_index,
                    format_func=lambda value: (
                        "Nog niet indelen"
                        if value == ""
                        else value
                    ),
                    key=f"component_edit_kettingnummer_{key_suffix}",
                )
            elif soort_onderdeel in {"Groot kettingblad", "Klein kettingblad"}:
                teeth_options = [""] + options["aantal_tanden_values"]
                current_teeth = row_data.get("aantal_tanden", "")
                teeth_index = (
                    teeth_options.index(current_teeth)
                    if current_teeth in teeth_options
                    else 0
                )
                aantal_tanden = st.selectbox(
                    "Tanden",
                    teeth_options,
                    index=teeth_index,
                    format_func=lambda value: (
                        "Later invullen"
                        if value == ""
                        else value
                    ),
                    key=f"component_edit_tanden_{key_suffix}",
                )
            else:
                st.caption("Specificatie 1")
                st.caption("—")
        with row2[3]:
            if soort_onderdeel == "Ketting":
                link_options = [""] + options["aantal_schakels_values"]
                current_links = row_data.get("aantal_schakels", "")
                link_index = (
                    link_options.index(current_links)
                    if current_links in link_options
                    else 0
                )
                aantal_schakels = st.selectbox(
                    "Schakels",
                    link_options,
                    index=link_index,
                    format_func=lambda value: (
                        "Later invullen"
                        if value == ""
                        else value
                    ),
                    key=f"component_edit_schakels_{key_suffix}",
                )
            else:
                st.empty()
        with row2[4]:
            specificatie = st.text_input(
                "Specificatie",
                value=row_data.get("specificatie", ""),
                key=f"component_edit_specificatie_{key_suffix}",
            )
        notities = st.text_area(
            "Notities",
            value=row_data.get("notities", ""),
            key=f"component_edit_notities_{key_suffix}",
            height=80,
        )
        c_submit, c_cancel = st.columns(2)
        with c_submit:
            submitted = st.button(
                "💾 Onderdeel bijwerken",
                key=f"component_edit_submit_{key_suffix}",
                use_container_width=True,
            )
        with c_cancel:
            if st.button(
                "↩️ Annuleren",
                key=f"component_edit_cancel_{key_suffix}",
                use_container_width=True,
            ):
                st.session_state.show_component_edit_form = False
                st.session_state.component_delete_selected_id = ""
                st.rerun()
        if submitted:
            if not fiets:
                st.error("Kies een fiets.")
                return
            if not soort_onderdeel:
                st.error("Kies een onderdeeltype.")
                return
            if not status:
                st.error("Kies een status.")
                return
            try:
                row_idx = update_component_row(
                    component_id=component_id,
                    fiets=fiets,
                    soort_onderdeel=soort_onderdeel,
                    onderdeel_reeks=onderdeel_reeks,
                    status=status,
                    merk=merk,
                    model=model,
                    aantal_versnellingen=aantal_versnellingen,
                    cassette_range=cassette_range,
                    kettingnummer=kettingnummer,
                    aantal_schakels=aantal_schakels,
                    aantal_tanden=aantal_tanden,
                    specificatie=specificatie,
                    notities=notities,
                )
                log = run_maintenance_workbook_full_update()
                st.session_state.refresh_success = True
                st.session_state.refresh_log = (
                    f"Onderdeel bijgewerkt op components-rij {row_idx}.\n\n{log}"
                )
                st.session_state.show_component_entry_form = False
                st.session_state.show_component_edit_form = False
                st.session_state.component_delete_selected_id = ""
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het onderhoudsbestand niet opslaan. "
                    "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                )
            except Exception as e:
                st.error(f"Onderdeel bijwerken is mislukt: {e}")
def render_component_entry_form(show_toggle=True):
    options = load_maintenance_form_options()
    if show_toggle:
        show_form = st.toggle(
            "Nieuw onderdeel toevoegen",
            key="show_component_entry_form",
        )
    else:
        show_form = st.session_state.get("show_component_entry_form", False)
    if not show_form:
        return
    with st.container(border=True):
        st.markdown("### ➕ Nieuw onderdeel toevoegen")
        row1 = st.columns(5)
        row2 = st.columns(5)
        with row1[0]:
            fiets = st.selectbox(
                "Fiets",
                [""] + options["fietsen"],
                format_func=lambda value: (
                    "Kies fiets"
                    if value == ""
                    else value
                ),
                key="component_form_fiets",
            )
        with row1[1]:
            soort_onderdeel = st.selectbox(
                "Soort onderdeel",
                [""] + options["component_types"],
                format_func=lambda value: (
                    "Kies onderdeeltype"
                    if value == ""
                    else value
                ),
                key="component_form_soort_onderdeel",
            )
        with row1[2]:
            status_options = options["component_statuses"]
            status_default_index = (
                status_options.index("Besteld")
                if "Besteld" in status_options
                else 0
            )
            status = st.selectbox(
                "Status",
                status_options,
                index=status_default_index,
                key="component_form_status",
            )
        with row1[3]:
            merk = st.selectbox(
                "Merk",
                [""] + options["component_brands"],
                format_func=lambda value: (
                    "Onbekend / later invullen"
                    if value == ""
                    else value
                ),
                key="component_form_merk",
            )
        with row1[4]:
            model = st.text_input(
                "Model",
                key="component_form_model",
            )
        reeks_options = [""]
        if soort_onderdeel in {"Cassette", "Ketting"}:
            reeks_options = options["component_reeksen"]
        elif soort_onderdeel in {"Groot kettingblad", "Klein kettingblad"}:
            reeks_options = options["chainring_reeksen"]
        aantal_versnellingen = ""
        cassette_range = ""
        kettingnummer = ""
        aantal_schakels = ""
        aantal_tanden = ""
        with row2[0]:
            onderdeel_reeks = st.selectbox(
                "Reeks / groep",
                reeks_options,
                format_func=lambda value: (
                    "Nog niet indelen"
                    if value == ""
                    else value
                ),
                key="component_form_onderdeel_reeks",
            )
        with row2[1]:
            if soort_onderdeel in {"Cassette", "Ketting"}:
                aantal_versnellingen = st.selectbox(
                    "Versnellingen",
                    [""] + options["speed_counts"],
                    format_func=lambda value: (
                        "Afleiden / later invullen"
                        if value == ""
                        else value
                    ),
                    key="component_form_aantal_versnellingen",
                )
            else:
                st.empty()
        with row2[2]:
            if soort_onderdeel == "Cassette":
                cassette_range = st.selectbox(
                    "Range",
                    [""] + options["cassette_ranges"],
                    format_func=lambda value: (
                        "Later invullen"
                        if value == ""
                        else value
                    ),
                    key="component_form_cassette_range",
                )
            elif soort_onderdeel == "Ketting":
                kettingnummer = st.selectbox(
                    "Kettingnr",
                    [""] + options["kettingnummers"],
                    format_func=lambda value: (
                        "Nog niet indelen"
                        if value == ""
                        else value
                    ),
                    key="component_form_kettingnummer",
                )
            elif soort_onderdeel in {"Groot kettingblad", "Klein kettingblad"}:
                aantal_tanden = st.selectbox(
                    "Tanden",
                    [""] + options["aantal_tanden_values"],
                    format_func=lambda value: (
                        "Later invullen"
                        if value == ""
                        else value
                    ),
                    key="component_form_aantal_tanden",
                )
            else:
                st.empty()
        with row2[3]:
            if soort_onderdeel == "Ketting":
                aantal_schakels = st.selectbox(
                    "Schakels",
                    [""] + options["aantal_schakels_values"],
                    format_func=lambda value: (
                        "Later invullen"
                        if value == ""
                        else value
                    ),
                    key="component_form_aantal_schakels",
                )
            else:
                st.empty()
        with row2[4]:
            specificatie = st.text_input(
                "Specificatie",
                key="component_form_specificatie",
            )
        notities = st.text_area(
            "Notities",
            key="component_form_notities",
            height=80,
        )
        c_submit, c_cancel = st.columns(2)
        with c_submit:
            submitted = st.button(
                "💾 Onderdeel opslaan",
                key="component_form_submit",
                use_container_width=True,
            )
        with c_cancel:
            if st.button(
                "↩️ Annuleren",
                key="component_form_cancel",
                use_container_width=True,
            ):
                st.session_state.show_component_entry_form = False
                st.session_state.component_delete_selected_id = ""
                st.rerun()
        if submitted:
            save_notice = st.empty()
            save_notice.info("Onderdeel wordt opgeslagen. Het overzicht wordt bijgewerkt...")
            if not fiets:
                st.error("Kies een fiets. Voorlopig houden we onderdelen fiets-gekoppeld.")
                return
            if not soort_onderdeel:
                st.error("Kies een onderdeeltype.")
                return
            if not status:
                st.error("Kies een status.")
                return
            try:
                row_idx = append_component_row(
                    fiets=fiets,
                    soort_onderdeel=soort_onderdeel,
                    onderdeel_reeks=onderdeel_reeks,
                    status=status,
                    merk=merk,
                    model=model,
                    aantal_versnellingen=aantal_versnellingen,
                    cassette_range=cassette_range,
                    kettingnummer=kettingnummer,
                    aantal_schakels=aantal_schakels,
                    aantal_tanden=aantal_tanden,
                    specificatie=specificatie,
                    notities=notities,
                )
                log = run_maintenance_usage_update()
                st.session_state.maintenance_feedback_message = "Onderdeel toegevoegd. Overzicht bijgewerkt."
                st.session_state.maintenance_feedback_level = "success"
                st.session_state.maintenance_feedback_details = (
                    f"Onderdeel toegevoegd op components-rij {row_idx}.\n\n{log}"
                )
                st.session_state.show_component_entry_form = False
                st.session_state.show_component_edit_form = False
                st.session_state.component_delete_selected_id = ""
                save_notice.success("Onderdeel toegevoegd. Overzicht bijgewerkt.")
                import time
                time.sleep(1.8)
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het onderhoudsbestand niet opslaan. "
                    "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                )
            except Exception as e:
                st.error(f"Onderdeel opslaan is mislukt: {e}")
def clean_component_text(value):
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return ""
    return text
def normalize_range_text(value):
    text = clean_component_text(value)
    if not text:
        return ""
    text = text.replace("–", "-")
    text = text.replace(" - ", "-")
    text = text.replace("-", "/")
    return text
def split_rotation_group_and_brand(rotatiegroep, merk=""):
    group_text = clean_component_text(rotatiegroep)
    merk_text = clean_component_text(merk)
    group_name = group_text
    group_brand = ""
    if group_text.endswith(")") and "(" in group_text:
        group_name = group_text.rsplit("(", 1)[0].strip()
        group_brand = group_text.rsplit("(", 1)[1].replace(")", "").strip()
    if not merk_text:
        merk_text = group_brand
    if group_name:
        group_name = group_name[:1].upper() + group_name[1:].lower()
    return group_name, merk_text
def clean_component_number(value):
    text = clean_component_text(value)
    if not text:
        return ""
    try:
        number = float(text)
    except ValueError:
        return text
    if number.is_integer():
        return str(int(number))
    return str(number)
def component_display_label_map():
    component_usage = load_maintenance_data()
    if component_usage is None or component_usage.empty:
        return {}
    usage = component_usage.copy()
    if "id" in usage.columns:
        if "component_id" not in usage.columns:
            usage["component_id"] = usage["id"]
        else:
            usage["component_id"] = usage["component_id"].where(
                usage["component_id"].fillna("").astype(str).str.strip().ne(""),
                usage["id"],
            )
    for col in [
        "component_id",
        "soort_onderdeel",
        "rotatiegroep",
        "merk",
        "cassette_range",
        "kettingnummer",
        "aantal_schakels",
        "aantal_tanden",
        "weergavenaam",
    ]:
        if col not in usage.columns:
            usage[col] = ""
        usage[col] = (
            usage[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
    cassette_range_by_group = {}
    for row in usage.to_dict("records"):
        soort = clean_component_text(row.get("soort_onderdeel", ""))
        if soort != "Cassette":
            continue
        group_name, merk = split_rotation_group_and_brand(
            row.get("rotatiegroep", ""),
            row.get("merk", ""),
        )
        cassette_range = normalize_range_text(row.get("cassette_range", ""))
        if not group_name or not cassette_range:
            continue
        cassette_range_by_group[(group_name.lower(), merk.upper())] = cassette_range
        if group_name.lower() not in cassette_range_by_group:
            cassette_range_by_group[group_name.lower()] = cassette_range
    labels = {}
    for row in usage.to_dict("records"):
        component_id = clean_component_text(row.get("component_id", ""))
        if not component_id:
            continue
        preferred_label = clean_component_text(row.get("weergavenaam", ""))
        if preferred_label:
            labels[component_id] = f"{preferred_label} ({component_id})"
            continue
        soort = clean_component_text(row.get("soort_onderdeel", ""))
        group_name, merk = split_rotation_group_and_brand(
            row.get("rotatiegroep", ""),
            row.get("merk", ""),
        )
        cassette_range = normalize_range_text(row.get("cassette_range", ""))
        if not cassette_range and group_name:
            cassette_range = cassette_range_by_group.get(
                (group_name.lower(), merk.upper()),
                cassette_range_by_group.get(group_name.lower(), ""),
            )
        if soort == "Cassette" and group_name:
            if cassette_range and merk:
                label = f"Cassette {group_name} ({cassette_range} - {merk})"
            elif cassette_range:
                label = f"Cassette {group_name} ({cassette_range})"
            else:
                label = f"Cassette {group_name}"
        elif soort == "Ketting" and group_name:
            kettingnummer = clean_component_number(row.get("kettingnummer", ""))
            number_part = f" {kettingnummer}" if kettingnummer else ""
            if cassette_range and merk:
                label = f"Ketting {group_name}{number_part} ({cassette_range} - {merk})"
            elif cassette_range:
                label = f"Ketting {group_name}{number_part} ({cassette_range})"
            elif merk:
                label = f"Ketting {group_name}{number_part} ({merk})"
            else:
                label = f"Ketting {group_name}{number_part}"
        elif soort in {"Groot kettingblad", "Klein kettingblad"} and group_name:
            tanden = clean_component_number(row.get("aantal_tanden", ""))
            if tanden and merk:
                label = f"{soort} {group_name} ({tanden}T - {merk})"
            elif tanden:
                label = f"{soort} {group_name} ({tanden}T)"
            else:
                label = f"{soort} {group_name}"
        else:
            label = clean_component_text(row.get("weergavenaam", ""))
            if not label:
                label_parts = [
                    soort or "Onderdeel",
                    group_name,
                ]
                label = " ".join(part for part in label_parts if part)
        labels[component_id] = f"{label} ({component_id})"
    return labels
def normalize_component_reference_label(value):
    component_id = choice_id_from_label(value)
    if not component_id:
        return clean_component_text(value)
    return component_display_label_map().get(
        component_id,
        clean_component_text(value),
    )
def enrich_management_table_with_component_filters(table_df, component_column):
    out = table_df.copy()
    if component_column not in out.columns:
        out[component_column] = ""
    component_refs = (
        out[component_column]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    # Fast path: haal component-id direct uit tekst zoals "... (ON-ABC123)".
    out["_filter_component_id"] = (
        component_refs
        .str.extract(r"\b(ON-[A-Za-z0-9_-]+)\b", expand=False)
        .fillna("")
        .astype(str)
        .str.strip()
    )
    # Alleen als er geen ON-id in het label staat, val terug op choice_id_from_label.
    # Belangrijk: per unieke labelwaarde, niet per rij.
    missing_mask = out["_filter_component_id"].eq("")
    if bool(missing_mask.any()):
        unique_missing_labels = (
            component_refs[missing_mask]
            .dropna()
            .astype(str)
            .str.strip()
            .loc[lambda s: s.ne("")]
            .drop_duplicates()
        )
        missing_lookup = {}
        for label in unique_missing_labels:
            try:
                missing_lookup[label] = choice_id_from_label(label)
            except Exception:
                missing_lookup[label] = ""
        out.loc[missing_mask, "_filter_component_id"] = (
            component_refs[missing_mask]
            .map(missing_lookup)
            .fillna("")
            .astype(str)
            .str.strip()
        )
    for col in [
        "rotatiegroep",
        "soort_onderdeel",
        "status_berekend",
        "_filter_fiets",
    ]:
        if col not in out.columns:
            out[col] = ""
    component_usage = load_maintenance_data()
    if (
        component_usage is None
        or component_usage.empty
        or "component_id" not in component_usage.columns
    ):
        return out
    usage = component_usage.copy()
    for col in [
        "component_id",
        "rotatiegroep",
        "soort_onderdeel",
        "status_berekend",
        "fiets_component",
        "huidige_fiets",
        "weergavenaam",
    ]:
        if col not in usage.columns:
            usage[col] = ""
        usage[col] = (
            usage[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
    usage = (
        usage[usage["component_id"].ne("")]
        .drop_duplicates("component_id", keep="first")
        .set_index("component_id")
    )
    out["rotatiegroep"] = (
        out["_filter_component_id"]
        .map(usage["rotatiegroep"])
        .fillna("")
    )
    out["soort_onderdeel"] = (
        out["_filter_component_id"]
        .map(usage["soort_onderdeel"])
        .fillna("")
    )
    out["status_berekend"] = (
        out["_filter_component_id"]
        .map(usage["status_berekend"])
        .fillna("")
    )
    fiets_component = (
        out["_filter_component_id"]
        .map(usage["fiets_component"])
        .fillna("")
    )
    huidige_fiets = (
        out["_filter_component_id"]
        .map(usage["huidige_fiets"])
        .fillna("")
    )
    out["_filter_fiets"] = huidige_fiets.where(
        huidige_fiets.ne(""),
        fiets_component,
    )
    out["_component_display_label"] = (
        out["_filter_component_id"]
        .map(usage["weergavenaam"])
        .fillna("")
    )
    out["_component_display_label"] = out["_component_display_label"].where(
        out["_component_display_label"].ne(""),
        component_refs,
    )
    return out
def filter_options_from_series(series, sort_key=None):
    values = (
        series
        .fillna("")
        .astype(str)
        .str.strip()
    )
    values = [
        value
        for value in values
        if value and value.lower() != "nan"
    ]
    values = list(dict.fromkeys(values))
    if sort_key is None:
        values = sorted(values)
    else:
        values = sorted(values, key=sort_key)
    return ["Alle"] + values
def active_management_filter_text(
    selected_rotatiegroep,
    selected_soort,
    selected_status,
    selected_fiets,
):
    active_parts = []
    if selected_rotatiegroep != "Alle":
        active_parts.append(f"Rotatiegroep = {selected_rotatiegroep}")
    if selected_soort != "Alle":
        active_parts.append(f"Soort onderdeel = {selected_soort}")
    if selected_status != "Alle":
        active_parts.append(f"Status = {selected_status}")
    if is_real_fiets_filter(selected_fiets):
        active_parts.append(f"Fiets = {selected_fiets}")
    if not active_parts:
        return "Actieve filters: geen"
    return "Actieve filters: " + " · ".join(active_parts)
def active_management_filter_text(
    selected_rotatiegroep,
    selected_soort,
    selected_status,
    selected_fiets,
):
    active_parts = []
    if selected_rotatiegroep != "Alle":
        active_parts.append(f"Rotatiegroep = {selected_rotatiegroep}")
    if selected_soort != "Alle":
        active_parts.append(f"Soort onderdeel = {selected_soort}")
    if selected_status != "Alle":
        active_parts.append(f"Status = {selected_status}")
    if is_real_fiets_filter(selected_fiets):
        active_parts.append(f"Fiets = {selected_fiets}")
    if not active_parts:
        return "Actieve filters: geen"
    return "Actieve filters: " + " · ".join(active_parts)
def render_active_management_filter_box(
    selected_rotatiegroep,
    selected_soort,
    selected_status,
    selected_fiets,
):
    filter_text = active_management_filter_text(
        selected_rotatiegroep=selected_rotatiegroep,
        selected_soort=selected_soort,
        selected_status=selected_status,
        selected_fiets=selected_fiets,
    )
    render_safe_html(
        f"""
        <div style="
            margin: 0.35rem 0 0.75rem 0;
            padding: 0.45rem 0.70rem;
            border-radius: 0.65rem;
            background: rgba(255, 255, 255, 0.88);
            border: 1px solid rgba(17, 24, 39, 0.18);
            color: #111827;
            font-size: 0.90rem;
            font-weight: 700;
            line-height: 1.35;
        ">
            {filter_text}
        </div>
        """
    )
def clear_management_form_and_selection_state():
    keys = [
        "show_component_entry_form",
        "show_component_edit_form",
        "component_edit_choice",
        "component_delete_selected_id",
        "confirm_delete_selected_component",
        "show_maintenance_entry_form",
        "show_maintenance_edit_form",
        "maintenance_edit_choice",
        "maintenance_delete_selected_id",
        "confirm_delete_selected_maintenance",
        "show_chain_wear_entry_form",
        "show_chain_wear_edit_form",
        "chain_wear_edit_choice",
        "chain_wear_delete_selected_id",
        "confirm_delete_selected_chain_wear",
    ]
    for key in keys:
        st.session_state.pop(key, None)
def apply_management_filter_controls(table_df, key_prefix):
    if table_df is None or table_df.empty:
        return table_df
    out = table_df.copy()
    def select_first_existing_column(df, candidates):
        for col in candidates:
            if col in df.columns:
                return col
        return ""
    def normalize_filter_options(options):
        cleaned = []
        for option in options:
            text = str(option or "").strip()
            if not text or text.lower() in {"nan", "none"}:
                continue
            if text not in cleaned:
                cleaned.append(text)
        if "Alle" in cleaned:
            cleaned.remove("Alle")
        return ["Alle"] + sorted(cleaned)
    def filter_options_for_column(df, col):
        if not col or col not in df.columns:
            return ["Alle"]
        try:
            return filter_options_from_series(df[col])
        except Exception:
            return normalize_filter_options(df[col].dropna().astype(str).tolist())
    def display_default(value, placeholder):
        text = str(value or "").strip()
        if text == "Alle":
            return placeholder
        return text
    def valid_or_all(key, options):
        current = st.session_state.get(key, "Alle")
        if current not in options:
            st.session_state[key] = "Alle"
    if key_prefix == "maintenance_management":
        rotatiegroep_key = "maintenance_filter_rotatiegroep"
        soort_key = "maintenance_filter_soort_onderdeel"
        status_key = "maintenance_filter_status"
    else:
        rotatiegroep_key = f"{key_prefix}_filter_rotatiegroep"
        soort_key = f"{key_prefix}_filter_soort_onderdeel"
        status_key = f"{key_prefix}_filter_status"
    rotatiegroep_col = select_first_existing_column(
        out,
        ["rotatiegroep", "_filter_rotatiegroep", "rotatiegroep_detail"],
    )
    soort_col = select_first_existing_column(
        out,
        ["soort_onderdeel", "_filter_soort_onderdeel", "type", "onderdeelsoort"],
    )
    # Voor onderhoudsacties is dit actietype; voor andere tabellen kan dit status zijn.
    if "actie" in out.columns:
        out["_filter_actietype"] = out["actie"].apply(
            lambda value: maintenance_action_style(value).get("label", "Actie")
        )
        status_col = "_filter_actietype"
        status_placeholder = "Kies actietype"
    else:
        status_col = select_first_existing_column(
            out,
            ["status_berekend", "_filter_status", "status"],
        )
        status_placeholder = "Kies status"
    rotatiegroep_options = filter_options_for_column(out, rotatiegroep_col)
    soort_options = filter_options_for_column(out, soort_col)
    status_options = filter_options_for_column(out, status_col)
    valid_or_all(rotatiegroep_key, rotatiegroep_options)
    valid_or_all(soort_key, soort_options)
    valid_or_all(status_key, status_options)
    filter_cols = st.columns([0.72, 1.32, 1.32, 1.32])
    with filter_cols[0]:
        if st.button(
            "↩️ Reset",
            key=f"{key_prefix}_clear_filters",
            width="stretch",
            type="secondary",
        ):
            for reset_key in [
                rotatiegroep_key,
                soort_key,
                status_key,
            ]:
                st.session_state.pop(reset_key, None)
            # Selectie/formulier-state niet onnodig aanpassen; alleen de filters resetten.
            st.rerun()
    with filter_cols[1]:
        selected_rotatiegroep = st.selectbox(
            "Rotatiegroep",
            rotatiegroep_options,
            key=rotatiegroep_key,
            label_visibility="collapsed",
            format_func=lambda value: display_default(value, "Kies rotatiegroep"),
        )
    with filter_cols[2]:
        selected_soort = st.selectbox(
            "Onderdeelsoort",
            soort_options,
            key=soort_key,
            label_visibility="collapsed",
            format_func=lambda value: display_default(value, "Kies onderdeelsoort"),
        )
    with filter_cols[3]:
        selected_status = st.selectbox(
            "Status",
            status_options,
            key=status_key,
            label_visibility="collapsed",
            format_func=lambda value: display_default(value, status_placeholder),
        )
    active_filters = []
    if selected_rotatiegroep != "Alle" and rotatiegroep_col:
        out = out[
            out[rotatiegroep_col]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(str(selected_rotatiegroep).strip())
        ].copy()
        active_filters.append(str(selected_rotatiegroep))
    if selected_soort != "Alle" and soort_col:
        out = out[
            out[soort_col]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(str(selected_soort).strip())
        ].copy()
        active_filters.append(str(selected_soort))
    if selected_status != "Alle" and status_col:
        out = out[
            out[status_col]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(str(selected_status).strip())
        ].copy()
        active_filters.append(str(selected_status))
    if active_filters:
        st.caption("Actieve filters: " + " · ".join(active_filters))
    else:
        st.caption("Actieve filters: geen")
    return out
def maintenance_action_style(actie):
    text = str(actie or "").strip().lower()
    # Eerst demontage, want "demonteren" bevat ook "monteren".
    if any(word in text for word in ["demonteren", "demontage", "gedemonteerd"]):
        return {
            "label": "Demontage",
            "bg": "#ffedd5",
            "fg": "#9a3412",
            "border": "#fdba74",
            "icon": "🛠️",
        }
    if any(word in text for word in ["installeren", "monteren", "montage", "wissel", "vervangen"]):
        return {
            "label": "Montage",
            "bg": "#dcfce7",
            "fg": "#166534",
            "border": "#86efac",
            "icon": "🔧",
        }
    if any(word in text for word in ["bestellen", "besteld"]):
        return {
            "label": "Bestelling",
            "bg": "#f3e8ff",
            "fg": "#7e22ce",
            "border": "#d8b4fe",
            "icon": "📦",
        }
    if any(word in text for word in ["aanschaffen", "voorraad", "ontvangen"]):
        return {
            "label": "Voorraad",
            "bg": "#dbeafe",
            "fg": "#1d4ed8",
            "border": "#93c5fd",
            "icon": "📥",
        }
    if any(word in text for word in ["waxen", "wax", "smeren", "schoonmaken", "schoon", "clean"]):
        return {
            "label": "Verzorging",
            "bg": "#fef9c3",
            "fg": "#a16207",
            "border": "#fde68a",
            "icon": "✨",
        }
    if any(word in text for word in ["inspecteren", "meten", "controle"]):
        return {
            "label": "Controle",
            "bg": "#e0f2fe",
            "fg": "#0369a1",
            "border": "#7dd3fc",
            "icon": "🔎",
        }
    if any(word in text for word in ["definitief", "uit gebruik"]):
        return {
            "label": "Uit gebruik",
            "bg": "#e5e7eb",
            "fg": "#374151",
            "border": "#d1d5db",
            "icon": "⏹️",
        }
    return {
        "label": "Actie",
        "bg": "#f1f5f9",
        "fg": "#475569",
        "border": "#cbd5e1",
        "icon": "📋",
    }
def maintenance_history_text(row, column, fallback="-"):
    if column not in row.index:
        return fallback
    value = row.get(column, "")
    if pd.isna(value):
        return fallback
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return fallback
    return text
def maintenance_history_date_text(value):
    if pd.isna(value):
        return "-"
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.notna(parsed):
        return parsed.strftime("%d-%m-%Y")
    text = str(value).strip()
    return text if text else "-"
def render_visual_maintenance_history(max_rows=12):
    df = load_maintenance_input_sheet("onderhoud_logboek")
    df = apply_global_maintenance_fiets_filter(df)
    if df is None or df.empty:
        return
    out = df.copy()
    required_cols = [
        "actie_id",
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "notities",
    ]
    for col in required_cols:
        if col not in out.columns:
            out[col] = ""
    has_action = pd.Series(False, index=out.index)
    for col in ["actie", "fiets", "onderdeel", "datum", "kmstand", "notities"]:
        has_action = has_action | (
            out[col]
            .fillna("")
            .astype(str)
            .str.strip()
            .ne("")
        )
    out = out[has_action].copy()
    if out.empty:
        return
    out["_row_number"] = out.index + 2
    out["_datum_sort"] = pd.to_datetime(out["datum"], errors="coerce")
    out["_km_sort"] = pd.to_numeric(out["kmstand"], errors="coerce")
    out = (
        out.sort_values(
            ["_datum_sort", "_row_number"],
            ascending=[False, False],
            kind="stable",
        )
        .head(max_rows)
        .reset_index(drop=True)
    )
    st.markdown("### Onderhoudsgeschiedenis")
    top_cols = st.columns([1.5, 1.5, 1.5, 1.5])
    total_actions = len(out)
    unique_bikes = (
        out["fiets"]
        .fillna("")
        .astype(str)
        .str.strip()
        .loc[lambda values: values.ne("")]
        .nunique()
    )
    unique_parts = (
        out["onderdeel"]
        .fillna("")
        .astype(str)
        .str.strip()
        .loc[lambda values: values.ne("")]
        .nunique()
    )
    last_date = maintenance_history_date_text(out.iloc[0].get("datum"))
    metric_values = [
        ("Recente acties", total_actions),
        ("Fietsen", unique_bikes),
        ("Onderdelen", unique_parts),
        ("Laatste actie", last_date),
    ]
    for col, (label, value) in zip(top_cols, metric_values):
        with col:
            with st.container(border=True):
                render_safe_html(
                    f"""
                    <div style="font-size:0.75rem;color:#64748b;font-weight:800;text-transform:uppercase;letter-spacing:0.02em;">
                        {label}
                    </div>
                    <div style="font-size:1.35rem;color:#111827;font-weight:950;margin-top:0.15rem;">
                        {value}
                    </div>
                    """
                )
    view_mode = st.radio(
        "Historieweergave",
        ["Tijdlijn", "Compacte tabel"],
        horizontal=True,
        key="maintenance_history_visual_mode",
    )
    if view_mode == "Compacte tabel":
        table_df = out[
            [
                "datum",
                "actie",
                "fiets",
                "onderdeel",
                "moment_type",
                "kmstand",
                "notities",
            ]
        ].copy()
        table_df["datum"] = table_df["datum"].apply(maintenance_history_date_text)
        def style_history_row(row):
            style = maintenance_action_style(row.get("actie", ""))
            return [
                f"background-color: {style['bg']}; color: {style['fg']};"
                for _ in row
            ]
        st.dataframe(
            table_df.style.apply(style_history_row, axis=1),
            width="stretch",
            hide_index=True,
        )
        return
    for _, row in out.iterrows():
        actie = maintenance_history_text(row, "actie", "Actie")
        style = maintenance_action_style(actie)
        datum = maintenance_history_date_text(row.get("datum"))
        fiets = maintenance_history_text(row, "fiets", "-")
        onderdeel = maintenance_history_text(row, "onderdeel", "-")
        moment = maintenance_history_text(row, "moment_type", "")
        kmstand = maintenance_history_text(row, "kmstand", "")
        rit = maintenance_history_text(row, "rit", "")
        notities = maintenance_history_text(row, "notities", "")
        sub_parts = []
        if moment and moment != "-":
            sub_parts.append(moment)
        if kmstand and kmstand != "-":
            sub_parts.append(f"{kmstand} km")
        if rit and rit != "-":
            sub_parts.append(rit)
        subline = " · ".join(sub_parts) if sub_parts else "Geen momentdetails"
        note_html = ""
        if notities and notities != "-":
            note_html = f"""
            <div style="font-size:0.84rem;color:#475569;margin-top:0.35rem;">
                {notities}
            </div>
            """
        render_safe_html(
            f"""
            <div style="
                border:1px solid {style['border']};
                border-left:0.45rem solid {style['fg']};
                background:{style['bg']};
                color:{style['fg']};
                border-radius:1rem;
                padding:0.70rem 0.85rem;
                margin:0.45rem 0;
            ">
                <div style="display:flex;justify-content:space-between;gap:1rem;align-items:flex-start;">
                    <div>
                        <div style="font-size:0.76rem;font-weight:900;text-transform:uppercase;letter-spacing:0.02em;">
                            {style['icon']} {style['label']} · {datum}
                        </div>
                        <div style="font-size:1.02rem;font-weight:950;color:#111827;margin-top:0.18rem;">
                            {actie}
                        </div>
                        <div style="font-size:0.94rem;font-weight:800;color:#334155;margin-top:0.16rem;">
                            {onderdeel}
                        </div>
                    </div>
                    <div style="text-align:right;">
                        <div style="font-size:0.82rem;font-weight:900;color:#111827;">
                            {fiets}
                        </div>
                        <div style="font-size:0.76rem;color:#64748b;margin-top:0.15rem;">
                            {subline}
                        </div>
                    </div>
                </div>
                {note_html}
            </div>
            """
        )
def maintenance_perf_start():
    import time
    now = time.perf_counter()
    return {
        "start": now,
        "last": now,
        "rows": [],
    }
def maintenance_perf_mark(perf, label):
    import time
    if perf is None:
        return
    now = time.perf_counter()
    delta_ms = (now - perf["last"]) * 1000
    total_ms = (now - perf["start"]) * 1000
    perf["rows"].append(
        {
            "stap": label,
            "duur_ms": delta_ms,
            "totaal_ms": total_ms,
        }
    )
    perf["last"] = now
def render_maintenance_perf_log(perf):
    if not perf or not perf.get("rows"):
        return
    total_ms = perf["rows"][-1]["totaal_ms"]
    lines = [
        "Onderhoudsacties laadtijd diagnose",
        "",
        f"Totaal: {total_ms:.0f} ms",
        "",
        "Stap                                    duur       totaal",
        "----------------------------------------------------------",
    ]
    for row in perf["rows"]:
        lines.append(
            f"{row['stap'][:38]:38} "
            f"{row['duur_ms']:7.0f} ms "
            f"{row['totaal_ms']:8.0f} ms"
        )
    with st.expander(
        f"⏱ Laadtijd diagnose ({total_ms:.0f} ms)",
        expanded=False,
    ):
        st.code("\n".join(lines), language="text")
    print("\\n".join(lines))

# rb-onderhoudsacties-v1

def rb_action_text(value):
    if value is None or pd.isna(value):
        return ""
    value = str(value).strip()
    return "" if value.lower() in {"", "-", "nan", "nat", "none", "<na>"} else value


def rb_action_km(value):
    import math
    try:
        v = float(value)
        return v if math.isfinite(v) and v >= 0 else None
    except (ValueError, TypeError):
        return None


def rb_action_bike_key(value):
    import re
    value = rb_action_text(value)
    match = re.search(r"\bFI-[A-Za-z0-9_-]+\b", value, re.I)
    return match.group(0).upper() if match else value.casefold()


def rb_action_history_distances(history):
    """Replay the complete log, using calculated bike odometers, not today's usage.

    Return per action ID: (lifetime component km, km since previous action).
    Unknown lifecycle events quarantine the affected bike/type, not other bikes.
    """
    import re
    from collections import defaultdict
    singletons = {"cassette", "ketting", "groot kettingblad", "klein kettingblad",
                  "voorband", "achterband", "binnenband voor", "binnenband achter",
                  "remblokjes voor", "remblokjes achter", "schijfremblokjes voor",
                  "schijfremblokjes achter", "remschijf voor", "remschijf achter",
                  "stuurlint", "bottom bracket"}
    lifecycle = {"installeren", "demonteren", "definitief uit gebruik", "vervangen"}
    events = defaultdict(list)
    blocked = set()
    invalid_components = set()
    result = {}
    for i, row in enumerate(history.to_dict("records")):
        aid = rb_action_text(row.get("actie_id"))
        cid = rb_action_text(row.get("_filter_component_id"))
        if not cid:
            match = re.search(r"\bON-[A-Za-z0-9_-]+\b", rb_action_text(row.get("onderdeel")), re.I)
            cid = match.group(0) if match else ""
        action = rb_action_text(row.get("actie")).casefold()
        if aid:
            result[aid] = (None, None)
        if not cid or not action:
            continue
        kind = rb_action_text(row.get("soort_onderdeel")).casefold()
        component_bike = rb_action_bike_key(row.get("_filter_fiets"))
        explicit_bike = rb_action_bike_key(row.get("fiets"))
        bike = component_bike or explicit_bike
        # All singleton parts on a bike share a slot; other parts are independent.
        bucket = (bike, kind) if kind in singletons else (bike, cid)
        km = rb_action_km(row.get("berekende_kmstand"))
        warning = rb_action_text(row.get("controle")).casefold()
        conflict = bool(explicit_bike and component_bike and explicit_bike != component_bike)
        conflict = conflict or ("wijkt af" in warning or "maar onderhoud" in warning or "niet gevonden" in warning)
        if conflict:
            km = None
        if not bike or not kind:
            if action in lifecycle:
                invalid_components.add(cid)
            continue
        if action in lifecycle and (km is None or action == "vervangen"):
            blocked.add(bucket)
        date = pd.to_datetime(row.get("berekende_datum"), errors="coerce", utc=True)
        if pd.isna(date):
            date = pd.to_datetime(row.get("datum"), errors="coerce", utc=True)
        # Equal odometer readings: known chronological timestamps, then sheet order.
        stamp = None if pd.isna(date) else int(date.value)
        events[bucket].append((km, stamp, i, aid, cid, action))

    for bucket, rows in events.items():
        if bucket in blocked or any(e[4] in invalid_components for e in rows):
            continue
        # Odometer establishes chronological order even for manual km-only events.
        # If km is unknown on a non-lifecycle action, its own value and the next
        # delta are not reliable. We keep the lifetime calculation independent.
        unknown_actions = {e[4] for e in rows if e[0] is None}
        known = [e for e in rows if e[0] is not None]
        # Same km with a missing timestamp: use the original log order for that tie.
        undated_km = {e[0] for e in known if e[1] is None}
        known.sort(key=lambda e: (e[0], 0 if e[0] in undated_km else e[1], e[2]))
        totals = defaultdict(float)
        previous = {}
        seen = set()
        uncertain = set()
        active = None
        start = None
        for km, stamp, index, aid, cid, action in known:
            if action == "installeren":
                if active != cid:
                    if active is not None:
                        totals[active] += max(0.0, km - start)
                    active, start = cid, km
                # Repeated installation of the same active part does not lose km.
                seen.add(cid)
            elif action in {"demonteren", "definitief uit gebruik"}:
                if active == cid:
                    totals[cid] += max(0.0, km - start)
                    active, start = None, None
                elif cid not in seen and action == "demonteren":
                    # No recorded installation before a recorded removal.
                    uncertain.add(cid)
            elif action not in {"bestellen", "aanschaffen", "op voorraad", "ontvangen", "besteld"} and cid not in seen:
                # A maintenance action before the first recorded install is not
                # proof of zero mileage; the beginning of usage may be missing.
                uncertain.add(cid)
            total = totals[cid] + (max(0.0, km - start) if active == cid else 0.0)
            if cid in uncertain:
                total = None
            prev = previous.get(cid)
            delta = None if total is None or prev is None or cid in unknown_actions else max(0.0, total - prev)
            if aid:
                result[aid] = (total, delta)
            previous[cid] = total
    return result


def rb_action_add_distances(table_df, full_history):
    enriched = enrich_management_table_with_component_filters(full_history, component_column="onderdeel")
    distances = rb_action_history_distances(enriched)
    out = table_df.copy()
    values = [distances.get(rb_action_text(v), (None, None)) for v in out["actie_id"]]
    out["_rb_total_km"] = [v[0] for v in values]
    out["_rb_since_km"] = [v[1] for v in values]
    return out


def rb_action_format_km(value):
    value = rb_action_km(value)
    return "–" if value is None else f"{value:,.0f} km".replace(",", ".")


def rb_action_group_color(group):
    # Same mapping as the component-card header, including its fallback.
    text = rb_action_text(group).lower()
    for name, color in [("alpha", "#2563eb"), ("beta", "#16a34a"),
                        ("gamma", "#f97316"), ("delta", "#7c3aed")]:
        if name in text:
            return color
    return component_group_color(text.split(" (")[0])[1] if text else "#64748b"


# rb-onderhoudsacties-v2

def rb_action_type_icon(kind):
    kind = rb_action_text(kind).casefold()
    mapping = [
        ("ketting", "⛓"),
        ("cassette", "⚙"),
        ("kettingblad", "◌"),
        ("band", "◯"),
        ("binnenband", "◔"),
        ("rem", "▣"),
        ("stuurlint", "≋"),
        ("bottom bracket", "◎"),
    ]
    for needle, icon in mapping:
        if needle in kind:
            return icon
    return "•"


def rb_action_component_meta():
    usage = load_maintenance_data()
    if usage is None or usage.empty or "component_id" not in usage.columns:
        return {}
    return {rb_action_text(r.get("component_id")): r for r in usage.to_dict("records")}


def rb_action_part_label(row, meta):
    import re
    cid = rb_action_text(row.get("_filter_component_id"))
    info = meta.get(cid, {})
    kind = rb_action_text(row.get("soort_onderdeel")) or rb_action_text(info.get("soort_onderdeel"))
    group = rb_action_text(row.get("rotatiegroep")) or rb_action_text(info.get("rotatiegroep"))
    group_short = group.split(" (")[0].strip()
    bike = (rb_action_text(row.get("fiets")) or rb_action_text(row.get("_fiets_visueel"))
            or rb_action_text(row.get("_filter_fiets")) or rb_action_text(info.get("fiets_component")))
    bike = bike.split(" (")[0].strip()
    range_text = rb_action_text(info.get("cassette_range"))
    if range_text:
        range_text = re.sub(r"\s*[-/]\s*", "/", range_text)
    title = rb_action_text(row.get("onderdeel")) or rb_action_text(info.get("weergavenaam"))
    if group_short and kind.casefold() in {"ketting", "cassette"}:
        name = group_short
        if kind.casefold() == "ketting":
            number = rb_action_text(info.get("kettingnummer"))
            number = re.sub(r"\.0$", "", number)
            if not number:
                match = re.search(r"\b" + re.escape(group_short) + r"\s+(\d+)\b", title, re.I)
                number = match.group(1) if match else ""
            if number:
                name += " " + number
    else:
        name = re.sub(r"\s*\(ON-[^)]+\)\s*$", "", title).strip()
        if kind and name.lower().startswith(kind.lower() + " "):
            name = name[len(kind):].strip()
        if not name:
            name = group_short or kind or "Onbekend"
    if not range_text and kind.casefold() in {"ketting", "cassette"}:
        match = re.search(r"\b(\d{1,2})\s*[/\-]\s*(\d{1,2})\b", title)
        if match:
            range_text = match.group(1) + "/" + match.group(2)
    extra = " · ".join(x for x in (range_text, bike) if x and x.casefold() not in name.casefold())
    return kind or "–", name, extra, group, title


def rb_action_open_edit(aid):
    selected_choice = maintenance_action_choice_by_id(aid)
    if not selected_choice:
        st.session_state["rb_action_error_v1"] = "Onderhoudsactie niet gevonden."
        return
    st.session_state.show_maintenance_entry_form = False
    st.session_state.show_maintenance_edit_form = True
    st.session_state.maintenance_edit_choice = selected_choice
    st.session_state.maintenance_delete_selected_id = ""
    st.session_state.show_chain_swap_form = False


def rb_action_open_delete(aid):
    st.session_state.show_maintenance_entry_form = False
    st.session_state.show_maintenance_edit_form = False
    st.session_state.maintenance_edit_choice = ""
    st.session_state.maintenance_delete_selected_id = aid
    st.session_state.show_chain_swap_form = False
    st.session_state.maintenance_delete_confirm_nonce = st.session_state.get("maintenance_delete_confirm_nonce", 0) + 1


def rb_action_render_rows(table_df):
    esc = component_html_escape
    meta = rb_action_component_meta()
    error = st.session_state.pop("rb_action_error_v1", "")
    if error:
        st.error(error)
    st.caption("Afstanden op het moment van de actie · uitsluitend gebruikskilometers van dit onderdeel · – = onbekend of geen vorige actie")
    # One HTML grid per row, with the real Streamlit action buttons alongside.
    # Scoped styles avoid altering the sidebar or the other maintenance tabs.
    with st.container(key="rb_action_list_v1"):
        render_safe_html('''<style>
        .st-key-rb_action_list_v1 .rb-action-grid {display:grid;grid-template-columns: minmax(96px,.96fr) minmax(106px,1.02fr) minmax(112px,1.02fr) minmax(92px,.82fr) minmax(122px,1.08fr) minmax(138px,1.68fr);gap:8px;align-items:center;color:#172033;font-size:15px;line-height:1.32;min-height:60px;box-sizing:border-box;}
        .st-key-rb_action_list_v1 .rb-action-grid > div {min-width:0;overflow-wrap:anywhere;}
        .st-key-rb_action_list_v1 .rb-action-head {min-height:38px;background:#e6edf5;border:1px solid #d9e2ec;border-radius:10px;font-size:14px;font-weight:800;padding:7px 9px;}
        .st-key-rb_action_list_v1 .rb-action-grid:not(.rb-action-head) {padding:5px 8px;}
        .st-key-rb_action_list_v1 [class*="st-key-rb_action_row_"] {background:linear-gradient(180deg,#fffefb 0%,#fbfcfe 100%)!important;border:1px solid #d7e0ea!important;border-radius:13px!important;padding:6px 8px!important;box-shadow:0 2px 8px #15243b10,inset 0 1px 0 rgba(255,255,255,.85)!important;}
        .st-key-rb_action_list_v1 .rb-action-date {font-weight:750;font-variant-numeric:tabular-nums;}
        .st-key-rb_action_list_v1 .rb-action-small {display:block;color:#64748b;font-size:13px;line-height:1.3;margin-top:4px;}
        .st-key-rb_action_list_v1 .rb-action-distance {display:flex;flex-direction:column;gap:3px;}
        .st-key-rb_action_list_v1 .rb-action-distance .rb-dline {display:grid;grid-template-columns:74px minmax(0,1fr);column-gap:8px;align-items:baseline;}.st-key-rb_action_list_v1 .rb-action-distance .rb-dlabel {color:#64748b;font-size:13px;line-height:1.2;}
        .st-key-rb_action_list_v1 .rb-action-distance strong {white-space:nowrap;font-size:16px;font-weight:800;color:#111827;font-variant-numeric:tabular-nums;}
        .st-key-rb_action_list_v1 .rb-action-type {display:flex;align-items:center;gap:8px;font-size:15px;font-weight:700;}.st-key-rb_action_list_v1 .rb-action-typeicon {display:inline-flex;align-items:center;justify-content:center;width:26px;height:26px;border-radius:999px;background:#eef2f7;border:1px solid #dbe3ee;color:#334155;font-size:15px;flex:0 0 auto;}.st-key-rb_action_list_v1 .rb-action-chip {display:inline-block;padding:6px 8px;border-radius:8px;font-size:14px;font-weight:750;line-height:1.2;}
        .st-key-rb_action_list_v1 .rb-action-part {padding:7px 9px;border-radius:8px;border-left:4px solid;line-height:1.22;}
        .st-key-rb_action_list_v1 .rb-action-part strong {font-size:16px;}
        .st-key-rb_action_list_v1 .rb-action-notes {font-size:14px;white-space:pre-wrap;max-height:72px;overflow:auto;scrollbar-width:thin;}
        .st-key-rb_action_list_v1 [class*="st-key-maintenance_card_edit_button_"] button,.st-key-rb_action_list_v1 [class*="st-key-maintenance_card_delete_button_"] button {min-height:33px!important;height:33px!important;padding:0!important;border:1px solid #dbe3ee!important;border-radius:7px!important;background:#fff!important;box-shadow:none!important;}
        .st-key-rb_action_list_v1 [class*="st-key-maintenance_card_edit_button_"] button {color:#2563eb!important;}
        .st-key-rb_action_list_v1 [class*="st-key-maintenance_card_delete_button_"] button {color:#b91c1c!important;}
        .st-key-rb_action_list_v1 [class*="st-key-maintenance_card_edit_button_"] button:hover {background:#dbeafe!important;}
        .st-key-rb_action_list_v1 [class*="st-key-maintenance_card_delete_button_"] button:hover {background:#fee2e2!important;}
        @media(max-width:1100px){.st-key-rb_action_list_v1 .rb-action-grid {grid-template-columns:repeat(3,minmax(0,1fr));gap:7px;}.st-key-rb_action_list_v1 .rb-action-head {display:none;}}
        </style>''')
        with st.container(key="rb_action_header_v1"):
            left, right = st.columns([8.8, 1.15], gap="small")
            with left:
                render_safe_html('<div class="rb-action-grid rb-action-head">' + ''.join('<div>'+x+'</div>' for x in ("Datum", "Afstanden", "Actie", "Type", "Onderdeel", "Notitie")) + '</div>')
            with right:
                render_safe_html('<div style="font-size:13px;font-weight:800;padding:8px 0;color:#172033">Acties</div>')
        for _, row in table_df.iterrows():
            aid = rb_action_text(row.get("actie_id"))
            key = component_safe_key(aid)
            action = rb_action_text(row.get("actie")) or "Actie"
            style = maintenance_action_style(action)
            date = history_effective_date(row)
            bike_km = rb_action_format_km(row.get("berekende_kmstand"))
            moment = rb_action_text(row.get("moment_type"))
            kind, part, extra, group, full = rb_action_part_label(row, meta)
            group_color = rb_action_group_color(group)
            if action.lower() == "demonteren":
                style = {**style, "bg": "#fee2e2", "fg": "#991b1b"}
            note = rb_action_text(row.get("notities"))
            warning = rb_action_text(row.get("controle"))
            details = " · ".join(x for x in (moment, rb_action_text(row.get("berekende_rit")), warning) if x)
            with st.container(key="rb_action_row_"+key):
                left, right = st.columns([8.8, 1.15], gap="small", vertical_alignment="center")
                with left:
                    render_safe_html(f"""<div class="rb-action-grid">
                    <div class="rb-action-date" title="{esc(details)}">{esc(date)}<span class="rb-action-small">{esc(bike_km)}</span></div>
                    <div class="rb-action-distance"><div class="rb-dline"><span class="rb-dlabel">Totaal</span><strong>{esc(rb_action_format_km(row.get('_rb_total_km')))}</strong></div><div class="rb-dline"><span class="rb-dlabel">Sinds vorige</span><strong>{esc(rb_action_format_km(row.get('_rb_since_km')))}</strong></div></div>
                    <div><span class="rb-action-chip" style="background:{style['bg']};color:{style['fg']}">{esc(style['icon'])} {esc(action)}</span></div>
                    <div class="rb-action-type"><span class="rb-action-typeicon">{esc(rb_action_type_icon(kind))}</span><span>{esc(kind)}</span></div>
                    <div class="rb-action-part" title="{esc(full)}" style="background:{group_color}18;border-color:{group_color}"><strong>{esc(part)}</strong><span class="rb-action-small">{esc(extra)}</span></div>
                    <div class="rb-action-notes" title="{esc(note)}">{esc(note) if note else '–'}</div></div>""")
                with right:
                    e, d = st.columns(2, gap="small")
                    with e:
                        with st.container(key=f"maintenance_card_edit_button_{key}"):
                            st.button(":material/edit:", key=f"maintenance_card_edit_{key}", width="stretch", help="Bewerken", on_click=rb_action_open_edit, args=(aid,))
                    with d:
                        with st.container(key=f"maintenance_card_delete_button_{key}"):
                            st.button(":material/delete:", key=f"maintenance_card_delete_{key}", width="stretch", help="Verwijderen", on_click=rb_action_open_delete, args=(aid,))


def render_maintenance_management_table(show_toggle=True):
    if show_toggle:
        show_table = st.toggle(
            "Onderhoudsacties beheren",
            key="show_maintenance_management_table",
        )
        if not show_table:
            return
    perf = maintenance_perf_start()
    maintenance_perf_mark(perf, "start onderhoudsacties-tab")
    full_history = load_maintenance_input_sheet("onderhoud_logboek")
    df = full_history.copy() if full_history is not None else pd.DataFrame()
    maintenance_perf_mark(perf, "load onderhoud_logboek")
    df = apply_global_maintenance_fiets_filter(df)
    maintenance_perf_mark(perf, "globale fietsfilter")
    if df is None or df.empty:
        with st.container(border=True):
            st.info("Nog geen onderhoudsacties gevonden.")
            if st.button(
                "＋ Toevoegen",
                key="maintenance_design_open_new_empty",
                width="stretch",
            ):
                reset_maintenance_entry_form_state()
                st.session_state.show_maintenance_entry_form = True
                st.session_state.show_maintenance_edit_form = False
                st.session_state.maintenance_delete_selected_id = ""
                st.rerun()
        return
    table_df = df.copy()
    table_df["_rij"] = table_df.index + 2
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
        "berekende_rit",
        "berekende_kmstand",
        "controle",
        "notities",
    ]:
        if col not in table_df.columns:
            table_df[col] = ""
    table_df["actie_id"] = (
        table_df["actie_id"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    table_df = table_df[
        table_df["actie_id"].ne("")
    ].copy()
    if table_df.empty:
        with st.container(border=True):
            st.info("Nog geen onderhoudsacties gevonden.")
            if st.button(
                "＋ Toevoegen",
                key="maintenance_design_open_new_no_rows",
                width="stretch",
            ):
                reset_maintenance_entry_form_state()
                st.session_state.show_maintenance_entry_form = True
                st.session_state.show_maintenance_edit_form = False
                st.session_state.maintenance_delete_selected_id = ""
                st.rerun()
        return
    table_df = table_df.sort_values(
        "_rij",
        ascending=False,
    ).reset_index(drop=True)
    maintenance_perf_mark(perf, "sorteren basisdata")
    table_df = enrich_management_table_with_component_filters(
        table_df,
        component_column="onderdeel",
    )
    maintenance_perf_mark(perf, "component/filtervelden verrijken")
    table_df = rb_action_add_distances(table_df, full_history)
    # onderhoud-fiets-visueel-uit-onderdeel-v1
    # Toon in de onderhoudstabel een afgeleide fiets als onderhoud_logboek.fiets leeg is.
    if "_filter_fiets" not in table_df.columns:
        table_df["_filter_fiets"] = ""
    table_df["_fiets_visueel"] = (
        table_df["fiets"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    missing_fiets_visueel = (
        table_df["_fiets_visueel"].eq("")
        | table_df["_fiets_visueel"].str.lower().isin(["nan", "none", "nat"])
    )
    table_df.loc[
        missing_fiets_visueel,
        "_fiets_visueel",
    ] = (
        table_df.loc[missing_fiets_visueel, "_filter_fiets"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    # Voor de knopstatus bovenaan: lees de selectie uit de compacte tabel-state.
    # We passen hier alleen de bestaande filter-state toe, zonder filter-UI te renderen.
    selection_df = table_df.copy()
    selected_rotatiegroep = st.session_state.get("maintenance_filter_rotatiegroep", "Alle")
    selected_soort = st.session_state.get("maintenance_filter_soort_onderdeel", "Alle")
    selected_status = st.session_state.get("maintenance_filter_status", "Alle")
    selected_fiets = st.session_state.get("maintenance_filter_fiets", "Kies fiets")
    if selected_rotatiegroep != "Alle" and "rotatiegroep" in selection_df.columns:
        selection_df = selection_df[
            selection_df["rotatiegroep"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(selected_rotatiegroep)
        ].copy()
    if selected_soort != "Alle" and "soort_onderdeel" in selection_df.columns:
        selection_df = selection_df[
            selection_df["soort_onderdeel"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(selected_soort)
        ].copy()
    if selected_status != "Alle" and "status_berekend" in selection_df.columns:
        selection_df = selection_df[
            selection_df["status_berekend"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(selected_status)
        ].copy()
    if is_real_fiets_filter(selected_fiets):
        if "_filter_fiets" in selection_df.columns:
            selection_df = selection_df[
                selection_df["_filter_fiets"]
                .fillna("")
                .astype(str)
                .str.strip()
                .eq(selected_fiets)
            ].copy()
        elif "fiets" in selection_df.columns:
            selection_df = selection_df[
                selection_df["fiets"]
                .fillna("")
                .astype(str)
                .str.strip()
                .eq(selected_fiets)
            ].copy()
    view_mode = st.session_state.get(
        "maintenance_actions_view_mode",
        "Kaarten",
    )
    # Filters boven de werkbalk als vaste kaart.
    filter_source_count = len(table_df)
    with st.container(border=True):
        render_safe_html(
            """
            <div class="maintenance-filter-title">
                <span>⌕</span>
                <span>Filters</span>
            </div>
            """
        )
        table_df = apply_management_filter_controls(
            table_df,
            key_prefix="maintenance_management",
        )
        maintenance_perf_mark(perf, "filter-ui + filters toepassen")
    import hashlib
    rb_dates = pd.to_datetime(table_df["berekende_datum"], errors="coerce", utc=True)
    rb_dates = rb_dates.fillna(pd.to_datetime(table_df["datum"], errors="coerce", utc=True))
    table_df = table_df.assign(_rb_sort_date=rb_dates).sort_values(["_rb_sort_date", "_rij"], ascending=[False, False], na_position="last", kind="stable").reset_index(drop=True)
    rb_id_order = "|".join(table_df["actie_id"].astype(str))
    rb_table_key = "maintenance_management_dataframe_" + hashlib.sha256(rb_id_order.encode("utf-8")).hexdigest()[:20]
    selected_actie_id = ""
    if view_mode == "Compacte tabel":
        selected_rows = st.session_state.get(rb_table_key, {}).get("selection", {}).get("rows", [])
        if selected_rows and 0 <= selected_rows[0] < len(table_df):
            selected_actie_id = str(table_df.iloc[selected_rows[0]].get("actie_id", "")).strip()

    # Werkbalk volgens ontwerp: add/edit/delete als nette groep, kettingwissel apart rechts.
    with st.container(border=True):
        toolbar_left, toolbar_right = st.columns([3.95, 1.45])
        with toolbar_left:
            if view_mode == "Compacte tabel":
                action_cols = st.columns([0.92, 0.92, 0.92, 0.30, 1.10, 1.42])
            else:
                action_cols = st.columns([0.92, 0.92, 0.92, 0.30, 1.10, 1.42])
            with action_cols[0]:
                with st.container(key="maintenance_add_button_toolbar"):
                    if st.button(
                        "＋ Toevoegen",
                        key="maintenance_design_open_new",
                        width="stretch",
                        type="secondary",
                        help="Nieuwe onderhoudsactie toevoegen",
                    ):
                        reset_maintenance_entry_form_state()
                        st.session_state.show_maintenance_entry_form = True
                        st.session_state.show_maintenance_edit_form = False
                        st.session_state.maintenance_delete_selected_id = ""
                        st.session_state.show_chain_swap_form = False
                        st.rerun()
            with action_cols[1]:
                if view_mode == "Compacte tabel":
                    with st.container(key="maintenance_edit_button_toolbar"):
                        if st.button(
                            "✎ Bewerken",
                            key="maintenance_design_open_edit",
                            disabled=not selected_actie_id,
                            width="stretch",
                            type="secondary",
                            help="Geselecteerde rij bewerken",
                        ):
                            selected_choice = maintenance_action_choice_by_id(selected_actie_id)
                            if not selected_choice:
                                st.error(
                                    "Kon de geselecteerde onderhoudsactie niet koppelen "
                                    "aan het bewerkformulier."
                                )
                                return
                            st.session_state.show_maintenance_entry_form = False
                            st.session_state.show_maintenance_edit_form = True
                            st.session_state.maintenance_edit_choice = selected_choice
                            st.session_state.maintenance_delete_selected_id = ""
                            st.session_state.show_chain_swap_form = False
                            st.rerun()
                else:
                    st.empty()
            with action_cols[2]:
                if view_mode == "Compacte tabel":
                    with st.container(key="maintenance_delete_button_toolbar"):
                        if st.button(
                            "🗑︎ Verwijderen",
                            key="maintenance_design_prepare_delete",
                            disabled=not selected_actie_id,
                            width="stretch",
                            type="secondary",
                            help="Geselecteerde rij verwijderen",
                        ):
                            st.session_state.show_maintenance_entry_form = False
                            st.session_state.show_maintenance_edit_form = False
                            st.session_state.maintenance_edit_choice = ""
                            st.session_state.maintenance_delete_selected_id = selected_actie_id
                            st.session_state.show_chain_swap_form = False
                            st.session_state.maintenance_delete_confirm_nonce = (
                                st.session_state.get("maintenance_delete_confirm_nonce", 0) + 1
                            )
                            st.rerun()
                else:
                    st.empty()
            with action_cols[4]:
                with st.container(key="maintenance_chain_swap_button"):
                    if st.button(
                        "⛓ Kettingwissel",
                        key="maintenance_design_open_chain_swap",
                        width="stretch",
                        type="secondary",
                        help="Kettingwissel uitvoeren",
                    ):
                        reset_chain_swap_form_state()
                        st.session_state.show_chain_swap_form = True
                        st.session_state.show_maintenance_entry_form = False
                        st.session_state.show_maintenance_edit_form = False
                        st.session_state.maintenance_delete_selected_id = ""
                        st.rerun()
        with toolbar_right:
            view_cols = st.columns([1, 1])
            cards_active = view_mode == "Kaarten"
            table_active = view_mode == "Compacte tabel"
            with view_cols[0]:
                with st.container(
                    key=(
                        "maintenance_view_cards_active"
                        if cards_active
                        else "maintenance_view_cards_inactive"
                    )
                ):
                    if st.button(
                        "Kaarten",
                        key="maintenance_set_view_cards",
                        width="stretch",
                    ):
                        if not cards_active:
                            st.session_state["maintenance_actions_view_mode"] = "Kaarten"
                            st.rerun()
            with view_cols[1]:
                with st.container(
                    key=(
                        "maintenance_view_table_active"
                        if table_active
                        else "maintenance_view_table_inactive"
                    )
                ):
                    if st.button(
                        "Compacte tabel",
                        key="maintenance_set_view_table",
                        width="stretch",
                    ):
                        if not table_active:
                            st.session_state["maintenance_actions_view_mode"] = "Compacte tabel"
                            st.rerun()
    maintenance_perf_mark(perf, "werkbalk renderen")
    # Kettingwissel-formulier hoort onder de werkbalk, niet in de filters.
    if st.session_state.get("show_chain_swap_form", False):
        render_chain_swap_form(show_toggle=False)
        return
    if "_component_display_label" in table_df.columns:
        table_df["onderdeel"] = table_df["_component_display_label"]
    if table_df.empty:
        st.info("Geen onderhoudsacties voor deze filters.")
        return
    if len(table_df) == filter_source_count:
        st.caption(f"{len(table_df)} onderhoudsacties gevonden.")
    else:
        st.caption(
            f"{len(table_df)} van {filter_source_count} onderhoudsacties zichtbaar."
        )
    delete_actie_id = st.session_state.get(
        "maintenance_delete_selected_id",
        "",
    )
    if delete_actie_id:
        delete_choice = maintenance_action_choice_by_id(delete_actie_id)
        st.warning("Controleer de geselecteerde onderhoudsactie vóór verwijderen.")
        if delete_choice:
            st.code(delete_choice, language="text")
        else:
            st.code(delete_actie_id, language="text")
        confirm_key = (
            "confirm_delete_selected_maintenance_"
            + component_safe_key(delete_actie_id)
            + "_"
            + str(st.session_state.get("maintenance_delete_confirm_nonce", 0))
        )
        confirm_delete = st.checkbox(
            "Ik wil deze geselecteerde onderhoudsactie verwijderen",
            key=confirm_key,
        )
        c_delete_1, c_delete_2 = st.columns(2)
        with c_delete_1:
            if st.button(
                "🗑️ Verwijderen bevestigen",
                key="maintenance_design_confirm_delete",
                disabled=not confirm_delete,
                width="stretch",
            ):
                try:
                    row_idx, summary = clear_maintenance_action_row_by_id(
                        delete_actie_id
                    )
                    if row_idx is None:
                        st.error("Kon de geselecteerde onderhoudsactie niet vinden.")
                        return
                    log = run_maintenance_usage_update()
                    st.session_state.maintenance_feedback_message = (
                        "Onderhoudsactie verwijderd. Overzicht bijgewerkt."
                    )
                    st.session_state.maintenance_feedback_level = "success"
                    st.session_state.maintenance_feedback_details = (
                        f"Onderhoudsactie verwijderd op rij {row_idx}: {summary}\n\n{log}"
                    )
                    st.session_state.maintenance_delete_selected_id = ""
                    st.session_state.show_maintenance_entry_form = False
                    st.session_state.show_maintenance_edit_form = False
                    st.session_state.maintenance_edit_choice = ""
                    st.session_state.maintenance_delete_confirm_nonce = (
                        st.session_state.get("maintenance_delete_confirm_nonce", 0) + 1
                    )
                    st.rerun()
                except PermissionError:
                    st.error(
                        "Opslaan is mislukt: het onderhoudsbestand lijkt open te staan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Onderhoudsactie verwijderen is mislukt: {e}")
        with c_delete_2:
            if st.button(
                "Annuleren",
                key="maintenance_design_cancel_delete",
                width="stretch",
            ):
                st.session_state.maintenance_delete_selected_id = ""
                st.session_state.maintenance_delete_confirm_nonce = (
                    st.session_state.get("maintenance_delete_confirm_nonce", 0) + 1
                )
                st.rerun()
        return
    if (
        st.session_state.get("show_maintenance_entry_form", False)
        or st.session_state.get("show_maintenance_edit_form", False)
    ):
        return
    maintenance_perf_mark(perf, "voorbereiding voor weergave")
    if view_mode == "Kaarten":
        rb_action_render_rows(table_df)
        maintenance_perf_mark(perf, "kaarten renderen")
        render_maintenance_perf_log(perf)
        return
    maintenance_perf_mark(perf, "start compacte tabel")
    compact_df = table_df.reset_index(drop=True).copy()
    compact_df["_actie_visueel"] = compact_df["actie"].apply(
        lambda value: (
            maintenance_action_style(value)["icon"]
            + " "
            + maintenance_action_style(value)["label"]
            + " · "
            + str(value or "").strip()
        )
    )
    # onderhoud-compact-table-moment-columns-v1
    # Toon onderhoudsmomenten expliciet:
    # - Methode: Datum / Km-stand / Voor rit / Na rit
    # - Datum: berekende datum indien beschikbaar, anders handmatige datum
    # - Km-stand: berekende kmstand indien beschikbaar, anders handmatige kmstand
    # - FIT file: berekende_rit indien beschikbaar, anders de FIT-naam uit de oude rittekst
    compact_df["_methode_visueel"] = (
        compact_df["moment_type"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    compact_df["_datum_visueel"] = compact_df.apply(history_effective_date, axis=1)
    def maintenance_compact_km_text(row):
        for col in ["berekende_kmstand", "kmstand"]:
            value = pd.to_numeric(
                pd.Series([row.get(col)]),
                errors="coerce",
            ).iloc[0]
            if pd.notna(value):
                return f"{float(value):,.1f} km".replace(",", "X").replace(".", ",").replace("X", ".")
        return ""
    def maintenance_compact_fit_file(row):
        for col in ["berekende_rit", "rit"]:
            text = str(row.get(col, "") or "").strip()
            if not text or text.lower() in {"nan", "none", "nat", "-"}:
                continue
            matches = re.findall(
                r"([A-Za-z0-9_.-]+\.fit)",
                text,
                flags=re.IGNORECASE,
            )
            if matches:
                return Path(matches[-1]).name.strip()
            if text.lower().endswith(".fit"):
                return Path(text).name.strip()
        return ""
    compact_df["_km_visueel"] = compact_df.apply(
        maintenance_compact_km_text,
        axis=1,
    )
    compact_df["_fit_file_visueel"] = compact_df.apply(
        maintenance_compact_fit_file,
        axis=1,
    )
    rb_meta = rb_action_component_meta()
    compact_df["_rb_part"] = compact_df.apply(lambda r: " · ".join(x for x in rb_action_part_label(r, rb_meta)[1:3] if x), axis=1)
    compact_df["_rb_type"] = compact_df.apply(lambda r: rb_action_part_label(r, rb_meta)[0], axis=1)
    display_cols = ["_datum_visueel", "_rb_total_km", "_rb_since_km", "_actie_visueel", "_rb_type", "_rb_part", "notities", "_km_visueel", "_methode_visueel", "_fit_file_visueel", "controle"]
    display_cols = [col for col in display_cols if col in compact_df.columns]
    def style_compact_maintenance_row(row):
        actie_text = str(row.get("_actie_visueel", "") or "").lower()
        if "demontage" in actie_text or "demonteren" in actie_text:
            bg = "rgba(255, 237, 213, 0.88)"
            border = "#ea580c"
        elif "montage" in actie_text or "installeren" in actie_text:
            bg = "rgba(220, 252, 231, 0.88)"
            border = "#15803d"
        elif "verzorging" in actie_text or "schoon" in actie_text or "wax" in actie_text or "smeren" in actie_text:
            bg = "rgba(254, 249, 195, 0.90)"
            border = "#ca8a04"
        elif "bestelling" in actie_text or "bestel" in actie_text:
            bg = "rgba(243, 232, 255, 0.88)"
            border = "#7e22ce"
        elif "voorraad" in actie_text:
            bg = "rgba(219, 234, 254, 0.88)"
            border = "#2563eb"
        else:
            bg = "rgba(248, 250, 252, 0.92)"
            border = "#64748b"
        styles = []
        group_color = rb_action_group_color(compact_df.loc[row.name, "rotatiegroep"])
        for col in row.index:
            style = "background-color:#ffffff;color:#172033;"
            if col == "_actie_visueel":
                style = f"background-color:{bg};color:#172033;font-weight:700;"
            elif col == "_rb_part":
                style = f"background-color:rgba({int(group_color[1:3],16)},{int(group_color[3:5],16)},{int(group_color[5:7],16)},0.12);color:#172033;font-weight:700;"
            elif col in ["_rb_total_km", "_rb_since_km"]:
                style += "font-weight:700;"
            styles.append(style)
        return styles
    styled_compact_df = compact_df[display_cols].style.apply(
        style_compact_maintenance_row,
        axis=1,
    )
    maintenance_perf_mark(perf, "compacte tabel styling voorbereiden")
    event = st.dataframe(
        styled_compact_df,
        width="stretch",
        hide_index=True,
        key=rb_table_key,
        on_select="rerun",
        selection_mode="single-row",
        column_config={
            "_rb_total_km": st.column_config.NumberColumn("Totaal onderdeel", format="%.0f km", width="medium"),
            "_rb_since_km": st.column_config.NumberColumn("Sinds vorige actie", format="%.0f km", width="medium"),
            "_rb_type": st.column_config.TextColumn("Type", width="small"),
            "_rb_part": st.column_config.TextColumn("Onderdeel", width="medium"),
            "notities": st.column_config.TextColumn("Notitie", width="large"),
            "_rij": st.column_config.NumberColumn(
                "Rij",
                width="small",
            ),
            "actie_id": st.column_config.TextColumn(
                "ID",
                width="small",
            ),
            "_actie_visueel": st.column_config.TextColumn(
                "Actie",
                width="large",
            ),
            "_fiets_visueel": st.column_config.TextColumn(
                "Fiets",
                width="medium",
            ),
            "onderdeel": st.column_config.TextColumn(
                "Onderdeel",
                width="large",
            ),
            "_methode_visueel": st.column_config.TextColumn(
                "Methode",
                width="small",
            ),
            "_datum_visueel": st.column_config.TextColumn(
                "Datum",
                width="small",
            ),
            "_km_visueel": st.column_config.TextColumn(
                "Km-stand",
                width="small",
            ),
            "_fit_file_visueel": st.column_config.TextColumn(
                "FIT file",
                width="medium",
            ),
            "controle": st.column_config.TextColumn(
                "Controle",
                width="large",
            ),
        },
    )
    maintenance_perf_mark(perf, "compacte tabel renderen")
    st.caption(
        "Selecteer een rij in de compacte tabel. Daarna kun je bovenaan Bewerk of Wis gebruiken."
    )
    render_maintenance_perf_log(perf)
def render_maintenance_edit_form(show_toggle=True):
    options = load_maintenance_form_options()
    if show_toggle:
        show_form = st.toggle(
            "Bestaande onderhoudsactie bijwerken",
            key="show_maintenance_edit_form",
        )
    else:
        show_form = st.session_state.get("show_maintenance_edit_form", False)
    if not show_form:
        return
    action_options = maintenance_action_choices()
    if not action_options:
        st.info("Geen onderhoudsacties gevonden om bij te werken.")
        return
    with st.container(border=True):
        st.markdown("### ✏️ Onderhoudsactie bewerken")
        top_left, top_right = st.columns([2, 1])
        with top_left:
            action_choice = st.selectbox(
                "Onderhoudsactie",
                [""] + action_options,
                format_func=lambda value: (
                    "Kies onderhoudsactie"
                    if value == ""
                    else value
                ),
                key="maintenance_edit_choice",
            )
        row_data = get_maintenance_action_row_for_edit(action_choice)
        if row_data is None:
            st.info("Kies eerst een onderhoudsactie.")
            return
        actie_id = row_data["_actie_id"]
        key_suffix = actie_id.replace("-", "_")
        with top_right:
            st.caption(
                f"Actie-ID: {actie_id} · Excel-rij {row_data['_row_idx']}"
            )
        row = st.columns(5)
        with row[0]:
            action_values = options["acties"]
            current_action = str(row_data.get("actie", "") or "").strip()
            if current_action and current_action not in action_values:
                action_values = [current_action] + action_values
            action_index = (
                action_values.index(current_action)
                if current_action in action_values
                else 0
            )
            actie = st.selectbox(
                "Actie",
                action_values,
                index=action_index,
                key=f"maintenance_edit_actie_{key_suffix}",
            )
        with row[1]:
            fiets_options = [""] + options["fietsen"]
            current_fiets = str(row_data.get("fiets", "") or "").strip()
            if current_fiets and current_fiets not in fiets_options:
                fiets_options = ["", current_fiets] + options["fietsen"]
            fiets_index = (
                fiets_options.index(current_fiets)
                if current_fiets in fiets_options
                else 0
            )
            fiets = st.selectbox(
                "Fiets",
                fiets_options,
                index=fiets_index,
                format_func=lambda value: (
                    "Afleiden uit onderdeel"
                    if value == ""
                    else value
                ),
                key=f"maintenance_edit_fiets_{key_suffix}",
            )
        selected_fiets_id = choice_id_from_label(fiets)
        onderdeel_options = options["onderdelen"]
        if selected_fiets_id:
            component_fiets_map = options.get(
                "component_fiets_id_by_choice",
                {},
            )
            onderdeel_options = [
                option
                for option in onderdeel_options
                if component_fiets_map.get(option, "") in {
                    "",
                    selected_fiets_id,
                }
            ]
        current_onderdeel = str(row_data.get("onderdeel", "") or "").strip()
        if current_onderdeel and current_onderdeel not in onderdeel_options:
            onderdeel_options = [current_onderdeel] + onderdeel_options
        onderdeel_select_options = [""] + onderdeel_options
        onderdeel_index = (
            onderdeel_select_options.index(current_onderdeel)
            if current_onderdeel in onderdeel_select_options
            else 0
        )
        with row[2]:
            onderdeel = st.selectbox(
                "Onderdeel",
                onderdeel_select_options,
                index=onderdeel_index,
                format_func=lambda value: (
                    "Kies onderdeel"
                    if value == ""
                    else value
                ),
                key=f"maintenance_edit_onderdeel_{key_suffix}",
            )
        with row[3]:
            moment_options = options["moment_types"]
            current_moment = str(row_data.get("moment_type", "") or "").strip()
            if current_moment and current_moment not in moment_options:
                moment_options = [current_moment] + moment_options
            moment_index = (
                moment_options.index(current_moment)
                if current_moment in moment_options
                else 0
            )
            moment_type = st.selectbox(
                "Moment",
                moment_options,
                index=moment_index,
                key=f"maintenance_edit_moment_type_{key_suffix}",
            )
        datum = None
        rit = ""
        kmstand = None
        with row[4]:
            if moment_type == "Datum":
                current_date = pd.to_datetime(
                    row_data.get("datum"),
                    errors="coerce",
                )
                if pd.isna(current_date):
                    current_date_value = pd.Timestamp.today().date()
                else:
                    current_date_value = current_date.date()
                datum = st.date_input(
                    "Datum",
                    value=current_date_value,
                    key=f"maintenance_edit_datum_{key_suffix}",
                )
            elif moment_type in {"Voor rit", "Na rit"}:
                current_rit = str(row_data.get("rit", "") or "").strip()
                rit_options = [""] + options["ritten"]
                if current_rit and current_rit not in rit_options:
                    rit_options = ["", current_rit] + options["ritten"]
                rit_index = (
                    rit_options.index(current_rit)
                    if current_rit in rit_options
                    else 0
                )
                rit = st.selectbox(
                    "Rit",
                    rit_options,
                    index=rit_index,
                    format_func=lambda value: (
                        "Kies rit"
                        if value == ""
                        else value
                    ),
                    key=f"maintenance_edit_rit_{key_suffix}",
                )
            elif moment_type == "Km-stand":
                current_km = pd.to_numeric(
                    pd.Series([row_data.get("kmstand")]),
                    errors="coerce",
                ).iloc[0]
                if pd.isna(current_km):
                    current_km = 0.0
                kmstand = st.number_input(
                    "Km-stand",
                    min_value=0.0,
                    value=float(current_km),
                    step=1.0,
                    key=f"maintenance_edit_kmstand_{key_suffix}",
                )
            else:
                st.empty()
        component_summary = component_status_summary_for_form(onderdeel)
        if component_summary is not None:
            render_safe_html(
                f"""
                <div style="
                    margin: 0.35rem 0 0.75rem 0;
                    padding: 0.65rem 0.75rem;
                    border-radius: 0.75rem;
                    background: rgba(255, 255, 255, 0.88);
                    border: 1px solid rgba(17, 24, 39, 0.16);
                    color: #111827;
                    font-size: 0.92rem;
                    font-weight: 650;
                    line-height: 1.35;
                ">
                    {component_summary}
                </div>
                """
            )
        notities = st.text_area(
            "Notities",
            value=str(row_data.get("notities", "") or ""),
            key=f"maintenance_edit_notities_{key_suffix}",
            height=80,
        )
        c_submit, c_cancel = st.columns(2)
        with c_submit:
            submitted = st.button(
                "💾 Onderhoudsactie bijwerken",
                key=f"maintenance_edit_submit_{key_suffix}",
                use_container_width=True,
            )
        with c_cancel:
            if st.button(
                "↩️ Annuleren",
                key=f"maintenance_edit_cancel_{key_suffix}",
                use_container_width=True,
            ):
                st.session_state.show_maintenance_edit_form = False
                st.session_state.maintenance_delete_selected_id = ""
                st.rerun()
        if submitted:
            if not actie:
                st.error("Kies een actie.")
                return
            if not onderdeel:
                st.error("Kies een onderdeel.")
                return
            if not moment_type:
                st.error("Kies een moment.")
                return
            if moment_type in {"Voor rit", "Na rit"} and not rit:
                st.error("Kies een rit.")
                return
            try:
                row_idx = update_maintenance_action_row(
                    actie_id=actie_id,
                    actie=actie,
                    fiets=fiets,
                    onderdeel=onderdeel,
                    moment_type=moment_type,
                    datum=datum,
                    rit=rit,
                    kmstand=kmstand,
                    notities=notities,
                )
                log = run_maintenance_usage_update()
                st.session_state.refresh_success = True
                st.session_state.refresh_log = (
                    f"Onderhoudsactie bijgewerkt op Excel-rij {row_idx}.\n\n{log}"
                )
                st.session_state.show_maintenance_entry_form = False
                st.session_state.show_maintenance_edit_form = False
                st.session_state.maintenance_delete_selected_id = ""
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het onderhoudsbestand niet opslaan. "
                    "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                )
            except Exception as e:
                st.error(f"Onderhoudsactie bijwerken is mislukt: {e}")
def render_maintenance_entry_form(show_toggle=True):
    options = load_maintenance_form_options()
    if show_toggle:
        show_form = st.toggle(
            "Nieuwe onderhoudsactie toevoegen",
            key="show_maintenance_entry_form",
        )
    else:
        show_form = st.session_state.get("show_maintenance_entry_form", False)
    if not show_form:
        return
    with st.container(border=True):
        st.markdown("### ➕ Nieuwe onderhoudsactie toevoegen")
        row = st.columns(5)
        with row[0]:
            actie = st.selectbox(
                "Actie",
                options["acties"],
                key="maintenance_form_actie",
            )
        with row[1]:
            fiets = st.selectbox(
                "Fiets",
                [""] + options["fietsen"],
                format_func=lambda value: (
                    "Afleiden uit onderdeel"
                    if value == ""
                    else value
                ),
                key="maintenance_form_fiets",
            )
        selected_fiets_id = choice_id_from_label(fiets)
        onderdeel_options = options["onderdelen"]
        if selected_fiets_id:
            component_fiets_map = options.get(
                "component_fiets_id_by_choice",
                {},
            )
            onderdeel_options = [
                option
                for option in onderdeel_options
                if component_fiets_map.get(option, "") in {
                    "",
                    selected_fiets_id,
                }
            ]
        onderdeel_select_options = [""] + onderdeel_options
        if (
            st.session_state.get("maintenance_form_onderdeel")
            not in onderdeel_select_options
        ):
            st.session_state.maintenance_form_onderdeel = ""
        with row[2]:
            onderdeel = st.selectbox(
                "Onderdeel",
                onderdeel_select_options,
                format_func=lambda value: (
                    "Kies onderdeel"
                    if value == ""
                    else value
                ),
                key="maintenance_form_onderdeel",
            )
        with row[3]:
            moment_type = st.selectbox(
                "Moment",
                options["moment_types"],
                key="maintenance_form_moment_type",
            )
        datum = None
        rit = ""
        kmstand = None
        with row[4]:
            if moment_type == "Datum":
                datum = st.date_input(
                    "Datum",
                    value=pd.Timestamp.today().date(),
                    key="maintenance_form_datum",
                )
            elif moment_type in {"Voor rit", "Na rit"}:
                rit = st.selectbox(
                    "Rit",
                    [""] + options["ritten"],
                    format_func=lambda value: (
                        "Kies rit"
                        if value == ""
                        else value
                    ),
                    key="maintenance_form_rit",
                )
            elif moment_type == "Km-stand":
                kmstand = st.number_input(
                    "Km-stand",
                    min_value=0.0,
                    value=0.0,
                    step=1.0,
                    key="maintenance_form_kmstand",
                )
            else:
                st.empty()
        component_summary = component_status_summary_for_form(onderdeel)
        if component_summary is not None:
            render_safe_html(
                f"""
                <div style="
                    margin: 0.35rem 0 0.75rem 0;
                    padding: 0.65rem 0.75rem;
                    border-radius: 0.75rem;
                    background: rgba(255, 255, 255, 0.88);
                    border: 1px solid rgba(17, 24, 39, 0.16);
                    color: #111827;
                    font-size: 0.92rem;
                    font-weight: 650;
                    line-height: 1.35;
                ">
                    {component_summary}
                </div>
                """
            )
        notities = st.text_area(
            "Notities",
            key="maintenance_form_notities",
            height=80,
        )
        c_submit, c_cancel = st.columns(2)
        with c_submit:
            submitted = st.button(
                "💾 Onderhoudsactie opslaan",
                key="maintenance_form_submit",
                use_container_width=True,
            )
        with c_cancel:
            if st.button(
                "↩️ Annuleren",
                key="maintenance_form_cancel",
                use_container_width=True,
            ):
                st.session_state.show_maintenance_entry_form = False
                st.session_state.maintenance_delete_selected_id = ""
                st.rerun()
        if submitted:
            if not actie:
                st.error("Kies een actie.")
                return
            if not onderdeel:
                st.error("Kies een onderdeel.")
                return
            if not moment_type:
                st.error("Kies een moment.")
                return
            if moment_type in {"Voor rit", "Na rit"} and not rit:
                st.error("Kies een rit.")
                return
            try:
                action_id = append_maintenance_log_row(
                    actie=actie,
                    fiets=fiets,
                    onderdeel=onderdeel,
                    moment_type=moment_type,
                    datum=datum,
                    rit=rit,
                    kmstand=kmstand,
                    notities=notities,
                )
                log = run_maintenance_usage_update()
                st.session_state.refresh_success = True
                st.session_state.refresh_log = (
                    f"Onderhoudsactie toegevoegd: {action_id}\n\n{log}"
                )
                st.session_state.show_maintenance_entry_form = False
                st.session_state.show_maintenance_edit_form = False
                st.session_state.maintenance_delete_selected_id = ""
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het onderhoudsbestand niet opslaan. "
                    "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                )
            except Exception as e:
                st.error(f"Onderhoudsactie opslaan is mislukt: {e}")
def chain_status_summary_for_form(ketting_choice):
    component_id = choice_id_from_label(ketting_choice)
    if not component_id:
        return None
    component_usage = load_maintenance_data()
    if component_usage is None or component_usage.empty:
        return None
    if "component_id" not in component_usage.columns:
        return None
    chain_rows = component_usage[
        component_usage["component_id"]
        .fillna("")
        .astype(str)
        .str.strip()
        .eq(component_id)
    ].copy()
    if chain_rows.empty:
        return None
    row = chain_rows.iloc[0]
    def format_km(value):
        value = pd.to_numeric(
            pd.Series([value]),
            errors="coerce",
        ).iloc[0]
        if pd.isna(value):
            return "—"
        return f"{float(value):.0f} km"
    def format_wear(value):
        value = pd.to_numeric(
            pd.Series([value]),
            errors="coerce",
        ).iloc[0]
        if pd.isna(value):
            return "geen eerdere meting"
        if float(value) <= 0:
            return "< 0,50% rek"
        return f"{float(value):.2f}% rek".replace(".", ",")
    check_text, _ = chain_check_text_and_color(row)
    status = str(row.get("status_berekend", "")).strip() or "—"
    totaal_km = format_km(row.get("km_totaal_in_gebruik"))
    sinds_check = format_km(row.get("km_sinds_laatste_slijtagemeting"))
    laatste_rek = format_wear(row.get("laatste_slijtage_percentage"))
    return {
        "status": status,
        "totaal_km": totaal_km,
        "sinds_check": sinds_check,
        "laatste_rek": laatste_rek,
        "check_text": check_text,
    }
def render_chain_wear_management_table(show_toggle=True):
    if show_toggle:
        show_table = st.toggle(
            "Kettingmetingen beheren",
            key="show_chain_wear_management_table",
        )
        if not show_table:
            return
    df = load_maintenance_input_sheet("ketting_slijtage_metingen")
    df = apply_global_maintenance_fiets_filter(df)
    if df is None or df.empty:
        with st.container(border=True):
            st.info("Nog geen kettingmetingen gevonden.")
            if st.button(
                "Nieuwe kettingmeting toevoegen",
                key="chain_wear_table_open_new_empty",
                use_container_width=True,
            ):
                st.session_state.show_chain_wear_entry_form = True
                st.session_state.show_chain_wear_edit_form = False
                st.session_state.chain_wear_delete_selected_id = ""
                st.rerun()
        return
    table_df = df.copy()
    table_df["_rij"] = table_df.index + 2
    for col in [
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
    ]:
        if col not in table_df.columns:
            table_df[col] = ""
    table_df["meting_id"] = (
        table_df["meting_id"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    table_df = table_df[
        table_df["meting_id"].ne("")
    ].copy()
    if table_df.empty:
        with st.container(border=True):
            st.info("Nog geen kettingmetingen gevonden.")
            if st.button(
                "Nieuwe kettingmeting toevoegen",
                key="chain_wear_table_open_new_no_rows",
                use_container_width=True,
            ):
                st.session_state.show_chain_wear_entry_form = True
                st.rerun()
        return
    table_df = table_df.sort_values(
        "_rij",
        ascending=False,
    ).reset_index(drop=True)
    display_cols = [
        "_rij",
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
    ]
    display_cols = [
        col for col in display_cols
        if col in table_df.columns
    ]
    with st.container(border=True):
        st.markdown("**Kettingmetingen**")
        table_df = enrich_management_table_with_component_filters(
            table_df,
            component_column="ketting",
        )
        table_df = apply_management_filter_controls(
            table_df,
            key_prefix="chain_wear_management",
        )
        if "_component_display_label" in table_df.columns:
            table_df["ketting"] = table_df["_component_display_label"]
        if table_df.empty:
            st.info("Geen kettingmetingen voor deze filters.")
            return
        st.caption(f"{len(table_df)} kettingmetingen gevonden.")
        display_cols = [
            "_rij",
            "meting_id",
            "rotatiegroep",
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
        ]
        display_cols = [
            col for col in display_cols
            if col in table_df.columns
        ]
        event = st.dataframe(
            table_df[display_cols],
            width="stretch",
            hide_index=True,
            key="chain_wear_management_dataframe",
            on_select="rerun",
            selection_mode="single-row",
            column_config={
                "_rij": st.column_config.NumberColumn(
                    "Rij",
                    width="small",
                ),
                "meting_id": st.column_config.TextColumn(
                    "ID",
                    width="small",
                ),
                "rotatiegroep": st.column_config.TextColumn(
                    "Rotatiegroep",
                    width="small",
                ),
                "fiets": st.column_config.TextColumn(
                    "Fiets",
                    width="medium",
                ),
                "ketting": st.column_config.TextColumn(
                    "Ketting",
                    width="large",
                ),
                "moment_type": st.column_config.TextColumn(
                    "Moment",
                    width="small",
                ),
                "datum": st.column_config.DatetimeColumn(
                    "Datum",
                    format="DD-MM-YYYY",
                    width="small",
                ),
                "rit": st.column_config.TextColumn(
                    "Rit",
                    width="medium",
                ),
                "kmstand": st.column_config.NumberColumn(
                    "Km-stand",
                    format="%.1f km",
                    width="small",
                ),
                "berekende_datum": st.column_config.DatetimeColumn(
                    "Berekende datum",
                    format="DD-MM-YYYY HH:mm",
                    width="medium",
                ),
                "berekende_rit": st.column_config.TextColumn(
                    "Berekende rit",
                    width="medium",
                ),
                "berekende_kmstand": st.column_config.NumberColumn(
                    "Berekende km",
                    format="%.1f km",
                    width="small",
                ),
                "slijtage_percentage": st.column_config.NumberColumn(
                    "Rek",
                    format="%.2f%%",
                    width="small",
                ),
                "meetmethode": st.column_config.TextColumn(
                    "Meetmethode",
                    width="medium",
                ),
                "controle": st.column_config.TextColumn(
                    "Controle",
                    width="large",
                ),
                "notities": st.column_config.TextColumn(
                    "Notities",
                    width="large",
                ),
            },
        )
        selected_rows = []
        try:
            selected_rows = event.selection.rows
        except AttributeError:
            try:
                selected_rows = event["selection"]["rows"]
            except Exception:
                selected_rows = []
        selected_meting_id = ""
        if selected_rows:
            selected_index = selected_rows[0]
            table_df_for_selection = table_df.reset_index(drop=True)
            if 0 <= selected_index < len(table_df_for_selection):
                selected_meting_id = str(
                    table_df_for_selection.iloc[selected_index]["meting_id"]
                ).strip()
            else:
                selected_meting_id = ""
        if (
            selected_meting_id
            and st.session_state.get("show_chain_wear_edit_form", False)
            and choice_id_from_label(
                st.session_state.get("chain_wear_edit_choice", "")
            ) != selected_meting_id
        ):
            selected_choice = chain_wear_measurement_choice_by_id(selected_meting_id)
            if selected_choice:
                st.session_state.chain_wear_edit_choice = selected_choice
        elif (
            not selected_meting_id
            and st.session_state.get("show_chain_wear_edit_form", False)
        ):
            st.session_state.show_chain_wear_edit_form = False
            st.session_state.chain_wear_edit_choice = ""
        if (
            selected_meting_id
            and st.session_state.get("chain_wear_delete_selected_id", "")
            and st.session_state.get("chain_wear_delete_selected_id", "") != selected_meting_id
        ):
            st.session_state.chain_wear_delete_selected_id = selected_meting_id
            st.session_state.confirm_delete_selected_chain_wear = False
        elif (
            not selected_meting_id
            and st.session_state.get("chain_wear_delete_selected_id", "")
        ):
            st.session_state.chain_wear_delete_selected_id = ""
            st.session_state.confirm_delete_selected_chain_wear = False
        if selected_meting_id:
            st.caption(f"Geselecteerde kettingmeting: {selected_meting_id}")
        else:
            st.caption("Selecteer een kettingmeting om te bewerken of verwijderen.")
        c1, c2, c3 = st.columns(3)
        with c1:
            if st.button(
                "➕ Nieuwe kettingmeting toevoegen",
                key="chain_wear_table_open_new",
                use_container_width=True,
            ):
                reset_chain_wear_entry_form_state()
                st.session_state.show_chain_wear_entry_form = True
                st.session_state.show_chain_wear_edit_form = False
                st.session_state.chain_wear_delete_selected_id = ""
                st.rerun()
        with c2:
            if st.button(
                "✏️ Geselecteerde kettingmeting bewerken",
                key="chain_wear_table_open_edit",
                disabled=not selected_meting_id,
                use_container_width=True,
            ):
                selected_choice = chain_wear_measurement_choice_by_id(
                    selected_meting_id
                )
                if not selected_choice:
                    st.error(
                        "Kon de geselecteerde kettingmeting niet koppelen "
                        "aan het bewerkformulier."
                    )
                    return
                st.session_state.show_chain_wear_edit_form = True
                st.session_state.chain_wear_edit_choice = selected_choice
                st.rerun()
        with c3:
            if st.button(
                "🗑️ Geselecteerde kettingmeting verwijderen",
                key="chain_wear_table_prepare_delete",
                disabled=not selected_meting_id,
                use_container_width=True,
            ):
                st.session_state.show_chain_wear_entry_form = False
                st.session_state.show_chain_wear_edit_form = False
                st.session_state.chain_wear_edit_choice = ""
                st.session_state.chain_wear_delete_selected_id = selected_meting_id
                st.session_state.confirm_delete_selected_chain_wear = False
                st.rerun()
        delete_meting_id = st.session_state.get(
            "chain_wear_delete_selected_id",
            "",
        )
        if delete_meting_id:
            delete_choice = chain_wear_measurement_choice_by_id(delete_meting_id)
            st.warning("Controleer de geselecteerde kettingmeting vóór verwijderen.")
            if delete_choice:
                st.code(delete_choice, language="text")
            else:
                st.code(delete_meting_id, language="text")
            confirm_delete = st.checkbox(
                "Ik wil deze geselecteerde kettingmeting verwijderen",
                key="confirm_delete_selected_chain_wear",
            )
            c_delete_1, c_delete_2 = st.columns(2)
            with c_delete_1:
                if st.button(
                    "🗑️ Verwijderen bevestigen",
                    key="chain_wear_table_confirm_delete",
                    disabled=not confirm_delete,
                    use_container_width=True,
                ):
                    try:
                        row_idx, summary = clear_chain_wear_measurement_row_by_id(
                            delete_meting_id
                        )
                        if row_idx is None:
                            st.info(summary)
                            return
                        log = run_maintenance_usage_update()
                        st.session_state.refresh_success = True
                        st.session_state.refresh_log = (
                            f"Kettingmeting verwijderd uit Excel-rij {row_idx}\n"
                            f"{summary}\n\n{log}"
                        )
                        st.session_state.chain_wear_delete_selected_id = ""
                        st.session_state.open_recent_maintenance_input_after_rerun = True
                        st.session_state.recent_maintenance_input_tab = "Kettingmetingen"
                        st.rerun()
                    except PermissionError:
                        st.error(
                            "Kon het onderhoudsbestand niet opslaan. "
                            "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                        )
                    except Exception as e:
                        st.error(f"Kettingmeting verwijderen is mislukt: {e}")
            with c_delete_2:
                if st.button(
                    "↩️ Verwijderen annuleren",
                    key="chain_wear_table_cancel_delete",
                    use_container_width=True,
                ):
                    st.session_state.chain_wear_delete_selected_id = ""
                    st.rerun()
def render_chain_wear_edit_form(show_toggle=True):
    options = load_maintenance_form_options()
    if show_toggle:
        show_form = st.toggle(
            "Bestaande kettingmeting bijwerken",
            key="show_chain_wear_edit_form",
        )
    else:
        show_form = st.session_state.get("show_chain_wear_edit_form", False)
    if not show_form:
        return
    measurement_options = chain_wear_measurement_choices()
    if not measurement_options:
        st.info("Geen kettingmetingen gevonden om bij te werken.")
        return
    with st.container(border=True):
        st.markdown("### ✏️ Kettingmeting bewerken")
        top_left, top_right = st.columns([2, 1])
        with top_left:
            measurement_choice = st.selectbox(
                "Kettingmeting",
                [""] + measurement_options,
                format_func=lambda value: (
                    "Kies kettingmeting"
                    if value == ""
                    else value
                ),
                key="chain_wear_edit_choice",
            )
        row_data = get_chain_wear_measurement_row_for_edit(measurement_choice)
        if row_data is None:
            st.info("Kies eerst een kettingmeting.")
            return
        meting_id = row_data["_meting_id"]
        key_suffix = meting_id.replace("-", "_")
        with top_right:
            st.caption(
                f"Meting-ID: {meting_id} · Excel-rij {row_data['_row_idx']}"
            )
        row = st.columns(6)
        with row[0]:
            fiets_options = [""] + options["fietsen"]
            current_fiets = str(row_data.get("fiets", "") or "").strip()
            fiets_index = (
                fiets_options.index(current_fiets)
                if current_fiets in fiets_options
                else 0
            )
            fiets = st.selectbox(
                "Fiets",
                fiets_options,
                index=fiets_index,
                format_func=lambda value: (
                    "Afleiden uit ketting"
                    if value == ""
                    else value
                ),
                key=f"chain_wear_edit_fiets_{key_suffix}",
            )
        selected_fiets_id = choice_id_from_label(fiets)
        ketting_options = options["kettingen"]
        if selected_fiets_id:
            chain_fiets_map = options.get(
                "chain_fiets_id_by_choice",
                {},
            )
            ketting_options = [
                option
                for option in ketting_options
                if chain_fiets_map.get(option, "") in {
                    "",
                    selected_fiets_id,
                }
            ]
        current_ketting = str(row_data.get("ketting", "") or "").strip()
        if current_ketting and current_ketting not in ketting_options:
            ketting_options = [current_ketting] + ketting_options
        ketting_select_options = [""] + ketting_options
        ketting_index = (
            ketting_select_options.index(current_ketting)
            if current_ketting in ketting_select_options
            else 0
        )
        with row[1]:
            ketting = st.selectbox(
                "Ketting",
                ketting_select_options,
                index=ketting_index,
                format_func=lambda value: (
                    "Kies ketting"
                    if value == ""
                    else value
                ),
                key=f"chain_wear_edit_ketting_{key_suffix}",
            )
        def format_wear_option(value):
            if value == "0.00":
                return "< 0,50% rek"
            if value == "0.50":
                return "0,50% rek bereikt"
            if value == "0.75":
                return "0,75% rek bereikt"
            return str(value)
        current_wear_raw = row_data.get("slijtage_percentage", "")
        current_wear = str(current_wear_raw).strip()
        if current_wear in {"0", "0.0"}:
            current_wear = "0.00"
        elif current_wear in {"0.5"}:
            current_wear = "0.50"
        elif current_wear in {"0.75"}:
            current_wear = "0.75"
        wear_options = options["slijtage_values"]
        wear_index = (
            wear_options.index(current_wear)
            if current_wear in wear_options
            else 0
        )
        with row[2]:
            slijtage_percentage = st.selectbox(
                "Rek/slijtage",
                wear_options,
                index=wear_index,
                format_func=format_wear_option,
                key=f"chain_wear_edit_slijtage_{key_suffix}",
            )
        with row[3]:
            method_options = options["meetmethodes"]
            current_method = str(row_data.get("meetmethode", "") or "").strip()
            method_index = (
                method_options.index(current_method)
                if current_method in method_options
                else 0
            )
            meetmethode = st.selectbox(
                "Meetmethode",
                method_options,
                index=method_index,
                key=f"chain_wear_edit_meetmethode_{key_suffix}",
            )
        with row[4]:
            moment_options = options["moment_types"]
            current_moment = str(row_data.get("moment_type", "") or "").strip()
            moment_index = (
                moment_options.index(current_moment)
                if current_moment in moment_options
                else 0
            )
            moment_type = st.selectbox(
                "Moment",
                moment_options,
                index=moment_index,
                key=f"chain_wear_edit_moment_type_{key_suffix}",
            )
        datum = None
        rit = ""
        kmstand = None
        with row[5]:
            if moment_type == "Datum":
                current_date = pd.to_datetime(
                    row_data.get("datum"),
                    errors="coerce",
                )
                if pd.isna(current_date):
                    current_date_value = pd.Timestamp.today().date()
                else:
                    current_date_value = current_date.date()
                datum = st.date_input(
                    "Datum",
                    value=current_date_value,
                    key=f"chain_wear_edit_datum_{key_suffix}",
                )
            elif moment_type in {"Voor rit", "Na rit"}:
                current_rit = str(row_data.get("rit", "") or "").strip()
                rit_options = [""] + options["ritten"]
                if current_rit and current_rit not in rit_options:
                    rit_options = ["", current_rit] + options["ritten"]
                rit_index = (
                    rit_options.index(current_rit)
                    if current_rit in rit_options
                    else 0
                )
                rit = st.selectbox(
                    "Rit",
                    rit_options,
                    index=rit_index,
                    format_func=lambda value: (
                        "Kies rit"
                        if value == ""
                        else value
                    ),
                    key=f"chain_wear_edit_rit_{key_suffix}",
                )
            elif moment_type == "Km-stand":
                current_km = pd.to_numeric(
                    pd.Series([row_data.get("kmstand")]),
                    errors="coerce",
                ).iloc[0]
                if pd.isna(current_km):
                    current_km = 0.0
                kmstand = st.number_input(
                    "Km-stand",
                    min_value=0.0,
                    value=float(current_km),
                    step=1.0,
                    key=f"chain_wear_edit_kmstand_{key_suffix}",
                )
            else:
                st.empty()
        notities = st.text_area(
            "Notities",
            value=str(row_data.get("notities", "") or ""),
            key=f"chain_wear_edit_notities_{key_suffix}",
            height=80,
        )
        c_submit, c_cancel = st.columns(2)
        with c_submit:
            submitted = st.button(
                "💾 Kettingmeting bijwerken",
                key=f"chain_wear_edit_submit_{key_suffix}",
                use_container_width=True,
            )
        with c_cancel:
            if st.button(
                "↩️ Annuleren",
                key=f"chain_wear_edit_cancel_{key_suffix}",
                use_container_width=True,
            ):
                st.session_state.show_chain_wear_edit_form = False
                st.session_state.chain_wear_delete_selected_id = ""
                st.rerun()
        if submitted:
            if not ketting:
                st.error("Kies een ketting.")
                return
            if not moment_type:
                st.error("Kies een moment.")
                return
            if moment_type in {"Voor rit", "Na rit"} and not rit:
                st.error("Kies een rit.")
                return
            if not slijtage_percentage:
                st.error("Kies een rek/slijtagewaarde.")
                return
            if not meetmethode:
                st.error("Kies een meetmethode.")
                return
            try:
                row_idx = update_chain_wear_measurement_row(
                    meting_id=meting_id,
                    fiets=fiets,
                    ketting=ketting,
                    moment_type=moment_type,
                    datum=datum,
                    rit=rit,
                    kmstand=kmstand,
                    slijtage_percentage=slijtage_percentage,
                    meetmethode=meetmethode,
                    notities=notities,
                )
                log = run_maintenance_usage_update()
                st.session_state.refresh_success = True
                st.session_state.refresh_log = (
                    f"Kettingmeting bijgewerkt op Excel-rij {row_idx}.\n\n{log}"
                )
                st.session_state.show_chain_wear_entry_form = False
                st.session_state.show_chain_wear_edit_form = False
                st.session_state.chain_wear_delete_selected_id = ""
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het onderhoudsbestand niet opslaan. "
                    "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                )
            except Exception as e:
                st.error(f"Kettingmeting bijwerken is mislukt: {e}")
def render_chain_wear_entry_form(show_toggle=True):
    options = load_maintenance_form_options()
    def format_wear_option(value):
        if value == "0.00":
            return "< 0,50% rek"
        if value == "0.50":
            return "0,50% rek bereikt"
        if value == "0.75":
            return "0,75% rek bereikt"
        return str(value)
    if show_toggle:
        show_form = st.toggle(
            "Nieuwe kettingmeting toevoegen",
            key="show_chain_wear_entry_form",
        )
    else:
        show_form = st.session_state.get("show_chain_wear_entry_form", False)
    if not show_form:
        return
    with st.container(border=True):
        st.markdown("### ➕ Nieuwe kettingmeting toevoegen")
        row = st.columns(6)
        with row[0]:
            fiets = st.selectbox(
                "Fiets",
                [""] + options["fietsen"],
                format_func=lambda value: (
                    "Afleiden uit ketting"
                    if value == ""
                    else value
                ),
                key="chain_wear_form_fiets",
            )
        selected_fiets_id = choice_id_from_label(fiets)
        ketting_options = options["kettingen"]
        if selected_fiets_id:
            chain_fiets_map = options.get(
                "chain_fiets_id_by_choice",
                {},
            )
            ketting_options = [
                option
                for option in ketting_options
                if chain_fiets_map.get(option, "") in {
                    "",
                    selected_fiets_id,
                }
            ]
        ketting_select_options = [""] + ketting_options
        if (
            st.session_state.get("chain_wear_form_ketting")
            not in ketting_select_options
        ):
            st.session_state.chain_wear_form_ketting = ""
        with row[1]:
            ketting = st.selectbox(
                "Ketting",
                ketting_select_options,
                format_func=lambda value: (
                    "Kies ketting"
                    if value == ""
                    else value
                ),
                key="chain_wear_form_ketting",
            )
        with row[2]:
            slijtage_percentage = st.selectbox(
                "Rek/slijtage",
                options["slijtage_values"],
                format_func=format_wear_option,
                key="chain_wear_form_slijtage_percentage",
            )
        with row[3]:
            meetmethode = st.selectbox(
                "Meetmethode",
                options["meetmethodes"],
                key="chain_wear_form_meetmethode",
            )
        with row[4]:
            moment_type = st.selectbox(
                "Moment",
                options["moment_types"],
                key="chain_wear_form_moment_type",
            )
        datum = None
        rit = ""
        kmstand = None
        with row[5]:
            if moment_type == "Datum":
                datum = st.date_input(
                    "Datum",
                    value=pd.Timestamp.today().date(),
                    key="chain_wear_form_datum",
                )
            elif moment_type in {"Voor rit", "Na rit"}:
                rit = st.selectbox(
                    "Rit",
                    [""] + options["ritten"],
                    format_func=lambda value: (
                        "Kies rit"
                        if value == ""
                        else value
                    ),
                    key="chain_wear_form_rit",
                )
            elif moment_type == "Km-stand":
                kmstand = st.number_input(
                    "Km-stand",
                    min_value=0.0,
                    value=0.0,
                    step=1.0,
                    key="chain_wear_form_kmstand",
                )
            else:
                st.empty()
        chain_summary = chain_status_summary_for_form(ketting)
        if chain_summary is not None:
            summary_text = " · ".join(
                [
                    f"Status: {chain_summary['status']}",
                    f"Totaal: {chain_summary['totaal_km']}",
                    f"Laatste rek: {chain_summary['laatste_rek']}",
                    f"Sinds check: {chain_summary['sinds_check']}",
                    chain_summary["check_text"],
                ]
            )
            render_safe_html(
                f"""
                <div style="
                    margin: 0.35rem 0 0.75rem 0;
                    padding: 0.65rem 0.75rem;
                    border-radius: 0.75rem;
                    background: rgba(255, 255, 255, 0.88);
                    border: 1px solid rgba(17, 24, 39, 0.16);
                    color: #111827;
                    font-size: 0.92rem;
                    font-weight: 650;
                    line-height: 1.35;
                ">
                    {summary_text}
                </div>
                """
            )
        notities = st.text_area(
            "Notities",
            key="chain_wear_form_notities",
            height=80,
        )
        c_submit, c_cancel = st.columns(2)
        with c_submit:
            submitted = st.button(
                "💾 Kettingmeting opslaan",
                key="chain_wear_form_submit",
                use_container_width=True,
            )
        with c_cancel:
            if st.button(
                "↩️ Annuleren",
                key="chain_wear_form_cancel",
                use_container_width=True,
            ):
                st.session_state.show_chain_wear_entry_form = False
                st.session_state.chain_wear_delete_selected_id = ""
                st.rerun()
        if submitted:
            if not ketting:
                st.error("Kies een ketting.")
                return
            if not moment_type:
                st.error("Kies een moment.")
                return
            if moment_type in {"Voor rit", "Na rit"} and not rit:
                st.error("Kies een rit.")
                return
            if not slijtage_percentage:
                st.error("Kies een rek/slijtagewaarde.")
                return
            if not meetmethode:
                st.error("Kies een meetmethode.")
                return
            try:
                meting_id = append_chain_wear_measurement_row(
                    fiets=fiets,
                    ketting=ketting,
                    moment_type=moment_type,
                    datum=datum,
                    rit=rit,
                    kmstand=kmstand,
                    slijtage_percentage=slijtage_percentage,
                    meetmethode=meetmethode,
                    notities=notities,
                )
                log = run_maintenance_usage_update()
                st.session_state.refresh_success = True
                st.session_state.refresh_log = (
                    f"Kettingmeting toegevoegd: {meting_id}\n\n{log}"
                )
                st.session_state.show_chain_wear_entry_form = False
                st.session_state.show_chain_wear_edit_form = False
                st.session_state.chain_wear_delete_selected_id = ""
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het onderhoudsbestand niet opslaan. "
                    "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                )
            except Exception as e:
                st.error(f"Kettingmeting opslaan is mislukt: {e}")
def clean_swap_text(value):
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()
def component_choice_label_from_usage_row(row):
    component_id = clean_swap_text(row.get("component_id"))
    weergavenaam = clean_swap_text(row.get("weergavenaam"))
    if not component_id:
        return ""
    label = weergavenaam or clean_swap_text(row.get("onderdeel")) or "Onderdeel"
    return f"{label} ({component_id})"
def prepare_chain_swap_components():
    component_usage = load_maintenance_data()
    if component_usage is None or component_usage.empty:
        return pd.DataFrame()
    usage = component_usage.copy()
    for col in [
        "component_id",
        "weergavenaam",
        "onderdeel",
        "soort_onderdeel",
        "rotatiegroep",
        "status_berekend",
        "huidige_fiets",
        "fiets_component",
    ]:
        if col not in usage.columns:
            usage[col] = ""
        usage[col] = (
            usage[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
    usage = usage[usage["component_id"].ne("")].copy()
    usage["choice_label"] = usage.apply(
        component_choice_label_from_usage_row,
        axis=1,
    )
    usage["effective_fiets"] = usage["huidige_fiets"].where(
        usage["huidige_fiets"].ne(""),
        usage["fiets_component"],
    )
    return usage
def chain_swap_options_by_filter(
    usage,
    soort_onderdeel,
    fiets="",
    rotatiegroep="",
    exclude_component_ids=None,
):
    exclude_component_ids = set(exclude_component_ids or [])
    filtered = usage[
        usage["soort_onderdeel"].eq(soort_onderdeel)
    ].copy()
    if fiets:
        filtered = filtered[
            filtered["effective_fiets"].eq(fiets)
            | filtered["fiets_component"].eq(fiets)
        ].copy()
    if rotatiegroep:
        filtered = filtered[
            filtered["rotatiegroep"].eq(rotatiegroep)
        ].copy()
    if exclude_component_ids:
        filtered = filtered[
            ~filtered["component_id"].isin(exclude_component_ids)
        ].copy()
    return (
        filtered["choice_label"]
        .dropna()
        .astype(str)
        .str.strip()
        .loc[lambda values: values.ne("")]
        .tolist()
    )
def chain_swap_row_by_choice(usage, choice):
    component_id = choice_id_from_label(choice)
    if not component_id:
        return None
    match = usage[usage["component_id"].eq(component_id)]
    if match.empty:
        return None
    return match.iloc[0].to_dict()
def first_empty_maintenance_log_row(ws, header_to_col):
    input_columns = [
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "notities",
    ]
    for row_idx in range(2, ws.max_row + 2):
        has_value = False
        for column_name in input_columns:
            col_idx = header_to_col.get(column_name)
            if col_idx is None:
                continue
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is not None and str(value).strip():
                has_value = True
                break
        if not has_value:
            return row_idx
    return ws.max_row + 1
def append_chain_swap_maintenance_actions(
    actions,
    fiets,
    moment_type,
    datum=None,
    rit="",
    kmstand=None,
    notities="",
):
    wb = load_workbook(MAINTENANCE_FILE)
    if "onderhoud_logboek" not in wb.sheetnames:
        wb.close()
        raise ValueError("Tabblad onderhoud_logboek ontbreekt.")
    ws = wb["onderhoud_logboek"]
    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }
    required_columns = [
        "actie_id",
        "actie",
        "fiets",
        "onderdeel",
        "moment_type",
        "datum",
        "rit",
        "kmstand",
        "notities",
    ]
    missing_columns = [
        column_name
        for column_name in required_columns
        if column_name not in header_to_col
    ]
    if missing_columns:
        wb.close()
        raise ValueError(
            "Kolom(men) ontbreken in onderhoud_logboek: "
            + ", ".join(missing_columns)
        )
    existing_ids = set()
    actie_id_col = header_to_col["actie_id"]
    for row_idx in range(2, ws.max_row + 1):
        value = ws.cell(row=row_idx, column=actie_id_col).value
        if value is not None and str(value).strip():
            existing_ids.add(str(value).strip())
    start_row = first_empty_maintenance_log_row(ws, header_to_col)
    timestamp = pd.Timestamp.now().strftime("%Y%m%d%H%M%S")
    written_rows = []
    for offset, action in enumerate(actions, start=1):
        row_idx = start_row + offset - 1
        actie_id = f"KW-{timestamp}-{offset:02d}"
        while actie_id in existing_ids:
            offset += 1
            actie_id = f"KW-{timestamp}-{offset:02d}"
        existing_ids.add(actie_id)
        row_values = {
            "actie_id": actie_id,
            "actie": action["actie"],
            "fiets": fiets,
            "onderdeel": action["onderdeel"],
            "moment_type": moment_type,
            "datum": datum,
            "rit": rit,
            "kmstand": kmstand,
            "notities": notities,
        }
        for column_name, value in row_values.items():
            ws.cell(
                row=row_idx,
                column=header_to_col[column_name],
            ).value = value
        written_rows.append(row_idx)
    wb.save(MAINTENANCE_FILE)
    wb.close()
    return written_rows
def reset_chain_swap_form_state():
    keys = [
        "chain_swap_fiets",
        "chain_swap_include_cassette",
        "chain_swap_current_cassette",
        "chain_swap_new_cassette",
        "chain_swap_current_chain",
        "chain_swap_new_chain",
        "chain_swap_show_all_chains",
        "chain_swap_moment_type",
        "chain_swap_datum",
        "chain_swap_rit",
        "chain_swap_kmstand",
        "chain_swap_notities",
    ]
    for key in keys:
        st.session_state.pop(key, None)
def chain_swap_ride_options():
    # Primair: altijd de actuele ritten uit dashboard_data.xlsx gebruiken.
    # Fallback: maintenance_v3_test.xlsx -> rit_keuzes.
    try:
        rides = pd.read_excel(
            DATA_FILE,
            sheet_name="rides",
            engine="openpyxl",
        )
        for col in [
            "file_name",
            "start_time",
            "distance_km",
            "garmin_title",
        ]:
            if col not in rides.columns:
                rides[col] = ""
        rides = rides.copy()
        rides["start_time"] = pd.to_datetime(
            rides["start_time"],
            errors="coerce",
        )
        rides = rides[
            rides["start_time"].notna()
        ].copy()
        rides["file_name"] = (
            rides["file_name"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        rides = rides[
            rides["file_name"].ne("")
        ].copy()
        rides["distance_km"] = pd.to_numeric(
            rides["distance_km"],
            errors="coerce",
        )
        rides["garmin_title"] = (
            rides["garmin_title"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        rides = rides.sort_values(
            "start_time",
            ascending=False,
        ).reset_index(drop=True)
        def format_chain_swap_ride(row):
            start = row.get("start_time")
            file_name = str(row.get("file_name", "") or "").strip()
            title = str(row.get("garmin_title", "") or "").strip()
            distance = row.get("distance_km")
            date_text = start.strftime("%Y-%m-%d")
            time_text = start.strftime("%H:%M")
            if pd.notna(distance):
                km_text = f"{float(distance):.1f} km"
            else:
                km_text = "- km"
            parts = [
                date_text,
                time_text,
                km_text,
            ]
            if title and title.lower() not in {"nan", "none"}:
                parts.append(title)
            parts.append(file_name)
            return " | ".join(parts)
        options = rides.apply(
            format_chain_swap_ride,
            axis=1,
        ).dropna().astype(str).str.strip()
        options = options[
            options.ne("")
        ].tolist()
        if options:
            return options
    except Exception:
        pass
    try:
        rit_keuzes = load_maintenance_input_sheet("rit_keuzes")
    except Exception:
        return []
    if (
        rit_keuzes is None
        or rit_keuzes.empty
        or "rit_keuze" not in rit_keuzes.columns
    ):
        return []
    return (
        rit_keuzes["rit_keuze"]
        .dropna()
        .astype(str)
        .str.strip()
        .loc[lambda values: values.ne("")]
        .tolist()
    )
def render_chain_swap_form(show_toggle=True):
    if st.session_state.pop("reset_chain_swap_form_after_rerun", False):
        reset_chain_swap_form_state()
    if show_toggle:
        if not st.button(
            "🔁 Kettingwissel uitvoeren",
            key="chain_swap_open_button",
            use_container_width=True,
        ):
            return
        reset_chain_swap_form_state()
        st.session_state.show_chain_swap_form = True
    else:
        pass
    if not st.session_state.get("show_chain_swap_form", False):
        return
    usage = prepare_chain_swap_components()
    if usage.empty:
        st.warning("Geen component_usage-data gevonden. Draai eerst de onderhoudsupdate.")
        return
    fiets_options = sorted(
        [
            value
            for value in usage["effective_fiets"].dropna().astype(str).str.strip().unique()
            if value
        ]
    )
    if not fiets_options:
        st.warning("Geen fietsen gevonden voor kettingwissel.")
        return
    st.markdown("### 🔁 Kettingwissel uitvoeren")
    with st.container(border=True):
        left_col, right_col, _ = st.columns([1, 1, 0.8], gap="small")
        with left_col:
            selected_fiets = st.selectbox(
                "Fiets",
                fiets_options,
                key="chain_swap_fiets",
            )
        with right_col:
            include_cassette_swap = st.checkbox(
                "Ook cassette wisselen",
                key="chain_swap_include_cassette",
            )
        current_chain_options = chain_swap_options_by_filter(
            usage,
            soort_onderdeel="Ketting",
            fiets=selected_fiets,
        )
        current_chain_options_mounted = chain_swap_options_by_filter(
            usage[
                usage["status_berekend"].eq("Gemonteerd")
                | usage["huidige_fiets"].eq(selected_fiets)
            ],
            soort_onderdeel="Ketting",
            fiets=selected_fiets,
        )
        if current_chain_options_mounted:
            current_chain_options = current_chain_options_mounted
        current_chain_select_options = [""] + current_chain_options
        if (
            st.session_state.get("chain_swap_current_chain")
            not in current_chain_select_options
        ):
            st.session_state.chain_swap_current_chain = (
                current_chain_options[0]
                if current_chain_options
                else ""
            )
        target_group = ""
        current_cassette = ""
        new_cassette = ""
        if include_cassette_swap:
            cassette_left, cassette_right, _ = st.columns([1, 1, 0.8], gap="small")
            mounted_cassette_options = chain_swap_options_by_filter(
                usage[
                    usage["status_berekend"].eq("Gemonteerd")
                    | usage["huidige_fiets"].eq(selected_fiets)
                ],
                soort_onderdeel="Cassette",
                fiets=selected_fiets,
            )
            cassette_options = chain_swap_options_by_filter(
                usage,
                soort_onderdeel="Cassette",
                fiets=selected_fiets,
            )
            if mounted_cassette_options:
                cassette_options = mounted_cassette_options
            current_cassette_select_options = [""] + cassette_options
            if (
                st.session_state.get("chain_swap_current_cassette")
                not in current_cassette_select_options
            ):
                st.session_state.chain_swap_current_cassette = (
                    cassette_options[0]
                    if cassette_options
                    else ""
                )
            with cassette_left:
                current_cassette = st.selectbox(
                    "Huidige cassette",
                    current_cassette_select_options,
                    key="chain_swap_current_cassette",
                    placeholder="Kies huidige cassette",
                )
            current_cassette_id = choice_id_from_label(current_cassette)
            new_cassette_options = chain_swap_options_by_filter(
                usage,
                soort_onderdeel="Cassette",
                fiets=selected_fiets,
                exclude_component_ids={current_cassette_id},
            )
            new_cassette_select_options = [""] + new_cassette_options
            if (
                st.session_state.get("chain_swap_new_cassette")
                not in new_cassette_select_options
            ):
                st.session_state.chain_swap_new_cassette = ""
            with cassette_right:
                new_cassette = st.selectbox(
                    "Nieuwe cassette",
                    new_cassette_select_options,
                    key="chain_swap_new_cassette",
                    placeholder="Kies nieuwe cassette",
                )
            new_cassette_row = chain_swap_row_by_choice(usage, new_cassette)
            if new_cassette_row:
                target_group = clean_swap_text(new_cassette_row.get("rotatiegroep"))
        chain_left, chain_right, _ = st.columns([1, 1, 0.8], gap="small")
        with chain_left:
            current_chain = st.selectbox(
                "Huidige ketting",
                current_chain_select_options,
                key="chain_swap_current_chain",
                placeholder="Kies huidige ketting",
            )
        current_chain_row = chain_swap_row_by_choice(usage, current_chain)
        current_chain_group = (
            clean_swap_text(current_chain_row.get("rotatiegroep"))
            if current_chain_row
            else ""
        )
        current_chain_id = (
            clean_swap_text(current_chain_row.get("component_id"))
            if current_chain_row
            else ""
        )
        if not include_cassette_swap:
            target_group = current_chain_group
        show_all_chains = st.checkbox(
            "Toon alle kettingen",
            key="chain_swap_show_all_chains",
        )
        if show_all_chains:
            new_chain_options = chain_swap_options_by_filter(
                usage,
                soort_onderdeel="Ketting",
                fiets=selected_fiets,
                exclude_component_ids={current_chain_id},
            )
        elif include_cassette_swap and not target_group:
            new_chain_options = []
        else:
            new_chain_options = chain_swap_options_by_filter(
                usage,
                soort_onderdeel="Ketting",
                fiets=selected_fiets,
                rotatiegroep=target_group,
                exclude_component_ids={current_chain_id},
            )
        new_chain_select_options = [""] + new_chain_options
        if (
            st.session_state.get("chain_swap_new_chain")
            not in new_chain_select_options
        ):
            st.session_state.chain_swap_new_chain = ""
        with chain_right:
            new_chain = st.selectbox(
                "Nieuwe ketting",
                new_chain_select_options,
                key="chain_swap_new_chain",
                placeholder="Kies nieuwe ketting",
            )
        new_chain_row = chain_swap_row_by_choice(usage, new_chain)
        if (
            new_chain_row
            and target_group
            and clean_swap_text(new_chain_row.get("rotatiegroep")) != target_group
        ):
            st.warning(
                "De gekozen nieuwe ketting hoort niet bij de cassettegroep "
                "die na de wissel actief is."
            )
        moment_left, moment_right, _ = st.columns([1, 1, 0.8], gap="small")
        with moment_left:
            moment_type = st.selectbox(
                "Moment",
                ["Na rit", "Voor rit", "Datum", "Km-stand"],
                key="chain_swap_moment_type",
            )
        selected_date = None
        selected_ride = ""
        selected_kmstand = None
        if moment_type == "Datum":
            with moment_right:
                selected_date = st.date_input(
                    "Datum",
                    key="chain_swap_datum",
                )
        elif moment_type in {"Voor rit", "Na rit"}:
            ride_options = [""] + chain_swap_ride_options()
            with moment_right:
                selected_ride = st.selectbox(
                    "Rit",
                    ride_options,
                    key="chain_swap_rit",
                    placeholder="Kies rit",
                )
        elif moment_type == "Km-stand":
            with moment_right:
                selected_kmstand = st.number_input(
                    "Km-stand",
                    min_value=0.0,
                    step=1.0,
                    key="chain_swap_kmstand",
                )
        notities = st.text_area(
            "Notities",
            key="chain_swap_notities",
            placeholder="Bijvoorbeeld: kettingrotatie na schoonmaken",
        )
        preview_actions = []
        if current_chain:
            preview_actions.append(
                {"actie": "Demonteren", "onderdeel": current_chain}
            )
        if include_cassette_swap:
            if current_cassette:
                preview_actions.append(
                    {"actie": "Demonteren", "onderdeel": current_cassette}
                )
            if new_cassette:
                preview_actions.append(
                    {"actie": "Installeren", "onderdeel": new_cassette}
                )
        if new_chain:
            preview_actions.append(
                {"actie": "Installeren", "onderdeel": new_chain}
            )
        if preview_actions:
            st.markdown("**Preview onderhoudsacties**")
            for idx, action in enumerate(preview_actions, start=1):
                st.write(
                    f"{idx}. {action['actie']} — {action['onderdeel']}"
                )
        col_save, col_cancel, _ = st.columns([1, 1, 3])
        with col_cancel:
            if st.button(
                "Annuleren",
                key="chain_swap_cancel",
                use_container_width=True,
            ):
                st.session_state.reset_chain_swap_form_after_rerun = True
                st.session_state.show_chain_swap_form = False
                st.rerun()
        with col_save:
            if st.button(
                "💾 Wissel opslaan",
                key="chain_swap_save",
                use_container_width=True,
            ):
                errors = []
                if not selected_fiets:
                    errors.append("Kies een fiets.")
                if not current_chain:
                    errors.append("Kies de huidige ketting.")
                if not new_chain:
                    errors.append("Kies de nieuwe ketting.")
                if current_chain and new_chain and current_chain == new_chain:
                    errors.append("Nieuwe ketting mag niet gelijk zijn aan huidige ketting.")
                if include_cassette_swap:
                    if not current_cassette:
                        errors.append("Kies de huidige cassette.")
                    if not new_cassette:
                        errors.append("Kies de nieuwe cassette.")
                    if (
                        current_cassette
                        and new_cassette
                        and current_cassette == new_cassette
                    ):
                        errors.append("Nieuwe cassette mag niet gelijk zijn aan huidige cassette.")
                if moment_type in {"Voor rit", "Na rit"} and not selected_ride:
                    errors.append("Kies een rit.")
                if errors:
                    for error in errors:
                        st.error(error)
                    return
                try:
                    written_rows = append_chain_swap_maintenance_actions(
                        actions=preview_actions,
                        fiets=selected_fiets,
                        moment_type=moment_type,
                        datum=selected_date,
                        rit=selected_ride,
                        kmstand=selected_kmstand,
                        notities=notities,
                    )
                    log = run_maintenance_usage_update()
                    st.session_state.refresh_success = True
                    st.session_state.refresh_log = (
                        f"Kettingwissel opgeslagen. "
                        f"{len(written_rows)} onderhoudsactie(s) toegevoegd "
                        f"op Excel-rij(en): {', '.join(str(row) for row in written_rows)}"
                        f"\n\n{log}"
                    )
                    st.session_state.reset_chain_swap_form_after_rerun = True
                    st.session_state.show_chain_swap_form = False
                    st.rerun()
                except PermissionError:
                    st.error(
                        "Kon het onderhoudsbestand niet opslaan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Kettingwissel opslaan is mislukt: {e}")
def render_recent_maintenance_input():
    if st.session_state.pop("close_recent_maintenance_input_after_rerun", False):
        st.session_state.open_recent_maintenance_input_after_rerun = False
        st.session_state.show_recent_maintenance_input = False
    elif st.session_state.pop("open_recent_maintenance_input_after_rerun", False):
        st.session_state.show_recent_maintenance_input = True
    onderhoud_logboek = load_maintenance_input_sheet("onderhoud_logboek")
    onderhoud_logboek = apply_global_maintenance_fiets_filter(onderhoud_logboek)
    ketting_metingen = load_maintenance_input_sheet("ketting_slijtage_metingen")
    ketting_metingen = apply_global_maintenance_fiets_filter(ketting_metingen)
    components = load_maintenance_input_sheet("components")
    recent_onderhoud = prepare_recent_input_rows(
        onderhoud_logboek,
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
        max_rows=10,
    )
    recent_metingen = prepare_recent_input_rows(
        ketting_metingen,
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
        max_rows=10,
    )
    recent_components = prepare_recent_input_rows(
        components,
        input_columns=[
            "fiets",
            "soort_onderdeel",
            "onderdeel_reeks",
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
        ],
        max_rows=10,
    )
    show_recent_input = st.toggle(
        "Recente onderhoudsinvoer bekijken",
        key="show_recent_maintenance_input",
    )
    if not show_recent_input:
        return
    with st.container(border=True):
        recent_tab = st.radio(
            "Recente invoer type",
            [
                "Onderhoudsacties",
                "Kettingmetingen",
                "Onderdelen",
            ],
            horizontal=True,
            label_visibility="collapsed",
            key="recent_maintenance_input_tab",
        )
        if recent_tab == "Onderhoudsacties":
            if recent_onderhoud.empty:
                st.info("Nog geen onderhoudsacties gevonden.")
            else:
                display_cols = [
                    "_rij",
                    "actie_id",
                    "actie",
                    "fiets",
                    "onderdeel",
                    "moment_type",
                    "berekende_datum",
                    "berekende_rit",
                    "berekende_kmstand",
                    "controle",
                    "notities",
                ]
                display_cols = [
                    col for col in display_cols
                    if col in recent_onderhoud.columns
                ]
                st.dataframe(
                    recent_onderhoud[display_cols],
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "_rij": st.column_config.NumberColumn(
                            "Rij",
                            width="small",
                        ),
                        "actie_id": st.column_config.TextColumn(
                            "ID",
                            width="small",
                        ),
                        "actie": st.column_config.TextColumn(
                            "Actie",
                            width="medium",
                        ),
                        "fiets": st.column_config.TextColumn(
                            "Fiets",
                            width="medium",
                        ),
                        "onderdeel": st.column_config.TextColumn(
                            "Onderdeel",
                            width="large",
                        ),
                        "moment_type": st.column_config.TextColumn(
                            "Moment",
                            width="small",
                        ),
                        "berekende_datum": st.column_config.DatetimeColumn(
                            "Berekende datum",
                            format="DD-MM-YYYY HH:mm",
                            width="medium",
                        ),
                        "berekende_rit": st.column_config.TextColumn(
                            "Berekende rit",
                            width="medium",
                        ),
                        "berekende_kmstand": st.column_config.NumberColumn(
                            "Berekende km",
                            format="%.1f km",
                            width="small",
                        ),
                        "controle": st.column_config.TextColumn(
                            "Controle",
                            width="large",
                        ),
                        "notities": st.column_config.TextColumn(
                            "Notities",
                            width="large",
                        ),
                    },
                )
        if recent_tab == "Kettingmetingen":
            if recent_metingen.empty:
                st.info("Nog geen kettingmetingen gevonden.")
            else:
                display_cols = [
                    "_rij",
                    "meting_id",
                    "fiets",
                    "ketting",
                    "moment_type",
                    "berekende_datum",
                    "berekende_rit",
                    "berekende_kmstand",
                    "slijtage_percentage",
                    "meetmethode",
                    "controle",
                    "notities",
                ]
                display_cols = [
                    col for col in display_cols
                    if col in recent_metingen.columns
                ]
                st.dataframe(
                    recent_metingen[display_cols],
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "_rij": st.column_config.NumberColumn(
                            "Rij",
                            width="small",
                        ),
                        "meting_id": st.column_config.TextColumn(
                            "ID",
                            width="small",
                        ),
                        "fiets": st.column_config.TextColumn(
                            "Fiets",
                            width="medium",
                        ),
                        "ketting": st.column_config.TextColumn(
                            "Ketting",
                            width="large",
                        ),
                        "moment_type": st.column_config.TextColumn(
                            "Moment",
                            width="small",
                        ),
                        "berekende_datum": st.column_config.DatetimeColumn(
                            "Berekende datum",
                            format="DD-MM-YYYY HH:mm",
                            width="medium",
                        ),
                        "berekende_rit": st.column_config.TextColumn(
                            "Berekende rit",
                            width="medium",
                        ),
                        "berekende_kmstand": st.column_config.NumberColumn(
                            "Berekende km",
                            format="%.1f km",
                            width="small",
                        ),
                        "slijtage_percentage": st.column_config.NumberColumn(
                            "Rek",
                            format="%.2f%%",
                            width="small",
                        ),
                        "meetmethode": st.column_config.TextColumn(
                            "Meetmethode",
                            width="medium",
                        ),
                        "controle": st.column_config.TextColumn(
                            "Controle",
                            width="large",
                        ),
                        "notities": st.column_config.TextColumn(
                            "Notities",
                            width="large",
                        ),
                    },
                )
        if recent_tab == "Onderdelen":
            if recent_components.empty:
                st.info("Nog geen onderdelen gevonden.")
            else:
                display_cols = [
                    "_rij",
                    "id",
                    "naam",
                    "fiets",
                    "soort_onderdeel",
                    "onderdeel_reeks",
                    "status",
                    "merk",
                    "model",
                    "aantal_versnellingen",
                    "cassette_range",
                    "kettingnummer",
                    "aantal_schakels",
                    "aantal_tanden",
                    "specificatie",
                    "controle",
                    "notities",
                ]
                display_cols = [
                    col for col in display_cols
                    if col in recent_components.columns
                ]
                st.dataframe(
                    recent_components[display_cols],
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "_rij": st.column_config.NumberColumn(
                            "Rij",
                            width="small",
                        ),
                        "id": st.column_config.TextColumn(
                            "ID",
                            width="small",
                        ),
                        "naam": st.column_config.TextColumn(
                            "Naam",
                            width="large",
                        ),
                        "fiets": st.column_config.TextColumn(
                            "Fiets",
                            width="medium",
                        ),
                        "soort_onderdeel": st.column_config.TextColumn(
                            "Type",
                            width="medium",
                        ),
                        "onderdeel_reeks": st.column_config.TextColumn(
                            "Reeks",
                            width="small",
                        ),
                        "status": st.column_config.TextColumn(
                            "Status",
                            width="medium",
                        ),
                        "merk": st.column_config.TextColumn(
                            "Merk",
                            width="medium",
                        ),
                        "model": st.column_config.TextColumn(
                            "Model",
                            width="medium",
                        ),
                        "aantal_versnellingen": st.column_config.TextColumn(
                            "Speed",
                            width="small",
                        ),
                        "cassette_range": st.column_config.TextColumn(
                            "Range",
                            width="small",
                        ),
                        "kettingnummer": st.column_config.TextColumn(
                            "Nr",
                            width="small",
                        ),
                        "aantal_schakels": st.column_config.TextColumn(
                            "Schakels",
                            width="small",
                        ),
                        "aantal_tanden": st.column_config.TextColumn(
                            "Tanden",
                            width="small",
                        ),
                        "specificatie": st.column_config.TextColumn(
                            "Specificatie",
                            width="large",
                        ),
                        "controle": st.column_config.TextColumn(
                            "Controle",
                            width="large",
                        ),
                        "notities": st.column_config.TextColumn(
                            "Notities",
                            width="large",
                        ),
                    },
                )
def render_delete_last_maintenance_input():
    show_delete_panel = st.toggle(
        "Laatste invoer verwijderen",
        key="show_delete_last_maintenance_input",
    )
    if not show_delete_panel:
        return
    with st.container(border=True):
        st.warning(
            "Dit wist alleen de laatst ingevulde rij uit het gekozen tabblad. "
            "Excel-opmaak en dropdowns blijven behouden."
        )
        maintenance_row_idx, maintenance_summary = preview_last_maintenance_log_row()
        chain_row_idx, chain_summary = preview_last_chain_wear_measurement_row()
        component_row_idx, component_summary = preview_last_component_row()
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("**Laatste onderhoudsactie**")
            if maintenance_row_idx is None:
                st.info("Geen onderhoudsactie gevonden.")
            else:
                st.caption(f"Excel-rij {maintenance_row_idx}")
                st.code(
                    maintenance_summary or "Geen details gevonden.",
                    language="text",
                )
            confirm_maintenance = st.checkbox(
                "Ik wil de laatste onderhoudsactie verwijderen",
                key="confirm_delete_last_maintenance_action",
            )
            if st.button(
                "Laatste onderhoudsactie verwijderen",
                key="delete_last_maintenance_action",
                disabled=(
                    not confirm_maintenance
                    or maintenance_row_idx is None
                ),
                use_container_width=True,
            ):
                try:
                    row_idx, summary = clear_last_maintenance_log_row()
                    if row_idx is None:
                        st.info(summary)
                        return
                    log = run_maintenance_usage_update()
                    st.session_state.refresh_success = True
                    st.session_state.refresh_log = (
                        f"Onderhoudsactie verwijderd uit Excel-rij {row_idx}\n"
                        f"{summary}\n\n{log}"
                    )
                    st.session_state.open_recent_maintenance_input_after_rerun = False
                    st.session_state.close_recent_maintenance_input_after_rerun = True
                    st.rerun()
                except PermissionError:
                    st.error(
                        "Kon het onderhoudsbestand niet opslaan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Onderhoudsactie verwijderen is mislukt: {e}")
        with c2:
            st.markdown("**Laatste kettingmeting**")
            if chain_row_idx is None:
                st.info("Geen kettingmeting gevonden.")
            else:
                st.caption(f"Excel-rij {chain_row_idx}")
                st.code(
                    chain_summary or "Geen details gevonden.",
                    language="text",
                )
            confirm_chain_wear = st.checkbox(
                "Ik wil de laatste kettingmeting verwijderen",
                key="confirm_delete_last_chain_wear_measurement",
            )
            if st.button(
                "Laatste kettingmeting verwijderen",
                key="delete_last_chain_wear_measurement",
                disabled=(
                    not confirm_chain_wear
                    or chain_row_idx is None
                ),
                use_container_width=True,
            ):
                try:
                    row_idx, summary = clear_last_chain_wear_measurement_row()
                    if row_idx is None:
                        st.info(summary)
                        return
                    log = run_maintenance_usage_update()
                    st.session_state.refresh_success = True
                    st.session_state.refresh_log = (
                        f"Kettingmeting verwijderd uit Excel-rij {row_idx}\n"
                        f"{summary}\n\n{log}"
                    )
                    st.session_state.open_recent_maintenance_input_after_rerun = False
                    st.session_state.close_recent_maintenance_input_after_rerun = True
                    st.rerun()
                except PermissionError:
                    st.error(
                        "Kon het onderhoudsbestand niet opslaan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Kettingmeting verwijderen is mislukt: {e}")
        with c3:
            st.markdown("**Laatste onderdeel**")
            if component_row_idx is None:
                st.info("Geen onderdeel gevonden.")
            else:
                st.caption(f"Excel-rij {component_row_idx}")
                st.code(
                    component_summary or "Geen details gevonden.",
                    language="text",
                )
            confirm_component = st.checkbox(
                "Ik wil het laatste onderdeel verwijderen",
                key="confirm_delete_last_component",
            )
            if st.button(
                "Laatste onderdeel verwijderen",
                key="delete_last_component",
                disabled=(
                    not confirm_component
                    or component_row_idx is None
                ),
                use_container_width=True,
            ):
                try:
                    row_idx, summary = clear_last_component_row()
                    if row_idx is None:
                        st.info(summary)
                        return
                    log = run_maintenance_workbook_full_update()
                    st.session_state.refresh_success = True
                    st.session_state.refresh_log = (
                        f"Onderdeel verwijderd uit Excel-rij {row_idx}\n"
                        f"{summary}\n\n{log}"
                    )
                    st.session_state.open_recent_maintenance_input_after_rerun = False
                    st.session_state.close_recent_maintenance_input_after_rerun = True
                    st.rerun()
                except PermissionError:
                    st.error(
                        "Kon het onderhoudsbestand niet opslaan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Onderdeel verwijderen is mislukt: {e}")
def normalize_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip().lower()
def format_number_nl(value):
    try:
        return f"{float(value):,.0f}".replace(",", ".")
    except (TypeError, ValueError):
        return "0"
def format_signed_number_nl(value):
    try:
        value = float(value)
        if value > 0:
            return f"+{format_number_nl(value)}"
        if value < 0:
            return f"-{format_number_nl(abs(value))}"
        return "0"
    except (TypeError, ValueError):
        return "0"
    total_km = pd.to_numeric(
        row.get("km_totaal_in_gebruik"),
        errors="coerce",
    )
    km_since_check = pd.to_numeric(
        row.get("km_sinds_laatste_slijtagemeting"),
        errors="coerce",
    )
def chain_check_text_and_color(row):
    status = str(row.get("status_berekend", "")).strip()
    latest_wear = pd.to_numeric(
        pd.Series([row.get("laatste_slijtage_percentage")]),
        errors="coerce",
    ).iloc[0]
    if pd.notna(latest_wear) and float(latest_wear) >= 0.75:
        if status == "Gedemonteerd":
            return "🚨 niet opnieuw monteren", "#111827"
        return "🚨 vervangen", "#111827"
    if pd.notna(latest_wear) and float(latest_wear) >= 0.50:
        if status == "Gedemonteerd":
            return "⚠ meten na volgende montage", "#111827"
        return "⚠ vaker controleren", "#111827"
    text_color = "#111827"
    total_km = pd.to_numeric(
        row.get("km_totaal_in_gebruik"),
        errors="coerce",
    )
    km_since_check = pd.to_numeric(
        row.get("km_sinds_laatste_slijtagemeting"),
        errors="coerce",
    )
    # Nog nooit gemeten:
    # - tot 750 km: nog geen actie
    # - 750-1000 km: eerste check gewenst
    # - vanaf 1000 km: eerste check dringend
    if pd.isna(km_since_check):
        if pd.isna(total_km):
            return "🚨 geen checkdata", text_color
        total_km = float(total_km)
        if total_km < CHAIN_FIRST_CHECK_GREEN_MAX_KM:
            km_until_first_check = CHAIN_FIRST_CHECK_GREEN_MAX_KM - total_km
            return f"✓ eerste check over {km_until_first_check:.0f} km", text_color
        if total_km < CHAIN_FIRST_CHECK_ORANGE_MAX_KM:
            km_since_first_check_due = total_km - CHAIN_FIRST_CHECK_GREEN_MAX_KM
            return f"⚠ eerste check gewenst · {km_since_first_check_due:.0f} km", text_color
        km_since_urgent_threshold = total_km - CHAIN_FIRST_CHECK_ORANGE_MAX_KM
        return f"🚨 eerste check dringend · {km_since_urgent_threshold:.0f} km", text_color
    # Al minstens één keer gemeten:
    # - tot 250 km: nog geen actie
    # - 250-500 km: check gewenst
    # - vanaf 500 km: check dringend
    km_since_check = float(km_since_check)
    if km_since_check < CHAIN_RECHECK_GREEN_MAX_KM:
        km_until_next_check = CHAIN_RECHECK_GREEN_MAX_KM - km_since_check
        return f"✓ check over {km_until_next_check:.0f} km", text_color
    if km_since_check < CHAIN_RECHECK_ORANGE_MAX_KM:
        km_since_check_due = km_since_check - CHAIN_RECHECK_GREEN_MAX_KM
        return f"⚠ check gewenst · {km_since_check_due:.0f} km", text_color
    km_since_urgent_threshold = km_since_check - CHAIN_RECHECK_ORANGE_MAX_KM
    return f"🚨 check dringend · {km_since_urgent_threshold:.0f} km", text_color
def build_maintenance_action_rows(component_usage):
    if component_usage is None or component_usage.empty:
        return pd.DataFrame()
    df = component_usage.copy()
    required_cols = [
        "soort_onderdeel",
        "status_berekend",
        "type_nummer",
        "rotatiegroep",
        "weergavenaam",
        "huidige_fiets",
        "fiets_component",
        "km_totaal_in_gebruik",
        "km_sinds_laatste_slijtagemeting",
        "laatste_slijtage_percentage",
    ]
    for col in required_cols:
        if col not in df.columns:
            df[col] = ""
    for col in [
        "km_totaal_in_gebruik",
        "km_sinds_laatste_slijtagemeting",
        "laatste_slijtage_percentage",
    ]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    action_rows = []
    def format_km(value):
        if pd.isna(value):
            return "—"
        return f"{float(value):.0f} km"
    def format_wear(value):
        if pd.isna(value):
            return "—"
        return f"{float(value):.2f}%".replace(".", ",")
    for row in df.to_dict("records"):
        soort = str(row.get("soort_onderdeel", "")).strip()
        status = str(row.get("status_berekend", "")).strip()
        if soort != "Ketting":
            continue
        if status == "Definitief uit gebruik":
            continue
        if status not in {"Gemonteerd", "Gedemonteerd"}:
            continue
        total_km = row.get("km_totaal_in_gebruik")
        km_since_check = row.get("km_sinds_laatste_slijtagemeting")
        wear = row.get("laatste_slijtage_percentage")
        priority_rank = None
        priority = ""
        action = ""
        reasons = []
        km_info = ""
        is_mounted = status == "Gemonteerd"
        is_removed = status == "Gedemonteerd"
        if pd.notna(wear) and float(wear) >= 0.75:
            priority_rank = 1
            priority = "🚨"
            if is_mounted:
                action = "Vervangen / uit gebruik nemen"
            else:
                action = "Niet opnieuw monteren"
            reasons.append(f"{format_wear(wear)} rek bereikt")
        elif pd.notna(wear) and float(wear) >= 0.50:
            priority_rank = 2
            priority = "⚠"
            if is_mounted:
                action = "Vaker controleren"
            else:
                action = "Meten na volgende montage"
            reasons.append(f"{format_wear(wear)} rek bereikt")
        if pd.isna(km_since_check):
            if pd.notna(wear):
                km_info = "rek gemeten · kmstand onbekend"
            elif pd.notna(total_km):
                total_km = float(total_km)
                km_info = f"geen meting · {format_km(total_km)} totaal"
                if total_km >= CHAIN_FIRST_CHECK_ORANGE_MAX_KM:
                    if priority_rank is None or priority_rank > 1:
                        priority_rank = 1
                        priority = "🚨"
                        action = (
                            "Eerste check dringend"
                            if is_mounted
                            else "Meten na volgende montage"
                        )
                    reasons.append("eerste checkpunt ruim verlopen")
                elif total_km >= CHAIN_FIRST_CHECK_GREEN_MAX_KM:
                    if priority_rank is None or priority_rank > 2:
                        priority_rank = 2
                        priority = "⚠"
                        action = (
                            "Eerste check gewenst"
                            if is_mounted
                            else "Meten na volgende montage"
                        )
                    reasons.append("eerste checkpunt bereikt")
        else:
            km_since_check = float(km_since_check)
            km_info = f"{format_km(km_since_check)} sinds laatste check"
            if km_since_check >= CHAIN_RECHECK_ORANGE_MAX_KM:
                if priority_rank is None or priority_rank > 1:
                    priority_rank = 1
                    priority = "🚨"
                    action = (
                        "Check dringend"
                        if is_mounted
                        else "Meten na volgende montage"
                    )
                reasons.append("meer dan 500 km sinds laatste check")
            elif km_since_check >= CHAIN_RECHECK_GREEN_MAX_KM:
                if priority_rank is None or priority_rank > 2:
                    priority_rank = 2
                    priority = "⚠"
                    action = (
                        "Check gewenst"
                        if is_mounted
                        else "Meten na volgende montage"
                    )
                reasons.append("meer dan 250 km sinds laatste check")
        if priority_rank is None:
            continue
        action_rows.append(
            {
                "_priority_rank": priority_rank,
                "prioriteit": priority,
                "actie": action,
                "type": row.get("type_nummer", ""),
                "rotatiegroep": row.get("rotatiegroep", ""),
                "status": status,
                "km_info": km_info,
                "reden": " · ".join(dict.fromkeys(reasons)),
                "onderdeel": row.get("weergavenaam", ""),
                "fiets": row.get("huidige_fiets") or row.get("fiets_component", ""),
            }
        )
    actions = pd.DataFrame(action_rows)
    if actions.empty:
        return actions
    return actions.sort_values(
        ["_priority_rank", "rotatiegroep", "type"],
        ascending=True,
    ).reset_index(drop=True)
def maintenance_status_icon():
    try:
        component_usage = load_maintenance_data()
        action_df = build_maintenance_action_rows(component_usage)
        if action_df.empty:
            return "✓"
        if "_priority_rank" not in action_df.columns:
            return "⚠"
        priority_rank = pd.to_numeric(
            action_df["_priority_rank"],
            errors="coerce",
        )
        if priority_rank.eq(1).any():
            return "🚨"
        if priority_rank.eq(2).any():
            return "⚠"
        return "✓"
    except Exception:
        return "⚠"
def ride_assignment_status_icon(rides_df=None):
    try:
        if rides_df is None:
            rides_df, _, _, _ = load_data()
        if rides_df is None or rides_df.empty:
            return "✓"
        if "file_name" not in rides_df.columns:
            return "⚠️"
        rides_status = rides_df.copy()
        assignments = load_maintenance_input_sheet("fiets_rit_toewijzing")
        if (
            assignments is not None
            and not assignments.empty
            and "file_name" in assignments.columns
            and "fiets" in assignments.columns
        ):
            assignment_source = assignments[["file_name", "fiets"]].copy()
            assignment_source["file_name"] = (
                assignment_source["file_name"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            assignment_source["fiets"] = (
                assignment_source["fiets"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            assignment_source = assignment_source[
                assignment_source["file_name"].ne("")
                & assignment_source["fiets"].ne("")
            ].copy()
            fiets_by_file = dict(
                zip(
                    assignment_source["file_name"],
                    assignment_source["fiets"],
                )
            )
            if "fiets" not in rides_status.columns:
                rides_status["fiets"] = ""
            rides_status["_assignment_file_name"] = (
                rides_status["file_name"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            assigned_fiets = rides_status["_assignment_file_name"].map(fiets_by_file)
            rides_status["fiets"] = assigned_fiets.where(
                assigned_fiets.fillna("").astype(str).str.strip().ne(""),
                rides_status["fiets"],
            )
            rides_status = rides_status.drop(columns=["_assignment_file_name"])
        for col in [
            "fiets",
            "sport",
            "sub_sport",
        ]:
            if col not in rides_status.columns:
                rides_status[col] = ""
            rides_status[col] = (
                rides_status[col]
                .fillna("")
                .astype(str)
                .str.strip()
            )
        sport_text = (
            rides_status["sport"].str.lower()
            + " "
            + rides_status["sub_sport"].str.lower()
        )
        ignored_activity = (
            sport_text.str.contains("walking", regex=False)
            | sport_text.str.contains("hiking", regex=False)
        )
        missing_fiets = rides_status["fiets"].eq("")
        if (missing_fiets & ~ignored_activity).any():
            return "⚠️"
        return "✓"
    except Exception:
        return "⚠️"
def remove_excluded_data(df):
    out = df.copy()
    if "sport" in out.columns:
        out = out[
            ~out["sport"]
            .astype(str)
            .str.strip()
            .str.lower()
            .isin(EXCLUDED_SPORTS)
        ]
    if "sub_sport" in out.columns:
        out = out[
            ~out["sub_sport"]
            .astype(str)
            .str.strip()
            .str.lower()
            .isin(EXCLUDED_SUBSPORTS)
        ]
    return out
def is_road_cycling_df(df):
    if df.empty:
        return pd.Series(False, index=df.index)
    if "sport" not in df.columns:
        return pd.Series(False, index=df.index)
    sport_mask = (
        df["sport"]
        .astype(str)
        .str.strip()
        .str.lower()
        .isin(ROAD_CYCLING_SPORTS)
    )
    if "sub_sport" not in df.columns:
        return sport_mask
    sub_sport_mask = (
        df["sub_sport"]
        .astype(str)
        .str.strip()
        .str.lower()
        .isin(ROAD_CYCLING_SUBSPORTS)
    )
    return sport_mask & sub_sport_mask
def remove_ride_rows_from_excel_sheet(path, sheet_name, file_name):
    # delete_fast_refresh_v2_all_sheets
    path = Path(path)
    safe_name = Path(str(file_name)).name.strip()
    if not safe_name or not path.exists():
        return 0
    wb = load_workbook(path)
    try:
        removed_total = 0
        # Robuust: controleer alle sheets, want rides_combined.xlsx kan
        # een andere sheetnaam hebben dan "rides".
        for ws in wb.worksheets:
            header_to_col = {
                cell.value: cell.column
                for cell in ws[1]
                if cell.value
            }
            file_col = header_to_col.get("file_name")
            if file_col is None:
                continue
            rows_to_delete = []
            for row_idx in range(2, ws.max_row + 1):
                value = ws.cell(row=row_idx, column=file_col).value
                value = Path(str(value or "")).name.strip()
                if value == safe_name:
                    rows_to_delete.append(row_idx)
            for row_idx in sorted(rows_to_delete, reverse=True):
                ws.delete_rows(row_idx, 1)
            removed_total += len(rows_to_delete)
        if removed_total:
            wb.save(path)
        return removed_total
    finally:
        wb.close()
def run_delete_ride_refresh():
    # delete_fast_refresh_v1
    scripts = [
        SCRIPT_DIR / "05_build_dashboard_tables.py",
        SCRIPT_DIR / "09_sync_ride_assignments.py",
        SCRIPT_DIR / "10_update_component_usage.py",
    ]
    logs = []
    for script_path in scripts:
        logs.append("=" * 70)
        logs.append(f"RUN DELETE REFRESH: {script_path.name}")
        logs.append("=" * 70)
        if not script_path.exists():
            raise FileNotFoundError(f"Script niet gevonden: {script_path}")
        result = subprocess.run(
            [sys.executable, str(script_path)],
            cwd=str(PROJECT_DIR),
            capture_output=True,
            text=True,
        )
        if result.stdout:
            logs.append(result.stdout)
        if result.stderr:
            logs.append(result.stderr)
        if result.returncode != 0:
            raise RuntimeError(
                f"{script_path.name} is mislukt met exitcode {result.returncode}"
            )
        logs.append(f"[OK] {script_path.name} klaar.")
    st.cache_data.clear()
    return "\n".join(logs)
def run_data_refresh():
    logs = []
    for script_path in REFRESH_SCRIPTS:
        logs.append("=" * 70)
        logs.append(f"RUN: {script_path.name}")
        logs.append("=" * 70)
        if not script_path.exists():
            raise FileNotFoundError(f"Script niet gevonden: {script_path}")
        result = subprocess.run(
            [sys.executable, str(script_path)],
            cwd=str(PROJECT_DIR),
            capture_output=True,
            text=True,
        )
        if result.stdout:
            logs.append(result.stdout)
        if result.stderr:
            logs.append(result.stderr)
        if result.returncode != 0:
            raise RuntimeError(
                f"{script_path.name} is mislukt met exitcode {result.returncode}"
            )
        logs.append(f"[OK] {script_path.name} klaar.")
    st.cache_data.clear()
    return "\n".join(logs)
def render_refresh_button(button_label="Data verversen", button_key="refresh_data"):
    if st.button(button_label, key=button_key, use_container_width=True):
        with st.spinner("Data wordt ververst..."):
            try:
                log = run_data_refresh()
                st.session_state.refresh_success = True
                st.session_state.refresh_log = log
            except Exception as e:
                st.session_state.refresh_success = False
                st.session_state.refresh_log = str(e)
        st.rerun()
def calculate_landing_stats():
    rides, _, _, _ = load_data()
    rides = remove_excluded_data(rides)
    if rides.empty:
        return {
            "distance_this_year_km": 0,
            "goal_delta_km": 0,
            "ascent_this_year_m": 0,
            "rides_this_year": 0,
            "total_distance_km": 0,
            "total_ascent_m": 0,
            "total_rides": 0,
            "ticker_text": (
                "AFSTAND DIT JAAR 0 KM  *****  "
                "STATUS 10K JAARDOEL: 0 KM  *****  "
                "HOOGTEMETERS DIT JAAR 0 M  •••••  "
                "RITTEN DIT JAAR 0  •••••  "
                "ALL-TIME AFSTAND 0 KM  •••••  "
                "ALL-TIME HOOGTEMETERS 0 M  •••••  "
                "ALL-TIME AANTAL RITTEN 0"
            ),
        }
    road_rides = rides[is_road_cycling_df(rides)].copy()
    if "start_time" in road_rides.columns:
        road_rides = road_rides.dropna(subset=["start_time"]).copy()
    today = pd.Timestamp.today().normalize()
    current_year = today.year
    if "start_time" in road_rides.columns:
        year_rides = road_rides[
            road_rides["start_time"].dt.year == current_year
        ].copy()
        year_rides = year_rides[
            year_rides["start_time"].dt.normalize() <= today
        ].copy()
    elif "year" in road_rides.columns:
        year_rides = road_rides[road_rides["year"] == current_year].copy()
    else:
        year_rides = road_rides.iloc[0:0].copy()
    for df in [road_rides, year_rides]:
        if "distance_km" not in df.columns:
            df["distance_km"] = 0.0
        if "total_ascent_m" not in df.columns:
            df["total_ascent_m"] = 0.0
        df["distance_km"] = pd.to_numeric(
            df["distance_km"],
            errors="coerce",
        ).fillna(0.0)
        df["total_ascent_m"] = pd.to_numeric(
            df["total_ascent_m"],
            errors="coerce",
        ).fillna(0.0)
    distance_this_year_km = year_rides["distance_km"].sum()
    ascent_this_year_m = year_rides["total_ascent_m"].sum()
    rides_this_year = len(year_rides)
    total_distance_km = road_rides["distance_km"].sum()
    total_ascent_m = road_rides["total_ascent_m"].sum()
    total_rides = len(road_rides)
    year_start = pd.Timestamp(year=current_year, month=1, day=1)
    year_end = pd.Timestamp(year=current_year, month=12, day=31)
    days_in_year = (year_end - year_start).days + 1
    days_elapsed = (today - year_start).days + 1
    expected_to_date_km = ANNUAL_GOAL_KM * days_elapsed / days_in_year
    goal_delta_km = distance_this_year_km - expected_to_date_km
    ticker_parts = [
        f"AFSTAND DIT JAAR: {format_number_nl(distance_this_year_km)} KM",
        f"STATUS 10K JAARDOEL: {format_signed_number_nl(goal_delta_km)} KM",
        f"HOOGTEMETERS DIT JAAR: {format_number_nl(ascent_this_year_m)} M",
        f"RITTEN DIT JAAR: {format_number_nl(rides_this_year)}",
        f"ALL-TIME AFSTAND: {format_number_nl(total_distance_km)} KM",
        f"ALL-TIME HOOGTEMETERS: {format_number_nl(total_ascent_m)} M",
        f"ALL-TIME AANTAL RITTEN: {format_number_nl(total_rides)}",
    ]
    return {
        "distance_this_year_km": distance_this_year_km,
        "goal_delta_km": goal_delta_km,
        "ascent_this_year_m": ascent_this_year_m,
        "rides_this_year": rides_this_year,
        "total_distance_km": total_distance_km,
        "total_ascent_m": total_ascent_m,
        "total_rides": total_rides,
        "ticker_text": "  ******  ".join(ticker_parts),
    }
def clear_overview_filter_state():
    filter_prefixes = (
        "year_",
        "sport_",
        "subsport_",
        "device_",
        "bike_",
    )
    for key in list(st.session_state.keys()):
        key_text = str(key)
        if not key_text.startswith(filter_prefixes):
            continue
        if key_text.endswith("_all_on") or key_text.endswith("_all_off"):
            continue
        st.session_state.pop(key, None)
    st.session_state.selected_period_values = []
    st.session_state.chart_reset_token = (
        st.session_state.get("chart_reset_token", 0) + 1
    )
def render_landing_page():
    landing_images = load_landing_images()
    landing_stats = calculate_landing_stats()
    ticker_text = component_html_escape(str(landing_stats.get("ticker_text", "") or ""))
    screensaver_mode = st.session_state.get("screensaver_mode", False)
    landing_button_left = "5.0rem"          # positie vanaf linkerkant scherm
    landing_button_bottom = "2.0rem"        # positie onderste knop vanaf onderkant scherm
    landing_button_width = "250px"          # breedte van de knoppen
    landing_button_height = "2.05rem"       # hoogte van de knoppen
    landing_button_font_size = "1.8rem"    # tekstgrootte in de knoppen
    landing_button_gap = "1.8rem"          # verticale ruimte tussen knoppen
    # Positie en stijl van de Ribbedebie-hoofdtekst
    ribbedebie_left = "5.2rem"              # afstand vanaf linkerkant scherm
    ribbedebie_top = "11vh"                  # afstand vanaf bovenkant scherm
    ribbedebie_font_size = "clamp(2.25rem, 6.5vw, 7rem)"  # grootte hoofdtekst
    ribbedebie_letter_spacing = "-0.11em"   # ruimte tussen letters; negatief = dichter op elkaar
    ribbedebie_line_height = "0.78"         # regelhoogte van hoofdtekst
    # Animatie-tweaks Ribbedebie
    TITLE_ANIMATION_SECONDS = 20  # Totale duur van 1 volledige cyclus in seconden: Ribbedebie -> stofwolk -> subtekst -> Ribbedebie terug
    # Hoofdtekst: "Ribbedebie"
    MAIN_FADE_IN_UNTIL = 12        # tot dit percentage fade Ribbedebie in van onzichtbaar naar zichtbaar
    MAIN_VISIBLE_UNTIL = 36        # tot dit percentage blijft Ribbedebie volledig zichtbaar
    MAIN_DISAPPEAR_MID = 50        # rond dit percentage is Ribbedebie halverwege het verdwijnen
    MAIN_GONE_FROM = 60            # vanaf dit percentage is Ribbedebie helemaal verdwenen
    MAIN_GONE_UNTIL = 90           # tot dit percentage blijft Ribbedebie weg
    MAIN_RESET_AT = 89             # hier wordt Ribbedebie onzichtbaar teruggezet naar normale grootte
    # Subtekst: "WIELRENDASHBOARD VOOR / STATISTIEKEN, INZICHTEN & ONDERHOUD"
    SUBTEXT_SHOW_FROM = 63        # Vanaf dit percentage begint de subtekst langzaam te verschijnen
    SUBTEXT_FULL_FROM = 70        # Vanaf dit percentage is de subtekst volledig zichtbaar
    SUBTEXT_FULL_UNTIL = 80       # Tot dit percentage blijft de subtekst volledig zichtbaar
    SUBTEXT_HIDE_FROM = 88       # Vanaf dit percentage verdwijnt de subtekst weer, voordat Ribbedebie terugkomt
    # Stofwolk laag A: de scherpere/kleinere gele wolk
    DUST_START_A = 32             # Vanaf dit percentage begint de eerste stofwolk zichtbaar te worden
    DUST_PEAK_A = 58              # Rond dit percentage is stofwolk A het felst/grootst
    DUST_END_A = 100              # Bij dit percentage is stofwolk A volledig verdwenen
    # Stofwolk laag B: de bredere/zachtere gele wolk
    DUST_START_B = 36             # Vanaf dit percentage begint de tweede, bredere stofwolk zichtbaar te worden
    DUST_PEAK_B = 62              # Rond dit percentage is stofwolk B het felst/grootst
    DUST_END_B = 100              # Bij dit percentage is stofwolk B volledig verdwenen
    if landing_images:
        frame_css = ""
        total_frames = len(landing_images)
        for index, img_b64 in enumerate(landing_images):
            start_pct = round((index / total_frames) * 100, 4)
            end_pct = round(((index + 1) / total_frames) * 100, 4)
            frame_css += f"""
            {start_pct}% {{
                background-image: url('data:image/png;base64,{img_b64}');
            }}
            {end_pct}% {{
                background-image: url('data:image/png;base64,{img_b64}');
            }}
            """
    else:
        frame_css = """
        0%, 100% {
            background:
                radial-gradient(circle at 20% 20%, rgba(37,99,235,0.45), transparent 30%),
                radial-gradient(circle at 80% 30%, rgba(14,165,233,0.35), transparent 28%),
                linear-gradient(135deg, #0b1726 0%, #12304f 45%, #1d4ed8 100%);
        }
        """
    render_safe_html(
        f"""
        <style>
        [data-testid="stSidebar"] {{
            display: none;
        }}
        header[data-testid="stHeader"] {{
            background: transparent;
        }}
        .block-container {{
            max-width: 100% !important;
            padding: 0 !important;
        }}
        .stApp {{
            background: #061221;
        }}
        .stApp::before {{
            content: "";
            position: fixed;
            inset: 0;
            z-index: 0;
            background-size: cover;
            background-position: center center;
            animation: pedalFrames 0.85s steps(1, end) infinite;
            transform: scale(1.02);
        }}
        .stApp::after {{
            content: "";
            position: fixed;
            inset: 0;
            z-index: 0;
            background:
                linear-gradient(
                    90deg,
                    rgba(2, 8, 23, 0.46) 0%,
                    rgba(2, 8, 23, 0.22) 34%,
                    rgba(2, 8, 23, 0.04) 64%,
                    rgba(2, 8, 23, 0.20) 100%
                );
            pointer-events: none;
        }}
        [data-testid="stAppViewContainer"] > .main {{
            position: relative;
            z-index: 1;
        }}
        .ribbedebie-title {{
            position: fixed;
            left: {ribbedebie_left};
            top: {ribbedebie_top};
            z-index: 5;
            display: inline-block;
            font-size: {ribbedebie_font_size};
            font-weight: 1000;
            line-height: {ribbedebie_line_height};
            margin: 0;
            letter-spacing: {ribbedebie_letter_spacing};
            color: #ffe600 !important;
            text-shadow:
                0 12px 30px rgba(0,0,0,0.82),
                0 0 24px rgba(255,230,0,1),
                0 0 62px rgba(255,119,0,0.78),
                0 0 120px rgba(255,230,0,0.42);
            animation: none;
        }}
        .ribbedebie-word {{
            display: inline-block;
            position: relative;
        }}
        .ribbedebie-text {{
            position: relative;
            z-index: 1;
            display: inline-block;
            animation: ribbedebieVanish {TITLE_ANIMATION_SECONDS}s linear infinite;
            transform-origin: center center;
            will-change: transform, opacity, filter;
        }}
        .ribbedebie-subtext {{
            position: absolute;
            left: 50%;
            top: 56%;
            z-index: 1;
            display: flex;
            flex-direction: column;
            align-items: center;
            gap: 0.10em;
            white-space: nowrap;
            opacity: 0;
            transform: translate(-50%, -50%) scale(1);
            transform-origin: center center;
            font-size: 0.26em;
            font-weight: 950;
            letter-spacing: 0.045em;
            line-height: 1.05;
            text-align: center;
            color: #ffe600 !important;
            text-shadow:
                0 6px 14px rgba(0,0,0,0.78),
                0 0 10px rgba(255,230,0,0.95),
                0 0 24px rgba(255,119,0,0.62),
                0 0 48px rgba(255,230,0,0.34);
            animation: ribbedebieSubtext {TITLE_ANIMATION_SECONDS}s linear infinite;
            will-change: opacity, filter, transform;
        }}
        .ribbedebie-subtext span {{
            display: block;
        }}
        .ribbedebie-word::before,
        .ribbedebie-word::after {{
            content: "";
            position: absolute;
            left: 50%;
            top: 50%;
            z-index: 2;
            pointer-events: none;
            opacity: 0;
            border-radius: 999px;
            transform: translate(-50%, -50%) scale(0.15);
            will-change: transform, opacity, filter;
        }}
        .ribbedebie-word::before {{
            width: 1.8em;
            height: 0.9em;
            filter: blur(8px);
            background:
                radial-gradient(circle at 30% 50%, rgba(255,230,0,0.95) 0%, rgba(255,230,0,0.65) 28%, rgba(255,230,0,0) 68%),
                radial-gradient(circle at 55% 35%, rgba(255,205,0,0.85) 0%, rgba(255,205,0,0.45) 24%, rgba(255,205,0,0) 62%),
                radial-gradient(circle at 72% 62%, rgba(255,180,0,0.75) 0%, rgba(255,180,0,0.30) 22%, rgba(255,180,0,0) 58%);
            animation: dustLocalA {TITLE_ANIMATION_SECONDS}s linear infinite;
        }}
        .ribbedebie-word::after {{
            width: 2.6em;
            height: 1.25em;
            filter: blur(12px);
            background:
                radial-gradient(circle at 22% 52%, rgba(255,230,0,0.82) 0%, rgba(255,230,0,0.42) 24%, rgba(255,230,0,0) 62%),
                radial-gradient(circle at 48% 38%, rgba(255,200,0,0.68) 0%, rgba(255,200,0,0.30) 22%, rgba(255,200,0,0) 58%),
                radial-gradient(circle at 72% 56%, rgba(255,170,0,0.58) 0%, rgba(255,170,0,0.22) 18%, rgba(255,170,0,0) 54%);
            animation: dustLocalB {TITLE_ANIMATION_SECONDS}s linear infinite;
        }}
                @keyframes ribbedebieVanish {{
            0% {{
                opacity: 0;
                filter: blur(5px);
                transform: scale(1);
            }}
            {MAIN_FADE_IN_UNTIL}% {{
                opacity: 1;
                filter: blur(0px);
                transform: scale(1);
            }}
            {MAIN_VISIBLE_UNTIL}% {{
                opacity: 1;
                filter: blur(0px);
                transform: scale(1);
            }}
            {MAIN_DISAPPEAR_MID}% {{
                opacity: 0.35;
                filter: blur(2px);
                transform: scale(0.55);
            }}
            {MAIN_GONE_FROM}% {{
                opacity: 0;
                filter: blur(5px);
                transform: scale(0.18);
            }}
            {MAIN_GONE_UNTIL}% {{
                opacity: 0;
                filter: blur(5px);
                transform: scale(0.18);
            }}
            {MAIN_RESET_AT}% {{
                opacity: 0;
                filter: blur(5px);
                transform: scale(1);
            }}
            100% {{
                opacity: 0;
                filter: blur(5px);
                transform: scale(1);
            }}
        }}
        @keyframes ribbedebieSubtext {{
            0%, {SUBTEXT_SHOW_FROM}% {{
                opacity: 0;
                filter: blur(5px);
                transform: translate(-50%, -50%) scale(1);
            }}
            {SUBTEXT_FULL_FROM}% {{
                opacity: 1;
                filter: blur(0px);
                transform: translate(-50%, -50%) scale(1);
            }}
            {SUBTEXT_FULL_UNTIL}% {{
                opacity: 1;
                filter: blur(0px);
                transform: translate(-50%, -50%) scale(1);
            }}
            {SUBTEXT_HIDE_FROM}%, 100% {{
                opacity: 0;
                filter: blur(4px);
                transform: translate(-50%, -50%) scale(1);
            }}
        }}
        @keyframes dustLocalA {{
            0%, {DUST_START_A}% {{
                opacity: 0;
                transform: translate(-50%, -50%) scale(0.10);
            }}
            46% {{
                opacity: 0.28;
                transform: translate(-50%, -50%) scale(0.42);
            }}
            {DUST_PEAK_A}% {{
                opacity: 0.82;
                transform: translate(-50%, -50%) scale(0.95);
            }}
            72% {{
                opacity: 0.36;
                transform: translate(-50%, -50%) scale(1.35);
            }}
            {DUST_END_A}% {{
                opacity: 0;
                transform: translate(-50%, -50%) scale(1.70);
            }}
        }}
        @keyframes dustLocalB {{
            0%, {DUST_START_B}% {{
                opacity: 0;
                transform: translate(-50%, -50%) scale(0.08);
            }}
            50% {{
                opacity: 0.22;
                transform: translate(-50%, -50%) scale(0.36);
            }}
            {DUST_PEAK_B}% {{
                opacity: 0.52;
                transform: translate(-50%, -50%) scale(0.78);
            }}
            76% {{
                opacity: 0.22;
                transform: translate(-50%, -50%) scale(1.18);
            }}
            {DUST_END_B}% {{
                opacity: 0;
                transform: translate(-50%, -50%) scale(1.50);
            }}
        }}
            .st-key-landing_btn_refresh,
            .st-key-landing_btn_overview,
            .st-key-landing_btn_goal,
            .st-key-landing_btn_rides,
            .st-key-landing_btn_eddington,
            .st-key-landing_btn_maintenance {{
                position: fixed;
                left: {landing_button_left};
                z-index: 7;
                width: {landing_button_width} !important;
            }}
            .st-key-landing_btn_maintenance {{
                bottom: {landing_button_bottom};
            }}
            .st-key-landing_btn_eddington {{
                bottom: calc({landing_button_bottom} + ({landing_button_height} + {landing_button_gap}) * 1);
            }}
            .st-key-landing_btn_rides {{
                bottom: calc({landing_button_bottom} + ({landing_button_height} + {landing_button_gap}) * 2);
            }}
            .st-key-landing_btn_goal {{
                bottom: calc({landing_button_bottom} + ({landing_button_height} + {landing_button_gap}) * 3);
            }}
            .st-key-landing_btn_overview {{
                bottom: calc({landing_button_bottom} + ({landing_button_height} + {landing_button_gap}) * 4);
            }}
            .st-key-landing_btn_refresh {{
                bottom: calc({landing_button_bottom} + ({landing_button_height} + {landing_button_gap}) * 5);
            }}
            .st-key-landing_btn_refresh div.stButton,
            .st-key-landing_btn_overview div.stButton,
            .st-key-landing_btn_goal div.stButton,
            .st-key-landing_btn_rides div.stButton,
            .st-key-landing_btn_eddington div.stButton,
            .st-key-landing_btn_maintenance div.stButton {{
                width: {landing_button_width} !important;
                margin: 0 !important;
            }}
            .st-key-landing_btn_refresh div.stButton > button,
            .st-key-landing_btn_overview div.stButton > button,
            .st-key-landing_btn_goal div.stButton > button,
            .st-key-landing_btn_rides div.stButton > button,
            .st-key-landing_btn_eddington div.stButton > button,
            .st-key-landing_btn_maintenance div.stButton > button {{
                width: {landing_button_width} !important;
                min-height: {landing_button_height} !important;
                padding: 0.12rem 0.55rem !important;
                border-radius: 0.62rem !important;
                color: #ffffff !important;
                font-size: {landing_button_font_size} !important;
                font-weight: 950 !important;
                border: 2px solid rgba(255,255,255,0.62) !important;
                box-shadow:
                    0 12px 24px rgba(0,0,0,0.50),
                    inset 0 1px 0 rgba(255,255,255,0.35),
                    0 0 18px rgba(255,255,255,0.12) !important;
                transition: transform 160ms ease, filter 160ms ease, box-shadow 160ms ease !important;
            }}
            .st-key-landing_btn_refresh div.stButton > button:hover,
            .st-key-landing_btn_overview div.stButton > button:hover,
            .st-key-landing_btn_goal div.stButton > button:hover,
            .st-key-landing_btn_rides div.stButton > button:hover,
            .st-key-landing_btn_eddington div.stButton > button:hover,
            .st-key-landing_btn_maintenance div.stButton > button:hover {{
                transform: translateX(8px) scale(1.025);
                filter: brightness(1.18) saturate(1.32);
                box-shadow:
                    0 18px 42px rgba(0,0,0,0.68),
                    0 0 28px rgba(255,255,255,0.26) !important;
            }}
            .st-key-landing_btn_refresh div.stButton > button p,
            .st-key-landing_btn_overview div.stButton > button p,
            .st-key-landing_btn_goal div.stButton > button p,
            .st-key-landing_btn_rides div.stButton > button p,
            .st-key-landing_btn_eddington div.stButton > button p,
            .st-key-landing_btn_maintenance div.stButton > button p {{
                color: #ffffff !important;
                font-weight: 950 !important;
                font-size: {landing_button_font_size} !important;
            }}
        .st-key-landing_btn_overview div.stButton > button {{
            background: linear-gradient(135deg, #0057ff 0%, #00d4ff 52%, #00ffb3 100%) !important;
        }}
        .st-key-landing_btn_goal div.stButton > button {{
            background: linear-gradient(135deg, #00b341 0%, #aaff00 52%, #fff200 100%) !important;
        }}
        .st-key-landing_btn_rides div.stButton > button {{
            background: linear-gradient(135deg, #ff006a 0%, #ff4d00 52%, #ffd000 100%) !important;
        }}
        .st-key-landing_btn_eddington div.stButton > button {{
            background: linear-gradient(135deg, #7c3aed 0%, #ec4899 52%, #facc15 100%) !important;
        }}
                .st-key-landing_btn_maintenance div.stButton > button {{
            background: linear-gradient(135deg, #0f172a 0%, #2563eb 52%, #22c55e 100%) !important;
        }}
        .st-key-landing_btn_refresh div.stButton > button {{
            background: linear-gradient(135deg, #111827 0%, #2563eb 52%, #06b6d4 100%) !important;
        }}
        .landing-board-ticker-wrap {{
            position: fixed;
            z-index: 6;
            left: 33.2vw;
            top: 47.8vh;
            width: 21.5vw;
            height: 8.25vh;
            overflow: hidden;
            background: rgba(0, 0, 0, 1);
            border-radius: 0.35rem;
            box-shadow:
                inset 0 0 12px rgba(255, 230, 0, 0.28),
                0 8px 24px rgba(0, 0, 0, 0.45);
            pointer-events: none;
        }}
        .landing-board-ticker {{
            display: inline-block;
            white-space: nowrap;
            padding-left: 100%;
            font-family: "Courier New", monospace;
            font-size: clamp(0.75rem, 1.45vw, 1.45rem);
            font-weight: 900;
            line-height: 10vh;
            letter-spacing: 0.08em;
            color: #ffe600;
            text-shadow:
                0 0 4px rgba(255, 230, 0, 1),
                0 0 10px rgba(255, 166, 0, 0.85),
                0 0 18px rgba(255, 80, 0, 0.65);
            animation: landingTicker 32s linear infinite;
        }}
        @keyframes landingTicker {{
            0% {{
                transform: translateX(0);
            }}
            100% {{
                transform: translateX(-100%);
            }}
        }}
        @keyframes pedalFrames {{
            {frame_css}
        }}
        @media (max-width: 900px) {{
            .block-container {{
                padding-left: 1.4rem !important;
                padding-top: 8vh !important;
            }}
            .ribbedebie-title {{
                font-size: clamp(2.25rem, 6.5vw, 7rem);
            }}
            div.stButton,
            div.stButton > button {{
                width: min(320px, calc(100vw - 2.8rem)) !important;
            }}
        }}
        </style>
        """
    )
    render_safe_html(
        f"""<div class="landing-board-ticker-wrap">
<div class="landing-board-ticker">{ticker_text}</div>
</div>"""
    )
    render_safe_html(
        """
        <div class="ribbedebie-title">
            <span class="ribbedebie-word">
                <span class="ribbedebie-text">Ribbedebie</span>
                <span class="ribbedebie-subtext">
                    <span>WIELRENDASHBOARD VOOR</span>
                    <span>STATISTIEKEN, INZICHTEN &amp; ONDERHOUD</span>
                </span>
            </span>
        </div>
        """
    )
    if not screensaver_mode:
        with st.container(key="landing_button_area"):
            with st.container(key="landing_btn_refresh"):
                render_refresh_button(
                    button_label="↻        Data verversen",
                    button_key="landing_refresh_data",
                )
            with st.container(key="landing_btn_overview"):
                if st.button("Overzicht", key="landing_overzicht"):
                    st.session_state.show_landing = False
                    st.session_state.dashboard_page = "Overzicht"
                    st.session_state.period_view = "Jaar"
                    clear_overview_filter_state()
                    st.query_params.clear()
                    st.rerun()
            with st.container(key="landing_btn_goal"):
                if st.button("10.000 km", key="landing_goal"):
                    st.session_state.show_landing = False
                    st.session_state.dashboard_page = "10.000 km"
                    st.session_state.animate_goal_gauge = True
                    st.query_params.clear()
                    st.rerun()
            with st.container(key="landing_btn_rides"):
                rides_label = f"🚴    Ritten      {ride_assignment_status_icon()}"
                if st.button(rides_label, key="landing_ritten"):
                    st.session_state.show_landing = False
                    st.session_state.dashboard_page = "Ritten"
                    st.query_params.clear()
                    st.rerun()
            with st.container(key="landing_btn_eddington"):
                if st.button("Eddington", key="landing_eddington"):
                    st.session_state.show_landing = False
                    st.session_state.dashboard_page = "Eddington"
                    st.query_params.clear()
                    st.rerun()
            with st.container(key="landing_btn_maintenance"):
                maintenance_label = f"⚙      Onderhoud   {maintenance_status_icon()}"
                if st.button(maintenance_label, key="landing_maintenance"):
                    st.session_state.show_landing = False
                    st.session_state.dashboard_page = "Onderhoud"
                    st.query_params.clear()
                    st.rerun()
if "show_landing" not in st.session_state:
    st.session_state.show_landing = True
page_param = st.query_params.get("page", None)
period_param = st.query_params.get("period", None)
landing_param = st.query_params.get("landing", None)
mode_param = st.query_params.get("mode", None)
if landing_param == "1":
    st.session_state.show_landing = True
if mode_param == "screensaver":
    st.session_state.show_landing = True
    st.session_state.screensaver_mode = True
else:
    st.session_state.screensaver_mode = False
if landing_param == "0":
    st.session_state.show_landing = False
    if page_param in ["Overzicht", "10.000 km", "Ritten", "Eddington", "Onderhoud"]:
        st.session_state.dashboard_page = page_param
    if period_param in ["Jaar", "Maand", "Week", "Dag"]:
        st.session_state.period_view = period_param
if st.session_state.show_landing:
    render_landing_page()
    st.stop()
dashboard_bg_b64 = load_dashboard_bg()
if dashboard_bg_b64:
    dashboard_bg_css = f"""
    .stApp {{
        background-image:
            linear-gradient(
                rgba(246, 248, 250, 0.32),
                rgba(246, 248, 250, 0.32)
            ),
            url("data:image/png;base64,{dashboard_bg_b64}") !important;
        background-size: cover !important;
        background-position: center center !important;
        background-attachment: fixed !important;
        background-repeat: no-repeat !important;
        background-color: #f3f4f6 !important;
    }}
    [data-testid="stAppViewContainer"] {{
        background: transparent !important;
    }}
    [data-testid="stAppViewContainer"] > .main {{
        background: transparent !important;
    }}
    .main .block-container {{
        background: transparent !important;
    }}
    """
else:
    dashboard_bg_css = """
    .stApp {
        background:
            linear-gradient(135deg, #eef2f6 0%, #dde4ea 45%, #cfd8e1 100%) !important;
    }
    [data-testid="stAppViewContainer"] {
        background: transparent !important;
    }
    [data-testid="stAppViewContainer"] > .main {
        background: transparent !important;
    }
    .main .block-container {
        background: transparent !important;
    }
    """
render_safe_html(
    f"""
    <style>
    {dashboard_bg_css}
    html,
    body,
    [data-testid="stAppViewContainer"],
    [data-testid="stAppViewContainer"] > .main {{
        background: transparent !important;
    }}
    header[data-testid="stHeader"] {{
        background: transparent !important;
        height: 0 !important;
        min-height: 0 !important;
        border: none !important;
        box-shadow: none !important;
    }}
    header[data-testid="stHeader"] * {{
        background: transparent !important;
    }}
    header[data-testid="stHeader"]::before,
    header[data-testid="stHeader"]::after {{
        display: none !important;
        content: none !important;
    }}
    [data-testid="stToolbar"] {{
        background: transparent !important;
        right: 0.5rem !important;
        top: 0.35rem !important;
    }}
    [data-testid="stDecoration"] {{
        display: none !important;
    }}
    .block-container {{
        padding-top: 0.75rem !important;
        padding-bottom: 1rem !important;
        padding-left: 1.8rem !important;
        padding-right: 1.8rem !important;
        max-width: 100% !important;
    }}
    section[data-testid="stSidebar"] {{
        background:
            linear-gradient(
                180deg,
                rgba(238, 242, 246, 0.88) 0%,
                rgba(203, 213, 225, 0.82) 100%
            ) !important;
        border-right: 1px solid rgba(15,23,42,0.18) !important;
        box-shadow: 8px 0 28px rgba(15,23,42,0.12);
    }}
    section[data-testid="stSidebar"] .block-container {{
        padding-top: 1rem !important;
    }}
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] span {{
        color: #111827 !important;
    }}
    section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] p {{
        color: #111827 !important;
        font-weight: 700;
    }}
    section[data-testid="stSidebar"] div[data-testid="stCaptionContainer"] p {{
        color: #334155 !important;
        font-weight: 600;
    }}
    .sidebar-ribbedebie {{
        font-size: 2.55rem;
        font-weight: 1000;
        line-height: 0.85;
        margin: 0.45rem 0 1.4rem 0;
        letter-spacing: -0.11em;
        color: #ffe600 !important;
        text-shadow:
            0 8px 18px rgba(0,0,0,0.72),
            0 0 16px rgba(255,230,0,1),
            0 0 34px rgba(255,119,0,0.72),
            0 0 70px rgba(255,230,0,0.42);
    }}
    h1, h2, h3, h4, h5, h6 {{
        color: #111827 !important;
    }}
    p, label, span {{
        color: #1f2937;
    }}
    div[data-testid="stMetric"] {{
        background: rgba(255,255,255,0.72) !important;
        border: 1px solid rgba(15,23,42,0.08);
        border-radius: 1rem;
        padding: 0.85rem 0.95rem;
        box-shadow: 0 8px 24px rgba(15,23,42,0.08);
        min-height: 108px;
        display: flex;
        flex-direction: column;
        justify-content: center;
    }}
    .custom-metric-card {{
        background: rgba(255,255,255,0.72) !important;
        border: 1px solid rgba(15,23,42,0.08);
        border-radius: 1rem;
        padding: 0.85rem 0.95rem;
        box-shadow: 0 8px 24px rgba(15,23,42,0.08);
        min-height: 108px;
        display: flex;
        flex-direction: column;
        justify-content: center;
    }}
    .custom-metric-label {{
        font-size: 1rem !important;
        font-weight: 700 !important;
        color: #475569 !important;
        line-height: 1.15;
        margin-bottom: 0.35rem;
    }}
    .custom-metric-value {{
        font-size: 2rem !important;
        font-weight: 800 !important;
        line-height: 1.15;
        letter-spacing: -0.02em;
    }}
    div[data-testid="stMetricLabel"] {{
        font-size: 1rem !important;
        font-weight: 700 !important;
        color: #475569 !important;
    }}
    div[data-testid="stMetricLabel"] p {{
        color: #475569 !important;
        font-weight: 700 !important;
    }}
    div[data-testid="stMetricValue"] {{
        font-size: 2rem !important;
        font-weight: 800 !important;
        color: #1e293b !important;
    }}
    div[data-testid="stMetricValue"] div {{
        color: #1e293b !important;
    }}
    .nav-row-label {{
        font-size: 1.15rem;
        font-weight: 800;
        color: #0f172a;
        margin: 0.2rem 0 0.35rem 0;
    }}
    .dashboard-page-title {{
        font-size: 1.35rem;
        font-weight: 800;
        color: #0f172a;
        margin-bottom: 0.35rem;
    }}
    div[data-testid="stCaptionContainer"] p {{
        color: #475569 !important;
        font-weight: 600;
    }}
    div[data-testid="stPlotlyChart"] {{
        background: transparent !important;
        border-radius: 16px;
        padding: 0 !important;
        box-shadow: none !important;
        border: none !important;
        overflow: hidden !important;
    }}
    div[data-testid="stPlotlyChart"] > div {{
        overflow: hidden !important;
    }}
    div[data-testid="stPlotlyChart"] iframe {{
        overflow: hidden !important;
        border: 0 !important;
    }}
    .js-plotly-plot,
    .plot-container,
    .plotly,
    .svg-container {{
        overflow: hidden !important;
    }}
    div[data-testid="stDataFrame"] {{
        background: rgba(255,255,255,0.78) !important;
        border-radius: 14px;
        padding: 0.25rem;
        box-shadow: 0 10px 26px rgba(31,41,55,0.18);
    }}
    div.stButton > button {{
        width: 100%;
        border-radius: 0.7rem !important;
        min-height: 2.7rem;
        font-weight: 800;
        font-size: 1rem;
        border: 1px solid rgba(15,23,42,0.15);
        box-shadow: 0 4px 12px rgba(15,23,42,0.10);
    }}
    div.stButton > button[kind="primary"] {{
        border: 2px solid rgba(15,23,42,0.22);
    }}
    .st-key-sidebar_nav_overview div.stButton > button {{
        background: linear-gradient(135deg, #0057ff 0%, #00d4ff 52%, #00ffb3 100%) !important;
        color: white !important;
        border: 1px solid rgba(255,255,255,0.55) !important;
    }}
    .st-key-sidebar_nav_goal div.stButton > button {{
        background: linear-gradient(135deg, #00b341 0%, #aaff00 52%, #fff200 100%) !important;
        color: #052e16 !important;
        border: 1px solid rgba(255,255,255,0.55) !important;
    }}
    .st-key-sidebar_nav_rides div.stButton > button {{
        background: linear-gradient(135deg, #ff006a 0%, #ff4d00 52%, #ffd000 100%) !important;
        color: white !important;
        border: 1px solid rgba(255,255,255,0.55) !important;
    }}
    .st-key-sidebar_nav_eddington div.stButton > button {{
        background: linear-gradient(135deg, #7c3aed 0%, #ec4899 52%, #facc15 100%) !important;
        color: white !important;
        border: 1px solid rgba(255,255,255,0.55) !important;
    }}
    .st-key-sidebar_landing div.stButton > button {{
        background: linear-gradient(135deg, #334155 0%, #64748b 100%) !important;
        color: white !important;
        border: 1px solid rgba(255,255,255,0.45) !important;
    }}
    .st-key-sidebar_nav_overview div.stButton > button p,
        .st-key-sidebar_nav_rides div.stButton > button p,
        .st-key-sidebar_nav_eddington div.stButton > button p,
        .st-key-sidebar_landing div.stButton > button p {{
            color: white !important;
            font-weight: 850 !important;
}}
    .st-key-sidebar_nav_goal div.stButton > button p {{
        color: #052e16 !important;
        font-weight: 850 !important;
    }}
    [data-testid="stExpander"] {{
        background: rgba(255,255,255,0.54) !important;
        border: 1px solid rgba(15,23,42,0.12) !important;
        border-radius: 0.85rem !important;
        box-shadow: 0 4px 14px rgba(15,23,42,0.06);
    }}
    .streamlit-expanderHeader {{
        font-weight: 800 !important;
        color: #111827 !important;
    }}
    details {{
        background: rgba(255,255,255,0.54) !important;
        border-radius: 0.85rem !important;
        border: 1px solid rgba(15,23,42,0.12) !important;
    }}
    div[data-baseweb="select"] > div {{
        background-color: rgba(255,255,255,0.90) !important;
        color: #111827 !important;
        border-radius: 0.65rem !important;
    }}
    hr {{
        margin-top: 0.55rem !important;
        margin-bottom: 0.55rem !important;
        border-color: rgba(31,41,55,0.18) !important;
    }}
    </style>
    """
)
def delta_color(value):
    try:
        value = float(value)
        if value >= 0:
            return "#15803d"
        return "#dc2626"
    except (TypeError, ValueError):
        return "#111827"
def colored_metric(label, value_text, value):
    color = delta_color(value)
    render_safe_html(
        f"""
        <div class="custom-metric-card">
            <div class="custom-metric-label">
                {label}
            </div>
            <div class="custom-metric-value" style="color: {color};">
                {value_text}
            </div>
        </div>
        """
    )
def style_plotly(fig):
    fig.update_layout(
        paper_bgcolor="rgba(255,255,255,0)",
        plot_bgcolor="rgba(255,255,255,0)",
        font=dict(
            color=BAR_BLUE,
            size=15,
        ),
        margin=dict(l=20, r=20, t=44, b=18),
        title_font=dict(
            size=18,
            color="#1e293b",
        ),
    )
    fig.update_xaxes(
        showgrid=False,
        zeroline=False,
        color=BAR_BLUE,
        title_font=dict(
            size=17,
            color=BAR_BLUE,
        ),
        tickfont=dict(
            size=15,
            color=BAR_BLUE,
        ),
        automargin=True,
    )
    fig.update_yaxes(
        gridcolor="rgba(55,65,81,0.15)",
        zerolinecolor="rgba(55,65,81,0.10)",
        color=BAR_BLUE,
        title_font=dict(
            size=17,
            color=BAR_BLUE,
        ),
        tickfont=dict(
            size=15,
            color=BAR_BLUE,
        ),
        automargin=True,
    )
    return fig
def overview_moving_speed_by_period(rides_df, period_col):
    # Distance and moving time must refer to the same activities.
    if rides_df is None or rides_df.empty:
        return pd.Series(dtype=float)
    required = {"start_time", "distance_km", "moving_time_hours"}
    if not required.issubset(rides_df.columns):
        return pd.Series(dtype=float)
    start = pd.to_datetime(rides_df["start_time"], errors="coerce")
    distance = pd.to_numeric(rides_df["distance_km"], errors="coerce")
    hours = pd.to_numeric(rides_df["moving_time_hours"], errors="coerce")
    valid = start.notna() & distance.gt(0) & distance.lt(float("inf")) & hours.gt(0) & hours.lt(float("inf"))
    if not valid.any():
        return pd.Series(dtype=float)
    if period_col == "year":
        period = start.dt.year
    elif period_col in ("month_start", "week_start"):
        # Prefer the same period keys as the existing dashboard tables.
        freq = "M" if period_col == "month_start" else "W-MON"
        period = start.dt.to_period(freq).dt.start_time
        if period_col in rides_df.columns:
            existing = pd.to_datetime(rides_df[period_col], errors="coerce")
            period = existing.fillna(period)
    elif period_col == "day_start":
        period = start.dt.normalize()
    else:
        raise ValueError(f"Onbekende periode: {period_col}")
    grouped = pd.DataFrame({"period": period[valid], "km": distance[valid], "hours": hours[valid]})
    totals = grouped.groupby("period")[["km", "hours"]].sum()
    return totals["km"] / totals["hours"]


# overview-style-v2
OVERVIEW_ASCENT_KM_THRESHOLD = 10000
OVERVIEW_CHART_STYLES = {
    "distance": ("#2563eb", "↔"),
    "ascent": ("#16a34a", "△"),
    "moving_speed": ("#0891b2", "↻"),
    "power": ("#ea580c", "⚡"),
    "normalized_power": ("#d97706", "⚡"),
    "heart_rate": ("#e11d48", "♥"),
    "cadence": ("#0d9488", "↻"),
    "tss": ("#9333ea", "◇"),
}


def overview_duration_text(hours):
    import math
    try:
        hours = float(hours)
        if not math.isfinite(hours) or hours < 0:
            return "-"
    except (TypeError, ValueError):
        return "-"
    whole = int(hours + 0.5)
    weeks, remainder = divmod(whole, 168)
    days, remainder = divmod(remainder, 24)
    if weeks:
        return f"{weeks}w {days}d {remainder}u"
    if days:
        return f"{days}d {remainder}u"
    if 0 < hours < 1:
        return f"{max(1, round(hours * 60))} min"
    return f"{remainder}u"


def overview_ascent_text(meters):
    import math
    try:
        meters = float(meters)
        if not math.isfinite(meters):
            return "-"
    except (TypeError, ValueError):
        return "-"
    if meters >= OVERVIEW_ASCENT_KM_THRESHOLD:
        return f"{meters / 1000:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".") + " km"
    return f"{format_number_nl(meters)} m"


# overview-icons-v3
OVERVIEW_ICON_PATHS = {
    "distance": '<path d="M3 19h12a4 4 0 0 0 0-8H9a4 4 0 0 1 0-8h8"/><circle cx="3" cy="19" r="1.5"/><circle cx="20" cy="3" r="1.5"/>',
    "time": '<circle cx="12" cy="13" r="8"/><path d="M12 9v4l3 2M9 2h6M18 5l2 2"/>',
    "ascent": '<path d="M2 20 9 6l5 8 3-5 5 11H2ZM6 12l3 2 2-2"/>',
    "moving_speed": '<path d="M4 19a10 10 0 1 1 16 0M12 14l5-6M5 19h14"/><circle cx="12" cy="14" r="1.5"/>',
    "power": '<path d="m13 2-9 12h7l-1 8 10-12h-7Z"/>',
    "normalized_power": '<path d="M2 12h4l3-8 5 16 3-8h5"/>',
    "heart_rate": '<path d="M20.8 4.6a5.5 5.5 0 0 0-7.8 0L12 5.7l-1.1-1.1a5.5 5.5 0 0 0-7.8 7.8L12 21l8.8-8.6a5.5 5.5 0 0 0 0-7.8Z"/><path d="M4 12h4l2-3 3 6 2-3h5"/>',
    "cadence": '<path d="M20 7a9 9 0 1 0 1 8M20 2v5h-5"/><circle cx="12" cy="12" r="2"/><path d="m12 12 4 4h3"/>',
    "tss": '<path d="M3 3v18h18M7 16l4-5 4 2 5-7"/>',
    "energy": '<path d="M12 22c-4 0-7-3-7-7 0-4 4-7 5-11 0 4 3 5 4 8 2-2 2-4 2-5 2 3 3 5 3 8 0 4-3 7-7 7Z"/><path d="M9 18c0-2 2-3 3-5 2 2 3 3 3 5a3 3 0 0 1-6 0Z"/>',
    "activities": '<circle cx="5" cy="17" r="4"/><circle cx="19" cy="17" r="4"/><path d="m5 17 5-10 5 10H5m10 0 4-10h-3M8 7h4"/>',
}


def overview_icon_uri(icon, color):
    import base64
    path = OVERVIEW_ICON_PATHS[icon]
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64" '
           f'viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="1.8" '
           'stroke-linecap="round" stroke-linejoin="round">' + path + '</svg>')
    return 'data:image/svg+xml;base64,' + base64.b64encode(svg.encode('utf-8')).decode('ascii')


def render_overview_metric(label, value, color, icon, detail=""):
    uri = overview_icon_uri(icon, color)
    detail_html = f'<div class="rb-ov-detail">{component_html_escape(detail)}</div>' if detail else ''
    render_safe_html(f"""
        <div class="rb-ov-metric" style="--rb-accent:{color};">
            <div class="rb-ov-copy">
                <div class="rb-ov-label">{component_html_escape(label)}</div>
                <div class="rb-ov-value">{component_html_escape(value)}</div>
                {detail_html}
            </div>
            <div class="rb-ov-icon-box" aria-hidden="true">
                <div class="rb-ov-metric-icon" style="background-image:url('{uri}');"></div>
            </div>
        </div>
    """)


def overview_chart_icon(fig, spec, color):
    # Use the existing title band (44 px top margin), not an extra widget.
    # The paper coordinates keep the image aligned with the title when resized.
    fig.update_layout(title=dict(text=spec["title"], font=dict(color=color, size=17),
                                 xref="paper", x=0, xanchor="left",
                                 yref="container", y=0.985, yanchor="top"))
    fig.add_layout_image(dict(source=overview_icon_uri(spec["key"], color),
                              xref="paper", yref="paper", x=-0.008, y=1.108,
                              sizex=0.14, sizey=24/223,
                              xanchor="right", yanchor="middle",
                              sizing="contain", layer="above"))




def inject_overview_style_v2():
    render_safe_html("""<style>
    .rb-ov-metric {
        box-sizing:border-box; min-height:108px; height:100%;
        background:rgba(255,255,255,.82); border:2px solid var(--rb-accent);
        border-radius:1rem; padding:.68rem .78rem;
        box-shadow:0 6px 20px rgba(15,23,42,.07);
        display:flex; align-items:center; justify-content:space-between; gap:.38rem;
        container-type:inline-size;
    }
    .rb-ov-copy {min-width:0; flex:1; display:flex; flex-direction:column; gap:.3rem;}
    .rb-ov-label {color:#475569;font-size:.86rem;font-weight:650;line-height:1.2;}
    .rb-ov-value {font-size:clamp(1.05rem,1.48vw,1.85rem);font-weight:850;line-height:1.15;color:#1e293b;font-variant-numeric:tabular-nums;letter-spacing:-.03em;overflow-wrap:anywhere;}
    .rb-ov-icon-box {width:40px;height:40px;flex:0 0 40px;border-radius:10px;
        background:rgba(148,163,184,.08);background:color-mix(in srgb,var(--rb-accent) 9%,transparent);
        display:flex;align-items:center;justify-content:center;}
    .rb-ov-metric-icon {width:32px;height:32px;background-size:contain;background-position:center;background-repeat:no-repeat;}
    @container (max-width: 180px) {
        .rb-ov-icon-box {width:32px;height:32px;flex-basis:32px;}
        .rb-ov-metric-icon {width:26px;height:26px;}
        .rb-ov-value {font-size:clamp(.95rem,9cqw,1.25rem);}
    }
    .rb-ov-detail {font-size:.72rem;color:#64748b;line-height:1.1;}
    .rb-ov-caption {font-size:.75rem;color:#64748b;margin:0;line-height:1.25;}
    .st-key-period_jaar button[kind="primary"],
    .st-key-period_maand button[kind="primary"],
    .st-key-period_week button[kind="primary"],
    .st-key-period_dag button[kind="primary"] {
        background:linear-gradient(135deg,#dceeff,#d7fbf2) !important;
        border:1px solid #009ab0 !important; color:#075985 !important;
        box-shadow:0 2px 8px rgba(0,120,160,.12) !important;
    }
    .st-key-period_jaar button[kind="primary"] p,
    .st-key-period_maand button[kind="primary"] p,
    .st-key-period_week button[kind="primary"] p,
    .st-key-period_dag button[kind="primary"] p {color:#075985 !important;font-weight:750 !important;}
    </style>""")


def render_overview_charts(plot_df, period_col, period_name, chart_key_prefix, speed_rides=None):
    if plot_df.empty:
        st.info(f"Geen {period_name.lower()}data voor deze filters.")
        return
    if period_col in plot_df.columns:
        plot_df = plot_df.sort_values(period_col).copy()
    plot_df = plot_df.copy()
    if speed_rides is not None and period_col in plot_df.columns:
        speed = overview_moving_speed_by_period(speed_rides, period_col)
        period_keys = (pd.to_numeric(plot_df[period_col], errors="coerce")
                       if period_col == "year" else pd.to_datetime(plot_df[period_col], errors="coerce"))
        plot_df["overview_moving_speed_kmh"] = period_keys.map(speed)
    chart_specs = [
        {
            "col": "distance_km_sum",
            "title": f"Afstand per {period_name.lower()}",
            "y_title": "km",
            "key": "distance",
        },
        {
            "col": "ascent_m_sum",
            "title": f"Hoogtemeters per {period_name.lower()}",
            "y_title": "m",
            "key": "ascent",
        },
        {
            "col": "overview_moving_speed_kmh",
            "title": f"Gemiddelde bewegingssnelheid per {period_name.lower()}",
            "y_title": "km/u",
            "key": "moving_speed",
        },
        {
            "col": "avg_power_mean",
            "title": f"Gemiddeld vermogen per {period_name.lower()}",
            "y_title": "watt",
            "key": "power",
        },
        {
            "col": "normalized_power_mean",
            "title": f"Normalized power per {period_name.lower()}",
            "y_title": "watt",
            "key": "normalized_power",
        },
        {
            "col": "avg_heart_rate_mean",
            "title": f"Gemiddelde hartslag per {period_name.lower()}",
            "y_title": "bpm",
            "key": "heart_rate",
        },
        {
            "col": "avg_cadence_mean",
            "title": f"Gemiddelde cadans per {period_name.lower()}",
            "y_title": "rpm",
            "key": "cadence",
        },
        {
            "col": "tss_sum",
            "title": f"TSS score per {period_name.lower()}",
            "y_title": "TSS",
            "key": "tss",
        },
    ]
    available_specs = [
        spec
        for spec in chart_specs
        if spec["col"] in plot_df.columns and plot_df[spec["col"]].notna().any()
    ]
    selected_xaxis_range = get_selected_xaxis_range(period_col)
    needs_rerun = False
    reset_token = st.session_state.get("chart_reset_token", 0)
    for i in range(0, len(available_specs), 2):
        cols = st.columns(2)
        for j, spec in enumerate(available_specs[i:i + 2]):
            chart_df = plot_df.dropna(subset=[spec["col"]]).copy()
            if chart_df.empty:
                continue
            fig = px.bar(
                chart_df,
                x=period_col,
                y=spec["col"],
                title=spec["title"],
            )
            fig.update_layout(
                barmode="group",
                yaxis_title=spec["y_title"],
                height=285,
                autosize=True,
                dragmode="select",
                selectdirection="h",
            )
            color, symbol = OVERVIEW_CHART_STYLES.get(spec["key"], (BAR_BLUE, ""))
            fig.update_traces(marker_color=color, opacity=0.88)
            if selected_xaxis_range is not None:
                fig.update_xaxes(range=selected_xaxis_range)
            fig = style_plotly(fig)
            fig.update_layout(
                paper_bgcolor="rgba(255,255,255,0.65)",
                plot_bgcolor="rgba(255,255,255,0)",
            )
            overview_chart_icon(fig, spec, color)
            fig.update_xaxes(title_text=None, color="#475569", tickfont=dict(color="#475569", size=12))
            fig.update_yaxes(color="#475569", tickfont=dict(color="#475569", size=12),
                             title_font=dict(color="#475569", size=13), rangemode="tozero")
            # Older Plotly versions do not support rounded bars.
            if "barcornerradius" in fig.layout._valid_props:
                fig.update_layout(barcornerradius=4)
            if period_col == "year":
                first_year = 2013
                current_year = pd.Timestamp.today().year
                year_values = list(range(first_year, current_year + 1))
                fig.update_xaxes(
                    type="linear", tickmode="array", tickvals=year_values,
                    ticktext=[str(year) for year in year_values], tickformat="d",
                    range=[first_year - 0.6, current_year + 0.6],
                )
                fig.update_traces(marker_opacity=[
                    1.0 if year == current_year else 0.72
                    for year in pd.to_numeric(chart_df[period_col], errors="coerce")
                ], opacity=1.0)
            fig.update_layout(
                height=285,
                autosize=True,
                margin=dict(l=20, r=20, t=44, b=18),
                dragmode="select",
                selectdirection="h",
            )
            event = cols[j].plotly_chart(
                fig,
                width="stretch",
                key=f"{chart_key_prefix}_{spec['key']}_chart_{reset_token}",
                config={
                    "displayModeBar": True,
                    "modeBarButtonsToRemove": [
                        "zoom2d",
                        "pan2d",
                        "zoomIn2d",
                        "zoomOut2d",
                        "autoScale2d",
                        "resetScale2d",
                    ],
                    "displaylogo": False,
                    "scrollZoom": False,
                    "responsive": True,
                },
                on_select="rerun",
                selection_mode=("box", "lasso"),
            )
            if update_selected_period_values_from_event(event):
                needs_rerun = True
    if needs_rerun:
        st.rerun()
def merge_metric_and_total_plot(metric_plot, totals_plot, period_col):
    if metric_plot.empty:
        return totals_plot.copy()
    if totals_plot.empty:
        return metric_plot.copy()
    metric_plot = metric_plot.copy()
    totals_plot = totals_plot.copy()
    metric_plot = metric_plot.drop(
        columns=[
            col
            for col in metric_plot.columns
            if col in totals_plot.columns and col != period_col
        ],
        errors="ignore",
    )
    return metric_plot.merge(
        totals_plot,
        on=period_col,
        how="left",
    )
def filter_for_distance_and_time_totals(df, include_other_activities):
    if include_other_activities:
        return df.copy()
    return df[is_road_cycling_df(df)].copy()
def checkbox_selector(label, options, key_prefix, default_open=False, default_checked=False):
    if not options:
        return []
    with st.expander(f"{label} ({len(options)})", expanded=default_open):
        c1, c2 = st.columns(2)
        if c1.button("Alles aan", key=f"{key_prefix}_all_on"):
            for option in options:
                st.session_state[f"{key_prefix}_{option}"] = True
        if c2.button("Alles uit", key=f"{key_prefix}_all_off"):
            for option in options:
                st.session_state[f"{key_prefix}_{option}"] = False
        selected = []
        for option in options:
            checked = st.checkbox(
                str(option),
                value=st.session_state.get(f"{key_prefix}_{option}", default_checked),
                key=f"{key_prefix}_{option}",
            )
            if checked:
                selected.append(option)
        st.caption(f"{len(selected)}/{len(options)} geselecteerd")
        return selected
def aggregate_for_period_chart(df, period_col):
    if df.empty:
        return df
    agg_map = {}
    sum_cols = [
        "activities_count",
        "distance_km_sum",
        "elapsed_time_hours_sum",
        "timer_time_hours_sum",
        "moving_time_hours_sum",
        "tss_sum",
        "work_kj_sum",
        "ascent_m_sum",
        "descent_m_sum",
        "rides_with_power_count",
        "rides_with_hr_count",
        "rides_with_cadence_count",
        "rides_with_moving_time_count",
    ]
    weighted_mean_like_cols = [
        "avg_speed_kmh_mean",
        "avg_power_mean",
        "avg_heart_rate_mean",
        "avg_cadence_mean",
    ]
    plain_mean_cols = [
        "normalized_power_mean",
        "intensity_factor_mean",
        "max_heart_rate_mean",
    ]
    max_cols = ["longest_ride_km"]
    for col in sum_cols:
        if col in df.columns:
            agg_map[col] = lambda values: values.sum(min_count=1)
    for col in weighted_mean_like_cols:
        if col in df.columns:
            agg_map[col] = "mean"
    for col in plain_mean_cols:
        if col in df.columns:
            agg_map[col] = "mean"
    for col in max_cols:
        if col in df.columns:
            agg_map[col] = "max"
    out = df.groupby(period_col, dropna=False).agg(agg_map).reset_index()
    numeric_cols = [c for c in out.columns if c != period_col]
    for col in numeric_cols:
        out[col] = pd.to_numeric(out[col], errors="coerce")
    return out
def aggregate_for_day_chart(df):
    if df.empty or "start_time" not in df.columns:
        return pd.DataFrame()
    out = df.copy()
    out = out.dropna(subset=["start_time"]).copy()
    out["day_start"] = out["start_time"].dt.normalize()
    agg_map = {}
    sum_cols = {
        "distance_km": "distance_km_sum",
        "elapsed_time_min": "elapsed_time_min_sum",
        "moving_time_hours": "moving_time_hours_sum",
        "training_stress_score": "tss_sum",
        "total_work_kj": "work_kj_sum",
        "total_ascent_m": "ascent_m_sum",
    }
    mean_cols = {
        "avg_power": "avg_power_mean",
        "avg_heart_rate": "avg_heart_rate_mean",
        "avg_cadence": "avg_cadence_mean",
        "normalized_power": "normalized_power_mean",
    }
    for source_col in sum_cols:
        if source_col in out.columns:
            agg_map[source_col] = lambda values: values.sum(min_count=1)
    for source_col in mean_cols:
        if source_col in out.columns:
            agg_map[source_col] = "mean"
    grouped = out.groupby("day_start", dropna=False).agg(agg_map).reset_index()
    grouped["activities_count"] = out.groupby("day_start").size().values
    grouped = grouped.rename(columns={**sum_cols, **mean_cols})
    numeric_cols = [c for c in grouped.columns if c != "day_start"]
    for col in numeric_cols:
        grouped[col] = pd.to_numeric(grouped[col], errors="coerce")
    return grouped.sort_values("day_start")
def period_tile(label, key, selected=False):
    button_type = "primary" if selected else "secondary"
    if st.button(
        label,
        key=key,
        type=button_type,
        use_container_width=True,
    ):
        st.session_state.period_view = label
        st.session_state.selected_period_values = []
        st.session_state.chart_reset_token += 1
        st.query_params.clear()
        st.rerun()
def build_goal_progress_data(rides_df, goal_year, annual_goal_km=ANNUAL_GOAL_KM):
    today = pd.Timestamp.today().normalize()
    goal_rides = rides_df.copy()
    goal_rides = goal_rides[is_road_cycling_df(goal_rides)].copy()
    if "start_time" in goal_rides.columns:
        goal_rides = goal_rides.dropna(subset=["start_time"]).copy()
        goal_rides = goal_rides[goal_rides["start_time"].dt.year == goal_year].copy()
        if goal_year == today.year:
            goal_rides = goal_rides[
                goal_rides["start_time"].dt.normalize() <= today
            ].copy()
    elif "year" in goal_rides.columns:
        goal_rides = goal_rides[goal_rides["year"] == goal_year].copy()
    if "distance_km" not in goal_rides.columns:
        goal_rides["distance_km"] = 0.0
    goal_rides["distance_km"] = pd.to_numeric(
        goal_rides["distance_km"],
        errors="coerce",
    ).fillna(0.0)
    if "start_time" in goal_rides.columns and not goal_rides.empty:
        goal_rides["month"] = goal_rides["start_time"].dt.month
    else:
        goal_rides["month"] = pd.Series(dtype="float64")
    monthly_actual = (
        goal_rides.groupby("month")["distance_km"]
        .sum()
        .reindex(range(1, 13), fill_value=0)
        .reset_index()
    )
    monthly_actual.columns = ["month", "actual_km"]
    monthly_actual["month"] = monthly_actual["month"].astype(int)
    monthly_actual["month_label"] = monthly_actual["month"].map(MONTH_LABELS_NL)
    monthly_actual["target_km"] = annual_goal_km / 12
    monthly_actual["delta_vs_target_km"] = (
        monthly_actual["actual_km"] - monthly_actual["target_km"]
    )
    monthly_actual["delta_label"] = monthly_actual["delta_vs_target_km"].apply(
        lambda value: f"{format_signed_number_nl(value)} km"
    )
    monthly_actual["delta_label_color"] = monthly_actual["delta_vs_target_km"].apply(
        delta_color
    )
    year_start = pd.Timestamp(year=goal_year, month=1, day=1)
    year_end = pd.Timestamp(year=goal_year, month=12, day=31)
    if today < year_start:
        comparison_date = year_start
        days_elapsed = 0
    elif today > year_end:
        comparison_date = year_end
        days_elapsed = (year_end - year_start).days + 1
    else:
        comparison_date = today
        days_elapsed = (comparison_date - year_start).days + 1
    days_in_year = (year_end - year_start).days + 1
    actual_to_date = goal_rides["distance_km"].sum()
    expected_to_date = (
        annual_goal_km * days_elapsed / days_in_year if days_elapsed > 0 else 0
    )
    remaining_km = max(annual_goal_km - actual_to_date, 0)
    delta_vs_schedule = actual_to_date - expected_to_date
    current_month = comparison_date.month
    current_month_actual = monthly_actual.loc[
        monthly_actual["month"] == current_month,
        "actual_km",
    ].sum()
    target_through_prev_month = annual_goal_km * ((current_month - 1) / 12)
    target_through_current_month = annual_goal_km * (current_month / 12)
    days_in_current_month = calendar.monthrange(goal_year, current_month)[1]
    day_in_month = comparison_date.day
    current_month_target = annual_goal_km / 12
    current_month_target_to_date = (
        current_month_target * (day_in_month / days_in_current_month)
    )
    current_month_delta = current_month_actual - current_month_target
    return {
        "goal_rides": goal_rides,
        "monthly_df": monthly_actual,
        "goal_year": goal_year,
        "comparison_date": comparison_date,
        "actual_to_date": actual_to_date,
        "expected_to_date": expected_to_date,
        "remaining_km": remaining_km,
        "delta_vs_schedule": delta_vs_schedule,
        "current_month_actual": current_month_actual,
        "current_month_target": current_month_target,
        "current_month_target_to_date": current_month_target_to_date,
        "current_month_delta": current_month_delta,
        "annual_goal_km": annual_goal_km,
        "target_through_prev_month": target_through_prev_month,
        "target_through_current_month": target_through_current_month,
    }
def build_eddington_data(rides_df):
    eddington_rides = rides_df.copy()
    eddington_rides = eddington_rides[is_road_cycling_df(eddington_rides)].copy()
    if eddington_rides.empty or "distance_km" not in eddington_rides.columns:
        return {
            "eddington": 0,
            "eddington_df": pd.DataFrame(columns=["distance_km", "rides_at_least"]),
        }
    eddington_rides["distance_km"] = pd.to_numeric(
        eddington_rides["distance_km"],
        errors="coerce",
    ).fillna(0)
    distances = eddington_rides["distance_km"]
    max_distance = int(distances.max())
    rows = []
    for distance in range(1, max_distance + 1):
        rides_at_least = int((distances >= distance).sum())
        rows.append(
            {
                "distance_km": distance,
                "rides_at_least": rides_at_least,
            }
        )
    eddington_df = pd.DataFrame(rows)
    possible = eddington_df[
        eddington_df["rides_at_least"] >= eddington_df["distance_km"]
    ]
    if possible.empty:
        eddington = 0
    else:
        eddington = int(possible["distance_km"].max())
    return {
        "eddington": eddington,
        "eddington_df": eddington_df,
    }
def fit_semicircles_to_degrees(value):
    try:
        return float(value) * (180 / 2**31)
    except (TypeError, ValueError):
        return None
def fit_field(message, field_name):
    for field in message:
        if field.name == field_name:
            return field.value
    return None
def safe_float(value):
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None
def format_datetime_nl(value):
    dt = pd.to_datetime(value, errors="coerce")
    if pd.isna(dt):
        return ""
    return dt.strftime("%d-%m-%Y %H:%M:%S")
def get_ride_title(row):
    for col in ["title", "Titel", "activity_title", "Activiteitstitel"]:
        if col in row.index:
            value = row[col]
            if pd.notna(value) and str(value).strip():
                return str(value).strip()
    return str(row.get("file_name", ""))
@st.cache_data(show_spinner=False)
def load_fit_route(file_name):
    file_path = FIT_SELECTED_DIR / str(file_name)
    if not file_path.exists():
        return pd.DataFrame()
    rows = []
    try:
        fitfile = FitFile(str(file_path))
        fitfile.parse()
        for message in fitfile.get_messages("record"):
            lat_raw = fit_field(message, "position_lat")
            lon_raw = fit_field(message, "position_long")
            if lat_raw is None or lon_raw is None:
                continue
            lat = fit_semicircles_to_degrees(lat_raw)
            lon = fit_semicircles_to_degrees(lon_raw)
            if lat is None or lon is None:
                continue
            if not (-90 <= lat <= 90 and -180 <= lon <= 180):
                continue
            timestamp = fit_field(message, "timestamp")
            altitude = fit_field(message, "enhanced_altitude")
            if altitude is None:
                altitude = fit_field(message, "altitude")
            speed = fit_field(message, "enhanced_speed")
            if speed is None:
                speed = fit_field(message, "speed")
            rows.append(
                {
                    "timestamp": timestamp,
                    "lat": lat,
                    "lon": lon,
                    "distance_m": safe_float(fit_field(message, "distance")),
                    "altitude_m": safe_float(altitude),
                    "speed_mps": safe_float(speed),
                    "heart_rate": safe_float(fit_field(message, "heart_rate")),
                    "power": safe_float(fit_field(message, "power")),
                    "cadence": safe_float(fit_field(message, "cadence")),
                }
            )
    except Exception as e:
        st.warning(f"Route kon niet uit FIT-bestand worden gelezen: {e}")
        return pd.DataFrame()
    route = pd.DataFrame(rows)
    if route.empty:
        return route
    for col in [
        "distance_m",
        "altitude_m",
        "speed_mps",
        "heart_rate",
        "power",
        "cadence",
    ]:
        route[col] = pd.to_numeric(route[col], errors="coerce")
    route["distance_km"] = route["distance_m"] / 1000
    route["speed_kmh"] = route["speed_mps"] * 3.6
    return route
def apply_ride_bike_assignments_to_rides(rides_df):
    if rides_df is None or rides_df.empty or "file_name" not in rides_df.columns:
        return rides_df
    assignments = load_maintenance_input_sheet("fiets_rit_toewijzing")
    if (
        assignments is None
        or assignments.empty
        or "file_name" not in assignments.columns
        or "fiets" not in assignments.columns
    ):
        return rides_df
    assignment_source = assignments[["file_name", "fiets"]].copy()
    assignment_source["file_name"] = (
        assignment_source["file_name"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    assignment_source["fiets"] = (
        assignment_source["fiets"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    assignment_source = assignment_source[
        assignment_source["file_name"].ne("")
        & assignment_source["fiets"].ne("")
    ].copy()
    if assignment_source.empty:
        return rides_df
    fiets_by_file = dict(
        zip(
            assignment_source["file_name"],
            assignment_source["fiets"],
        )
    )
    out = rides_df.copy()
    if "fiets" not in out.columns:
        out["fiets"] = ""
    out["_assignment_file_name"] = (
        out["file_name"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    assigned_fiets = out["_assignment_file_name"].map(fiets_by_file)
    out["fiets"] = assigned_fiets.where(
        assigned_fiets.fillna("").astype(str).str.strip().ne(""),
        out["fiets"],
    )
    out = out.drop(columns=["_assignment_file_name"])
    return out
def unassigned_ride_warning_rows(rides_df):
    if rides_df is None or rides_df.empty:
        return pd.DataFrame()
    if "fiets" not in rides_df.columns:
        return pd.DataFrame()
    out = rides_df.copy()
    for col in [
        "fiets",
        "sport",
        "sub_sport",
    ]:
        if col not in out.columns:
            out[col] = ""
        out[col] = (
            out[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
    sport_text = (
        out["sport"].str.lower()
        + " "
        + out["sub_sport"].str.lower()
    )
    ignored_activity = (
        sport_text.str.contains("walking", regex=False)
        | sport_text.str.contains("hiking", regex=False)
    )
    missing_fiets = out["fiets"].eq("")
    return out[
        missing_fiets
        & ~ignored_activity
    ].copy()
def render_unassigned_ride_warning(rides_df):
    warning_rows = unassigned_ride_warning_rows(rides_df)
    if warning_rows.empty:
        return
    count = len(warning_rows)
    st.warning(
        f"⚠️ {count} rit(ten) zonder fiets-toewijzing. "
        "Wijs ze toe in de kolom Fiets, anders tellen ze niet mee "
        "voor onderhoudskilometers."
    )
    with st.expander("Niet-toegewezen ritten bekijken"):
        display_cols = [
            "start_time",
            "garmin_title",
            "distance_km",
            "sport",
            "sub_sport",
            "file_name",
        ]
        display_cols = [
            col
            for col in display_cols
            if col in warning_rows.columns
        ]
        preview = warning_rows.copy()
        if "start_time" in preview.columns:
            preview = preview.sort_values(
                "start_time",
                ascending=False,
            )
        preview = preview[display_cols].head(25).rename(
            columns={
                "start_time": "Start",
                "garmin_title": "Titel",
                "distance_km": "Afstand (km)",
                "sport": "Sport",
                "sub_sport": "Sub-sport",
                "file_name": "FIT file",
            }
        )
        st.dataframe(
            preview,
            width="stretch",
            hide_index=True,
        )
def ride_assignment_bike_options():
    bikes = load_maintenance_input_sheet("bikes")
    if bikes is None or bikes.empty:
        return []
    for col in [
        "roepnaam",
        "id",
        "volledige_naam",
    ]:
        if col not in bikes.columns:
            bikes[col] = ""
        bikes[col] = (
            bikes[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )
    options = []
    for row in bikes.to_dict("records"):
        bike_id = str(row.get("id", "")).strip()
        roepnaam = str(row.get("roepnaam", "")).strip()
        volledige_naam = str(row.get("volledige_naam", "")).strip()
        if not bike_id:
            continue
        label = roepnaam or volledige_naam or "Fiets"
        options.append(f"{label} ({bike_id})")
    return list(dict.fromkeys(options))
def save_ride_bike_assignments_from_table(edited_table, original_table):
    required_columns = [
        "FIT file",
        "Fiets",
    ]
    for col in required_columns:
        if col not in edited_table.columns or col not in original_table.columns:
            raise ValueError(f"Kolom ontbreekt in ritten-tabel: {col}")
    fiets_by_file = {}
    editor_state = st.session_state.get("rides_table_editor", {})
    edited_rows = editor_state.get("edited_rows", {})
    for row_idx, changes in edited_rows.items():
        if "Fiets" not in changes:
            continue
        try:
            source_row = original_table.iloc[int(row_idx)]
        except Exception:
            continue
        file_name = str(source_row.get("FIT file", "")).strip()
        new_fiets = "" if changes.get("Fiets") is None else str(changes.get("Fiets")).strip()
        old_fiets = "" if source_row.get("Fiets") is None else str(source_row.get("Fiets")).strip()
        if file_name and new_fiets != old_fiets:
            fiets_by_file[file_name] = new_fiets
    if not fiets_by_file:
        edited = edited_table[required_columns].copy()
        original = original_table[required_columns].copy()
        for df in [edited, original]:
            df["FIT file"] = df["FIT file"].fillna("").astype(str).str.strip()
            df["Fiets"] = df["Fiets"].fillna("").astype(str).str.strip()
        merged = edited.merge(
            original,
            on="FIT file",
            how="left",
            suffixes=("_new", "_old"),
        )
        changed = merged[
            merged["FIT file"].ne("")
            & merged["Fiets_new"].ne(merged["Fiets_old"].fillna(""))
        ].copy()
        fiets_by_file = dict(
            zip(
                changed["FIT file"],
                changed["Fiets_new"],
            )
        )
    if not fiets_by_file:
        return 0, []
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        if "fiets_rit_toewijzing" not in wb.sheetnames:
            raise ValueError("Tabblad fiets_rit_toewijzing ontbreekt.")
        ws = wb["fiets_rit_toewijzing"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        for required_col in [
            "file_name",
            "fiets",
        ]:
            if required_col not in header_to_col:
                raise ValueError(
                    f"Kolom ontbreekt in fiets_rit_toewijzing: {required_col}"
                )
        file_col = header_to_col["file_name"]
        fiets_col = header_to_col["fiets"]
        updated_files = set()
        for row_idx in range(2, ws.max_row + 1):
            file_name = ws.cell(row=row_idx, column=file_col).value
            file_name = "" if file_name is None else str(file_name).strip()
            if file_name not in fiets_by_file:
                continue
            ws.cell(
                row=row_idx,
                column=fiets_col,
            ).value = fiets_by_file[file_name]
            updated_files.add(file_name)
        missing_files = [
            file_name
            for file_name in fiets_by_file
            if file_name not in updated_files
        ]
        appended_files = set()
        display_to_sheet_columns = {
            "FIT file": "file_name",
            "Start": "start_time",
            "garmin_title": "garmin_title",
            "Afstand (km)": "distance_km",
            "Sport": "sport",
            "Sub-sport": "sub_sport",
            "Fiets": "fiets",
        }
        if missing_files:
            original_by_file = original_table.copy()
            original_by_file["FIT file"] = (
                original_by_file["FIT file"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            original_by_file = original_by_file.set_index("FIT file", drop=False)
            for file_name in missing_files:
                if file_name not in original_by_file.index:
                    continue
                source_row = original_by_file.loc[file_name]
                if isinstance(source_row, pd.DataFrame):
                    source_row = source_row.iloc[0]
                target_row = ws.max_row + 1
                for display_col, sheet_col in display_to_sheet_columns.items():
                    if sheet_col not in header_to_col:
                        continue
                    if display_col == "Fiets":
                        value = fiets_by_file[file_name]
                    else:
                        value = source_row.get(display_col, "")
                    ws.cell(
                        row=target_row,
                        column=header_to_col[sheet_col],
                    ).value = value
                appended_files.add(file_name)
        changed_count = len(updated_files) + len(appended_files)
        still_missing_files = [
            file_name
            for file_name in missing_files
            if file_name not in appended_files
        ]
        if changed_count:
            wb.save(MAINTENANCE_FILE)
    finally:
        wb.close()
    return changed_count, still_missing_files
def remove_ride_assignment_rows_for_file(file_name):
    file_name = Path(str(file_name)).name.strip()
    if not file_name:
        return 0
    wb = load_workbook(MAINTENANCE_FILE)
    try:
        if "fiets_rit_toewijzing" not in wb.sheetnames:
            return 0
        ws = wb["fiets_rit_toewijzing"]
        header_to_col = {
            cell.value: cell.column
            for cell in ws[1]
            if cell.value
        }
        if "file_name" not in header_to_col:
            return 0
        file_col = header_to_col["file_name"]
        rows_to_delete = []
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=file_col).value
            value = "" if value is None else str(value).strip()
            if value == file_name:
                rows_to_delete.append(row_idx)
        for row_idx in sorted(rows_to_delete, reverse=True):
            ws.delete_rows(row_idx, 1)
        if rows_to_delete:
            wb.save(MAINTENANCE_FILE)
        return len(rows_to_delete)
    finally:
        wb.close()
def safe_deleted_fit_target_path(file_name):
    safe_name = Path(str(file_name)).name.strip()
    if not safe_name:
        raise ValueError("Geen geldige FIT-bestandsnaam.")
    FIT_DELETED_DIR.mkdir(parents=True, exist_ok=True)
    target_path = FIT_DELETED_DIR / safe_name
    if not target_path.exists():
        return target_path
    timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    return FIT_DELETED_DIR / f"{target_path.stem}_{timestamp}{target_path.suffix}"
def move_selected_ride_to_deleted(file_name, remove_assignment_rows=True):
    # fast_delete_no_xlsx_saves_v1
    safe_name = Path(str(file_name)).name.strip()
    if not safe_name:
        raise ValueError("Geen geldige FIT-bestandsnaam.")
    source_path = FIT_SELECTED_DIR / safe_name
    if not source_path.exists():
        raise FileNotFoundError(f"FIT-bestand niet gevonden: {source_path}")
    target_path = safe_deleted_fit_target_path(safe_name)
    shutil.move(
        str(source_path),
        str(target_path),
    )
    removed_assignment_rows = 0
    if remove_assignment_rows:
        removed_assignment_rows = remove_ride_assignment_rows_for_file(safe_name)
    return source_path, target_path, removed_assignment_rows
def remove_ride_rows_from_csv_file(path, file_name):
    # delete_ride_pipeline_source_cleanup_v1
    path = Path(path)
    safe_name = Path(str(file_name)).name.strip()
    if not safe_name or not path.exists():
        return 0
    try:
        df = pd.read_csv(path)
    except Exception:
        return 0
    if "file_name" not in df.columns:
        return 0
    values = (
        df["file_name"]
        .fillna("")
        .astype(str)
        .map(lambda value: Path(value).name.strip())
    )
    mask = values.eq(safe_name)
    removed_count = int(mask.sum())
    if removed_count:
        df.loc[~mask].to_csv(path, index=False, encoding="utf-8")
    return removed_count
def remove_deleted_ride_from_pipeline_sources(file_name):
    safe_name = Path(str(file_name)).name.strip()
    if not safe_name:
        return {}
    output_dir = PROJECT_DIR / "data" / "output"
    source_files = [
        output_dir / "rides.csv",
        output_dir / "rides_manifest.csv",
        output_dir / "rides_moving_metrics.csv",
    ]
    removed = {}
    for source_file in source_files:
        removed[source_file.name] = remove_ride_rows_from_csv_file(
            source_file,
            safe_name,
        )
    return removed
def format_removed_source_rows(removed_source_rows):
    if not removed_source_rows:
        return "geen"
    parts = [
        f"{name}: {count}"
        for name, count in removed_source_rows.items()
    ]
    return ", ".join(parts)
def render_ride_detail_page(rides_df):
    selected_file_name = st.session_state.get("selected_ride_file_name")
    if not selected_file_name:
        st.info("Geen rit geselecteerd. Ga naar de tab Ritten en klik een rit aan.")
        return
    selected = rides_df[
        rides_df["file_name"].astype(str) == str(selected_file_name)
    ].copy()
    if selected.empty:
        st.warning("Deze rit staat niet meer in de dashboarddata.")
        return
    ride = selected.iloc[0]
    title = get_ride_title(ride)
    c_back, c_title = st.columns([1, 5])
    with c_back:
        if st.button("← Terug", key="ride_detail_back", use_container_width=True):
            st.session_state.dashboard_page = "Ritten"
            st.rerun()
    with c_title:
        render_safe_html(f'<div class="dashboard-page-title">{title}</div>')
        st.caption(f"{format_datetime_nl(ride.get('start_time'))} · {selected_file_name}")
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric(
        "Afstand",
        f"{format_number_nl(ride.get('distance_km', 0))} km",
    )
    m2.metric(
        "Moving time",
        str(ride.get("moving_time_final_hms", "")),
    )
    m3.metric(
        "Gem. snelheid",
        f"{safe_float(ride.get('moving_avg_speed_estimated_kmh')) or safe_float(ride.get('avg_speed_kmh')) or 0:.1f} km/u",
    )
    m4.metric(
        "Hoogtemeters",
        f"{format_number_nl(ride.get('total_ascent_m', 0))} m",
    )
    m5.metric(
        "TSS",
        format_number_nl(ride.get("training_stress_score", 0)),
    )
    st.markdown("---")
    with st.expander("Rit verwijderen"):
        st.warning(
            "Dit verplaatst de FIT-file naar de deleted-map en ververst daarna de dashboarddata. "
            "Gebruik dit alleen voor dubbele of foutieve FIT-bestanden."
        )
        st.code(
            str(FIT_SELECTED_DIR / str(selected_file_name)),
            language="text",
        )
        confirm_delete_ride = st.checkbox(
            "Ik wil deze rit verwijderen uit het dashboard",
            key="confirm_delete_selected_ride",
        )
        recalculate_after_delete = st.toggle(
            "Na verwijderen direct herberekenen",
            value=True,
            key="delete_recalculate_after_ride_delete",
            help=(
                "Aan = volledig bijwerken van dashboard, ritkeuzes en onderhoud. "
                "Uit = snelle delete: rit verdwijnt direct uit lijsten/dropdowns, "
                "maar totalen en onderhoudskilometers worden pas exact na een normale refresh."
            ),
        )
        if not recalculate_after_delete:
            st.caption(
                "Snelle delete actief: de rit wordt direct uit de rittenlijst en ritkeuzes gehaald. "
                "Gebruik later 'Data verversen' voor exacte totalen en onderhoudsstanden."
            )
        # delete_recalculate_toggle_v1
        if st.button(
            "🗑️ Rit verwijderen",
            key="delete_selected_ride",
            disabled=not confirm_delete_ride,
            use_container_width=True,
        ):
            try:
                source_path, target_path, removed_assignment_rows = move_selected_ride_to_deleted(
                    selected_file_name,
                    remove_assignment_rows=recalculate_after_delete,
                )
                removed_source_rows = remove_deleted_ride_from_pipeline_sources(
                    selected_file_name
                )
                removed_combined_rows = 0
                removed_dashboard_rows = 0
                removed_maintenance_choice_rows = 0
                if recalculate_after_delete:
                    removed_combined_rows = remove_ride_rows_from_excel_sheet(
                        PROJECT_DIR / "data" / "output" / "rides_combined.xlsx",
                        "rides",
                        selected_file_name,
                    )
                    log = run_delete_ride_refresh()
                else:
                    log = (
                        "Snelle delete uitgevoerd zonder grote Excel-saves.\n"
                        "De FIT is verplaatst en de CSV-bronnen zijn opgeschoond.\n"
                        "De app verbergt ritten waarvan de FIT niet meer in selected_data staat.\n"
                        "Gebruik later de normale knop 'Data verversen' voor exacte totalen "
                        "en onderhoudsstanden."
                    )
                st.session_state.refresh_success = True
                st.session_state.refresh_log = (
                    "Rit verwijderd uit dashboard.\n"
                    f"Van: {source_path}\n"
                    f"Naar: {target_path}\n"
                    f"Verwijderde fiets-toewijzingrijen: {removed_assignment_rows}\n"
                    f"Verwijderde pipeline-bronrijen: {format_removed_source_rows(removed_source_rows)}\n"
                    f"Verwijderde rides_combined-rijen: {removed_combined_rows}\n"
                    f"Direct herberekend: {'ja' if recalculate_after_delete else 'nee'}\n"
                    f"Verwijderde dashboard_data-rijen: {removed_dashboard_rows}\n"
                    f"Verwijderde onderhoud/ritkeuzes-rijen: {removed_maintenance_choice_rows}\n\n"
                    f"{log}"
                )
                st.session_state.selected_ride_file_name = ""
                st.session_state.dashboard_page = "Ritten"
                st.cache_data.clear()
                st.rerun()
            except PermissionError:
                st.error(
                    "Kon het bestand of onderhoudsbestand niet aanpassen. "
                    "Sluit Excel en controleer of de FIT-file niet geopend is."
                )
            except Exception as e:
                st.error(f"Rit verwijderen is mislukt: {e}")
    route_df = load_fit_route(selected_file_name)
    if route_df.empty:
        st.warning("Geen GPS-routepunten gevonden in dit FIT-bestand.")
        return
    points = route_df[["lat", "lon"]].dropna().values.tolist()
    if not points:
        st.warning("Geen geldige GPS-coördinaten gevonden.")
        return
    center = [
        route_df["lat"].mean(),
        route_df["lon"].mean(),
    ]
    ride_map = folium.Map(
        location=center,
        zoom_start=13,
        tiles=None,
    )
    folium.TileLayer(
        tiles=(
            "https://server.arcgisonline.com/ArcGIS/rest/services/"
            "World_Imagery/MapServer/tile/{z}/{y}/{x}"
        ),
        attr=(
            "Tiles © Esri — Source: Esri, Maxar, Earthstar Geographics, "
            "and the GIS User Community"
        ),
        name="Satelliet",
        overlay=False,
        control=True,
    ).add_to(ride_map)
    folium.TileLayer(
        tiles=(
            "https://server.arcgisonline.com/ArcGIS/rest/services/"
            "World_Topo_Map/MapServer/tile/{z}/{y}/{x}"
        ),
        attr="Tiles © Esri",
        name="Topo",
        overlay=False,
        control=True,
    ).add_to(ride_map)
    folium.TileLayer(
        tiles="OpenStreetMap",
        name="OpenStreetMap",
        overlay=False,
        control=True,
    ).add_to(ride_map)
    folium.PolyLine(
        locations=points,
        weight=5,
        opacity=0.95,
        tooltip=title,
    ).add_to(ride_map)
    folium.Marker(
        location=points[0],
        tooltip="Start",
    ).add_to(ride_map)
    folium.Marker(
        location=points[-1],
        tooltip="Finish",
    ).add_to(ride_map)
    folium.LayerControl(
        position="topright",
        collapsed=False,
    ).add_to(ride_map)
    st_folium(
        ride_map,
        height=650,
        width=1500,
        returned_objects=[],
        key=f"ride_map_{selected_file_name}",
    )
    with st.expander("Routepunten bekijken"):
        cols = [
            "timestamp",
            "distance_km",
            "speed_kmh",
            "altitude_m",
            "heart_rate",
            "power",
            "cadence",
            "lat",
            "lon",
        ]
        cols = [c for c in cols if c in route_df.columns]
        st.dataframe(route_df[cols], width="stretch", hide_index=True)
def render_maintenance_workspace_pills(options):
    current = st.session_state.get(
        "maintenance_workspace_tab",
        options[0] if options else "",
    )
    if current not in options and options:
        current = options[0]
        st.session_state["maintenance_workspace_tab"] = current
    label_by_option = {
        "🛠️ Onderdelen beheren": "Onderdelen beheren",
        "📋 Onderhoudsacties beheren": "Onderhoudsacties beheren",
        "⛓️ Kettingmetingen beheren": "Kettingmetingen beheren",
    }
    display_options = [label_by_option.get(opt, str(opt)) for opt in options]
    option_by_label = {label_by_option.get(opt, str(opt)): opt for opt in options}
    current_label = label_by_option.get(current, str(current))
    if current_label not in display_options and display_options:
        current_label = display_options[0]
    render_safe_html(
        """
        <style>
        /* onderhoud-tabs-niet-knoppen-v1 */
        .maintenance-workspace-nav-divider {
            height: 1px;
            background: #e5e7eb;
            margin: 0.05rem 0 0.35rem 0;
        }
        /* Hele tabstrip */
        [class*="st-key-maintenance_workspace_tabs_visual"] [role="radiogroup"] {
            display: flex !important;
            flex-direction: row !important;
            align-items: flex-end !important;
            gap: 2rem !important;
            padding: 0 !important;
            margin: 0 !important;
        }
        /* Elke tab: geen knop-look */
        [class*="st-key-maintenance_workspace_tabs_visual"] label {
            background: transparent !important;
            border: none !important;
            border-radius: 0 !important;
            box-shadow: none !important;
            padding: 0.35rem 0 0.75rem 0 !important;
            margin: 0 !important;
            min-height: auto !important;
            border-bottom: 2px solid transparent !important;
            cursor: pointer !important;
        }
        /* Verberg radio-bolletje */
        [class*="st-key-maintenance_workspace_tabs_visual"] label > div:first-child {
            display: none !important;
        }
        /* Tekst van niet-actieve tabs */
        [class*="st-key-maintenance_workspace_tabs_visual"] label p {
            margin: 0 !important;
            color: #111827 !important;
            font-size: 0.98rem !important;
            font-weight: 700 !important;
            line-height: 1.2 !important;
        }
        /* Hover */
        [class*="st-key-maintenance_workspace_tabs_visual"] label:hover p {
            color: #047857 !important;
        }
        [class*="st-key-maintenance_workspace_tabs_visual"] label:hover {
            border-bottom: 2px solid #cbd5e1 !important;
        }
        /* Actieve tab */
        [class*="st-key-maintenance_workspace_tabs_visual"] label:has(input:checked) {
            border-bottom: 2px solid #047857 !important;
        }
        [class*="st-key-maintenance_workspace_tabs_visual"] label:has(input:checked) p {
            color: #047857 !important;
            font-weight: 900 !important;
        }
        /* Geen extra top/bottom ruimte */
        [class*="st-key-maintenance_workspace_tabs_visual"] {
            margin: 0 !important;
            padding: 0 !important;
        }
        </style>
        """
    )
    selected_label = st.radio(
        "Werkruimte",
        options=display_options,
        index=display_options.index(current_label) if display_options else 0,
        horizontal=True,
        label_visibility="collapsed",
        key="maintenance_workspace_tabs_visual",
    )
    selected_option = option_by_label.get(selected_label, current)
    st.session_state["maintenance_workspace_tab"] = selected_option
    st.session_state["maintenance_workspace_tab_radio_stable"] = selected_option
    render_safe_html(
        '<div class="maintenance-workspace-nav-divider"></div>'
    )
    return selected_option
def render_maintenance_inline_feedback():
    message = st.session_state.get("maintenance_feedback_message", "")
    level = st.session_state.get("maintenance_feedback_level", "success")
    details = st.session_state.get("maintenance_feedback_details", "")
    if not message:
        return
    if level == "error":
        st.error(message)
    elif level == "warning":
        st.warning(message)
    elif level == "info":
        st.info(message)
    else:
        st.success(message)
    if details:
        with st.expander("Details bekijken"):
            st.code(details, language="text")
    cols = st.columns([1, 6])
    with cols[0]:
        if st.button(
            "Melding sluiten",
            key="maintenance_feedback_close",
            width="content",
            type="secondary",
        ):
            st.session_state.pop("maintenance_feedback_message", None)
            st.session_state.pop("maintenance_feedback_level", None)
            st.session_state.pop("maintenance_feedback_details", None)
            st.rerun()
def inject_maintenance_redesign_css():
    render_safe_html(
        """
        <style>
        /* onderhoud-redesign-basis-v1 */
        .stApp {
            background: #f8fafc !important;
        }
        [data-testid="stAppViewContainer"] {
            background: #f8fafc !important;
        }
        main .block-container {
            max-width: 100% !important;
            padding-top: 1.25rem !important;
            padding-left: 2rem !important;
            padding-right: 2rem !important;
            padding-bottom: 2rem !important;
        }
        header[data-testid="stHeader"] {
            background: rgba(248, 250, 252, 0.92) !important;
            backdrop-filter: blur(8px);
            border-bottom: 1px solid #e5e7eb;
        }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-color: #e2e8f0 !important;
            border-radius: 1rem !important;
            background: #ffffff !important;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04) !important;
        }
        details {
            background: #ffffff !important;
            border: 1px solid #e2e8f0 !important;
            border-radius: 0.9rem !important;
            box-shadow: none !important;
        }
        .streamlit-expanderHeader {
            font-weight: 800 !important;
            color: #111827 !important;
        }
        div[data-baseweb="select"] > div,
        div[data-testid="stTextInput"] input,
        div[data-testid="stNumberInput"] input,
        div[data-testid="stDateInput"] input,
        textarea {
            background: #ffffff !important;
            border-color: #dbe3ef !important;
            border-radius: 0.72rem !important;
            color: #111827 !important;
            box-shadow: none !important;
        }
        div[data-baseweb="select"] > div {
            min-height: 2.45rem !important;
        }
        h1, h2, h3, h4, p, label, span {
            letter-spacing: -0.01em;
        }
        div[data-testid="stDataFrame"] {
            border-radius: 1rem !important;
            overflow: hidden !important;
        }
        div.stButton > button {
            border-radius: 0.72rem !important;
            min-height: 2.35rem !important;
            font-weight: 850 !important;
            box-shadow: none !important;
        }
        /* onderhoud-toolbar-redesign-v1 */
        /* Actieknoppen links: rustig outline, zoals mockup */
        [class*="st-key-maintenance_add_button_toolbar"] button,
        [class*="st-key-maintenance_edit_button_toolbar"] button,
        [class*="st-key-maintenance_delete_button_toolbar"] button,
        [class*="st-key-maintenance_chain_swap_button"] button,
        [class*="st-key-maintenance_design_open_new"] button,
        [class*="st-key-maintenance_design_open_edit"] button,
        [class*="st-key-maintenance_design_prepare_delete"] button,
        [class*="st-key-maintenance_design_open_chain_swap"] button {
            background: #ffffff !important;
            background-color: #ffffff !important;
            box-shadow: none !important;
            border-radius: 0.72rem !important;
            min-height: 2.28rem !important;
            padding: 0.22rem 0.78rem !important;
            font-size: 0.88rem !important;
            font-weight: 900 !important;
            white-space: nowrap !important;
        }
        [class*="st-key-maintenance_add_button_toolbar"] button,
        [class*="st-key-maintenance_design_open_new"] button {
            border: 1px solid #86efac !important;
            color: #047857 !important;
        }
        [class*="st-key-maintenance_add_button_toolbar"] button *,
        [class*="st-key-maintenance_design_open_new"] button * {
            color: #047857 !important;
        }
        [class*="st-key-maintenance_edit_button_toolbar"] button,
        [class*="st-key-maintenance_design_open_edit"] button {
            border: 1px solid #bfdbfe !important;
            color: #1d4ed8 !important;
        }
        [class*="st-key-maintenance_edit_button_toolbar"] button *,
        [class*="st-key-maintenance_design_open_edit"] button * {
            color: #1d4ed8 !important;
        }
        [class*="st-key-maintenance_delete_button_toolbar"] button,
        [class*="st-key-maintenance_design_prepare_delete"] button {
            border: 1px solid #fecaca !important;
            color: #b91c1c !important;
        }
        [class*="st-key-maintenance_delete_button_toolbar"] button *,
        [class*="st-key-maintenance_design_prepare_delete"] button * {
            color: #b91c1c !important;
        }
        [class*="st-key-maintenance_chain_swap_button"] button,
        [class*="st-key-maintenance_design_open_chain_swap"] button {
            border: 1px solid #e2e8f0 !important;
            color: #475569 !important;
        }
        [class*="st-key-maintenance_chain_swap_button"] button *,
        [class*="st-key-maintenance_design_open_chain_swap"] button * {
            color: #475569 !important;
        }
        /* View-toggle rechts: actieve keuze groen, inactief wit */
        [class*="st-key-maintenance_view_cards_inactive"] button,
        [class*="st-key-maintenance_view_table_inactive"] button {
            background: #ffffff !important;
            border: 1px solid #e2e8f0 !important;
            color: #475569 !important;
            border-radius: 0.72rem !important;
            min-height: 2.28rem !important;
            font-weight: 900 !important;
            box-shadow: none !important;
        }
        [class*="st-key-maintenance_view_cards_inactive"] button *,
        [class*="st-key-maintenance_view_table_inactive"] button * {
            color: #475569 !important;
        }
        [class*="st-key-maintenance_view_cards_active"] button,
        [class*="st-key-maintenance_view_table_active"] button {
            background: #047857 !important;
            border: 1px solid #047857 !important;
            color: #ffffff !important;
            border-radius: 0.72rem !important;
            min-height: 2.28rem !important;
            font-weight: 950 !important;
            box-shadow: 0 3px 10px rgba(4, 120, 87, 0.16) !important;
        }
        [class*="st-key-maintenance_view_cards_active"] button *,
        [class*="st-key-maintenance_view_table_active"] button * {
            color: #ffffff !important;
        }
        /* Disabled bewerk/verwijder-knoppen minder hard tonen */
        [class*="st-key-maintenance_edit_button_toolbar"] button:disabled,
        [class*="st-key-maintenance_delete_button_toolbar"] button:disabled,
        [class*="st-key-maintenance_design_open_edit"] button:disabled,
        [class*="st-key-maintenance_design_prepare_delete"] button:disabled {
            opacity: 0.42 !important;
            background: #f8fafc !important;
            border-color: #e5e7eb !important;
            color: #94a3b8 !important;
        }
        /* onderhoud-filter-spacing-tight-v1 */
        /* Trek de filterkaart omhoog zodat de onderhoud-tabs echt als paginaheader voelen. */
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.maintenance-filter-title) {
            margin-top: -3.25rem !important;
        }
        .maintenance-workspace-nav-divider {
            margin-bottom: 0.25rem !important;
        }
        /* Minder witruimte boven de eerste onderhoudskaart */
        [data-testid="stAppViewContainer"] main .block-container {
            padding-top: 0.18rem !important;
        }
        /* onderhoud-gap-killer-central-v1 */
        /* Belangrijk: CSS centraal houden, niet als losse st.markdown-blokken tussen header en filters. */
        .maintenance-workspace-nav-divider {
            margin: 0.05rem 0 0.35rem 0 !important;
        }
        .maintenance-filter-title {
            display: flex;
            align-items: center;
            gap: 0.55rem;
            margin: 0.05rem 0 0.60rem 0;
            color: #111827;
            font-size: 1.02rem;
            font-weight: 950;
        }
        .maintenance-filter-title span:first-child {
            font-size: 1.10rem;
            color: #047857;
        }
        /* Trek de filterkaart echt omhoog. Dit werkt pas goed nadat losse style-blokken weg zijn. */
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.maintenance-filter-title) {
            margin-top: -2.75rem !important;
        }
        /* Minder witruimte rondom header/tabs. */
        [data-testid="stAppViewContainer"] main .block-container {
            padding-top: 0.25rem !important;
        }
        div[data-testid="stHorizontalBlock"]:has([class*="st-key-maintenance_workspace_tab_active_"]) {
            margin-bottom: 0 !important;
            padding-bottom: 0 !important;
        }
        div[data-testid="stHorizontalBlock"]:has([class*="st-key-maintenance_workspace_tab_inactive_"]) {
            margin-bottom: 0 !important;
            padding-bottom: 0 !important;
        }
        /* onderhoud-sidebar-redesign-v1 */
        /* Sidebar-shell rustiger maken */
        section[data-testid="stSidebar"] {
            background: #f8fafc !important;
            border-right: 1px solid #e5e7eb !important;
        }
        section[data-testid="stSidebar"] > div {
            background: #f8fafc !important;
        }
        section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
            gap: 0.45rem !important;
        }
        /* Logo/titelgebied minder schreeuwerig maken, ook als bestaande styling fel is */
        section[data-testid="stSidebar"] h1,
        section[data-testid="stSidebar"] h2,
        section[data-testid="stSidebar"] h3 {
            color: #111827 !important;
            text-shadow: none !important;
            filter: none !important;
            letter-spacing: -0.03em !important;
        }
        section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] span,
        section[data-testid="stSidebar"] label {
            text-shadow: none !important;
        }
        /* Alle sidebar-knoppen naar rustige nav-items */
        section[data-testid="stSidebar"] div.stButton > button {
            background: #ffffff !important;
            background-image: none !important;
            color: #111827 !important;
            border: 1px solid #e5e7eb !important;
            border-radius: 0.75rem !important;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
            min-height: 2.25rem !important;
            padding: 0.35rem 0.75rem !important;
            font-size: 0.88rem !important;
            font-weight: 850 !important;
            justify-content: flex-start !important;
        }
        section[data-testid="stSidebar"] div.stButton > button * {
            color: #111827 !important;
            text-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover {
            background: #ecfdf5 !important;
            border-color: #bbf7d0 !important;
            color: #047857 !important;
            transform: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover * {
            color: #047857 !important;
        }
        /* Primary/sidebar-actieve knoppen rustiger groen */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"],
        section[data-testid="stSidebar"] div.stButton > button:focus {
            background: #e8f5ee !important;
            background-image: none !important;
            border-color: #bbf7d0 !important;
            color: #047857 !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] *,
        section[data-testid="stSidebar"] div.stButton > button:focus * {
            color: #047857 !important;
        }
        /* Expander/filterblokken in sidebar rustiger */
        section[data-testid="stSidebar"] details {
            background: #ffffff !important;
            border: 1px solid #e5e7eb !important;
            border-radius: 0.75rem !important;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
        }
        section[data-testid="stSidebar"] details summary {
            color: #111827 !important;
            font-weight: 850 !important;
        }
        /* Checkboxen/selectors in sidebar iets cleaner */
        section[data-testid="stSidebar"] div[data-testid="stCheckbox"] label {
            color: #334155 !important;
            font-weight: 700 !important;
        }
        section[data-testid="stSidebar"] hr {
            border-color: #e5e7eb !important;
            margin: 0.65rem 0 !important;
        }
        /* sidebar-brand-symbols-align-v1 */
        section[data-testid="stSidebar"] .block-container {
            padding-top: 0.35rem !important;
            padding-left: 0.85rem !important;
            padding-right: 0.85rem !important;
        }
        .sidebar-brand-row {
            display: flex;
            align-items: center;
            gap: 0.62rem;
            margin: -0.25rem 0 1.05rem 0;
            padding: 0.15rem 0.10rem 0.35rem 0.10rem;
        }
        .sidebar-brand-icon {
            flex: 0 0 2.35rem;
            width: 2.35rem;
            height: 2.35rem;
            display: flex;
            align-items: center;
            justify-content: center;
            color: #047857;
        }
        .sidebar-brand-icon svg {
            width: 2.25rem;
            height: 2.25rem;
            stroke: #047857;
            stroke-width: 4.2;
            stroke-linecap: round;
            stroke-linejoin: round;
        }
        .sidebar-brand-text {
            min-width: 0;
            display: flex;
            flex-direction: column;
            justify-content: center;
        }
        .sidebar-ribbedebie {
            font-size: 1.42rem !important;
            font-weight: 950 !important;
            line-height: 1.0 !important;
            margin: 0 !important;
            letter-spacing: -0.055em !important;
            color: #111827 !important;
            text-shadow: none !important;
            filter: none !important;
        }
        .sidebar-brand-subtitle {
            margin-top: 0.12rem;
            font-size: 0.74rem;
            font-weight: 650;
            line-height: 1.05;
            color: #64748b !important;
            letter-spacing: -0.01em;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            display: flex !important;
            align-items: center !important;
            justify-content: flex-start !important;
            text-align: left !important;
            gap: 0.60rem !important;
            padding-left: 0.82rem !important;
            padding-right: 0.82rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p,
        section[data-testid="stSidebar"] div.stButton > button span {
            text-align: left !important;
        }
        section[data-testid="stSidebar"] h3 {
            font-size: 0.93rem !important;
            font-weight: 900 !important;
            margin-top: 0.65rem !important;
            margin-bottom: 0.25rem !important;
        }
        /* Rechter uitlijning van het fietsfilter bovenin */
        [class*="st-key-maintenance_filter_fiets"] {
            max-width: 22rem !important;
            margin-left: auto !important;
        }
        [class*="st-key-maintenance_filter_fiets"] div[data-baseweb="select"] {
            width: 100% !important;
        }
        div[data-testid="stHorizontalBlock"]:has([class*="st-key-maintenance_filter_fiets"]) {
            align-items: flex-start !important;
        }
        /* sidebar-menu-alignment-v2 */
        /* Menu-items: meer mockup, minder zware knoppen */
        section[data-testid="stSidebar"] div.stButton > button {
            display: flex !important;
            align-items: center !important;
            justify-content: flex-start !important;
            text-align: left !important;
            min-height: 2.32rem !important;
            padding: 0.34rem 0.78rem !important;
            border-radius: 0.72rem !important;
            border: 1px solid #e5e7eb !important;
            background: #ffffff !important;
            background-image: none !important;
            box-shadow: none !important;
            transform: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            width: 100% !important;
            margin: 0 !important;
            white-space: pre !important;
            text-align: left !important;
            color: #111827 !important;
            font-size: 0.86rem !important;
            font-weight: 620 !important;
            line-height: 1.15 !important;
            letter-spacing: -0.012em !important;
        }
        section[data-testid="stSidebar"] div.stButton > button span {
            color: #111827 !important;
            font-weight: 620 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover {
            background: #ecfdf5 !important;
            border-color: #bbf7d0 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover p,
        section[data-testid="stSidebar"] div.stButton > button:hover span {
            color: #047857 !important;
        }
        /* Actieve/gefocuste sidebar-item rustiger */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"],
        section[data-testid="stSidebar"] div.stButton > button:focus {
            background: #e8f5ee !important;
            border-color: #bbf7d0 !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
        section[data-testid="stSidebar"] div.stButton > button:focus p {
            color: #047857 !important;
            font-weight: 760 !important;
        }
        /* Sidebar-koppen minder zwaar */
        section[data-testid="stSidebar"] h1,
        section[data-testid="stSidebar"] h2,
        section[data-testid="stSidebar"] h3,
        section[data-testid="stSidebar"] .stMarkdown p {
            font-weight: 650 !important;
        }
        section[data-testid="stSidebar"] h3 {
            font-size: 0.90rem !important;
            letter-spacing: -0.01em !important;
        }
        /* Ribbedebie nog iets hoger en compacter */
        .sidebar-brand-row {
            margin-top: -0.55rem !important;
            margin-bottom: 0.85rem !important;
        }
        .sidebar-ribbedebie {
            font-size: 1.32rem !important;
            font-weight: 850 !important;
            letter-spacing: -0.045em !important;
            line-height: 1.0 !important;
        }
        .sidebar-brand-subtitle {
            font-size: 0.70rem !important;
            font-weight: 520 !important;
            color: #64748b !important;
        }
        /* sidebar-buttons-borderless-mockup-v1 */
        /* Mockup-achtige sidebar: geen button-randen, maar zachte nav-achtergrond */
        section[data-testid="stSidebar"] {
            background: #f8fafc !important;
            border-right: 1px solid #e5e7eb !important;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            background: transparent !important;
            background-color: transparent !important;
            background-image: none !important;
            border: none !important;
            box-shadow: none !important;
            outline: none !important;
            border-radius: 0.72rem !important;
            min-height: 2.25rem !important;
            padding: 0.34rem 0.78rem !important;
            justify-content: flex-start !important;
            text-align: left !important;
            transform: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p,
        section[data-testid="stSidebar"] div.stButton > button span {
            color: #111827 !important;
            font-size: 0.86rem !important;
            font-weight: 560 !important;
            line-height: 1.15 !important;
            text-align: left !important;
            white-space: pre !important;
            letter-spacing: -0.01em !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover {
            background: #eef6f2 !important;
            background-color: #eef6f2 !important;
            border: none !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover p,
        section[data-testid="stSidebar"] div.stButton > button:hover span {
            color: #047857 !important;
            font-weight: 620 !important;
        }
        /* Actief item: lichtgroene achtergrond zoals mockup */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"],
        section[data-testid="stSidebar"] div.stButton > button:focus {
            background: #e4f1ea !important;
            background-color: #e4f1ea !important;
            border: none !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] span,
        section[data-testid="stSidebar"] div.stButton > button:focus p,
        section[data-testid="stSidebar"] div.stButton > button:focus span {
            color: #047857 !important;
            font-weight: 720 !important;
        }
        /* Sidebar filter-expanders mogen nog wel kaartachtig zijn, maar subtieler */
        section[data-testid="stSidebar"] details {
            background: #ffffff !important;
            border: none !important;
            border-radius: 0.72rem !important;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06) !important;
        }
        section[data-testid="stSidebar"] details summary {
            font-weight: 620 !important;
            color: #111827 !important;
        }
        section[data-testid="stSidebar"] hr {
            border-color: #e5e7eb !important;
            opacity: 1 !important;
        }
        /* sidebar-mockup-refinement-v2 */
        /* Iets ruimere sidebar zoals de mockup */
        section[data-testid="stSidebar"] .block-container {
            padding-top: 0.55rem !important;
            padding-left: 1.00rem !important;
            padding-right: 1.00rem !important;
        }
        section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
            gap: 0.34rem !important;
        }
        /* Brand/logo bovenin: meer app-header, minder neon */
        .sidebar-brand-row {
            margin-top: -0.35rem !important;
            margin-bottom: 1.15rem !important;
            padding-left: 0.10rem !important;
        }
        .sidebar-brand-icon {
            width: 2.75rem !important;
            height: 2.75rem !important;
            flex-basis: 2.75rem !important;
        }
        .sidebar-brand-icon svg {
            width: 2.55rem !important;
            height: 2.55rem !important;
            stroke-width: 3.8 !important;
        }
        .sidebar-ribbedebie {
            font-size: 1.48rem !important;
            font-weight: 850 !important;
            color: #111827 !important;
            letter-spacing: -0.052em !important;
            line-height: 1.0 !important;
        }
        .sidebar-brand-subtitle {
            font-size: 0.76rem !important;
            font-weight: 500 !important;
            color: #64748b !important;
            margin-top: 0.15rem !important;
        }
        /* Nav-items: geen knoppen, wel duidelijke menu-rijen */
        section[data-testid="stSidebar"] div.stButton > button {
            position: relative !important;
            min-height: 2.58rem !important;
            padding: 0.46rem 0.82rem !important;
            border-radius: 0.74rem !important;
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            justify-content: flex-start !important;
            text-align: left !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            width: 100% !important;
            margin: 0 !important;
            color: #111827 !important;
            font-size: 0.96rem !important;
            font-weight: 500 !important;
            line-height: 1.22 !important;
            letter-spacing: -0.012em !important;
            text-align: left !important;
            white-space: pre !important;
        }
        /* Eerste teken is het symbool: iets groter, vaste visuele kolom */
        section[data-testid="stSidebar"] div.stButton > button p::first-letter {
            font-size: 1.18rem !important;
            font-weight: 520 !important;
            color: #334155 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover {
            background: #eef6f2 !important;
            box-shadow: none !important;
            border: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover p {
            color: #047857 !important;
            font-weight: 560 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover p::first-letter {
            color: #047857 !important;
        }
        /* Actief/focus: zachte groene balk zoals mockup */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"],
        section[data-testid="stSidebar"] div.stButton > button:focus {
            background: #e4f1ea !important;
            border: none !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
        section[data-testid="stSidebar"] div.stButton > button:focus p {
            color: #047857 !important;
            font-weight: 700 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p::first-letter,
        section[data-testid="stSidebar"] div.stButton > button:focus p::first-letter {
            color: #047857 !important;
            font-weight: 700 !important;
        }
        /* Klein actief bolletje links, zoals de mockup */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"]::before,
        section[data-testid="stSidebar"] div.stButton > button:focus::before {
            content: "";
            width: 0.46rem;
            height: 0.46rem;
            border-radius: 999px;
            background: #047857;
            position: absolute;
            left: 0.30rem;
            top: 50%;
            transform: translateY(-50%);
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
        section[data-testid="stSidebar"] div.stButton > button:focus p {
            padding-left: 0.58rem !important;
        }
        /* Sidebar kopjes/secties minder zwaar maar duidelijker */
        section[data-testid="stSidebar"] h3 {
            font-size: 0.96rem !important;
            font-weight: 720 !important;
            color: #111827 !important;
            margin-top: 0.90rem !important;
            margin-bottom: 0.35rem !important;
            letter-spacing: -0.015em !important;
        }
        section[data-testid="stSidebar"] hr {
            margin: 0.72rem 0 !important;
            border-color: #e5e7eb !important;
        }
        /* Filters in sidebar: minder zware kaarten */
        section[data-testid="stSidebar"] details {
            background: #ffffff !important;
            border: none !important;
            border-radius: 0.78rem !important;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.055) !important;
        }
        section[data-testid="stSidebar"] details summary {
            font-size: 0.92rem !important;
            font-weight: 600 !important;
        }
        section[data-testid="stSidebar"] div[data-testid="stCheckbox"] label p {
            font-size: 0.89rem !important;
            font-weight: 500 !important;
            color: #111827 !important;
        }
        /* sidebar-status-labels-restored-v1 */
        section[data-testid="stSidebar"] div.stButton > button p {
            white-space: pre !important;
            font-variant-emoji: text !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover p {
            font-weight: 560 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
        section[data-testid="stSidebar"] div.stButton > button:focus p {
            font-weight: 660 !important;
        }
        /* sidebar-align-left-mockup-v3 */
        /* Sidebar-items iets verder naar links en netter als mockup-menu */
        section[data-testid="stSidebar"] .block-container {
            padding-left: 0.52rem !important;
            padding-right: 0.78rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            min-height: 2.54rem !important;
            padding-left: 0.34rem !important;
            padding-right: 0.58rem !important;
            border: none !important;
            box-shadow: none !important;
            background: transparent !important;
            justify-content: flex-start !important;
            text-align: left !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            margin: 0 !important;
            width: 100% !important;
            white-space: pre !important;
            text-align: left !important;
            transform: translateX(-0.10rem);
            font-size: 0.98rem !important;
            font-weight: 510 !important;
            line-height: 1.20 !important;
            letter-spacing: -0.012em !important;
            color: #111827 !important;
        }
        /* Eerste symbool duidelijker, maar niet schreeuwerig */
        section[data-testid="stSidebar"] div.stButton > button p::first-letter {
            font-size: 1.28rem !important;
            font-weight: 560 !important;
            color: #334155 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover {
            background: #eef6f2 !important;
            border: none !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button:hover p,
        section[data-testid="stSidebar"] div.stButton > button:hover p::first-letter {
            color: #047857 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"],
        section[data-testid="stSidebar"] div.stButton > button:focus {
            background: #e4f1ea !important;
            border: none !important;
            box-shadow: none !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
        section[data-testid="stSidebar"] div.stButton > button:focus p {
            color: #047857 !important;
            font-weight: 680 !important;
            padding-left: 0 !important;
        }
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p::first-letter,
        section[data-testid="stSidebar"] div.stButton > button:focus p::first-letter {
            color: #047857 !important;
            font-weight: 720 !important;
        }
        /* Actief bolletje links iets naar buiten, zodat tekstkolom niet verschuift */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"]::before,
        section[data-testid="stSidebar"] div.stButton > button:focus::before {
            left: -0.08rem !important;
            width: 0.40rem !important;
            height: 0.40rem !important;
        }
        /* Landingpage-knoppen: symbolen iets duidelijker, maar bestaande layout behouden */
        .st-key-landing_button_area div.stButton > button p {
            white-space: pre !important;
        }
        .st-key-landing_button_area div.stButton > button p::first-letter {
            font-size: 1.18em !important;
        }
        /* Sidebar-nav iets verder naar links, uitgelijnd met fietsicoon Ribbedebie */
        section[data-testid="stSidebar"] .block-container {
            padding-left: 0.34rem !important;
            padding-right: 0.76rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            padding-left: 0.16rem !important;
            padding-right: 0.56rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            transform: translateX(-0.28rem) !important;
        }
        /* Het actieve bolletje ook mee naar links, zodat de tekstkolom niet opschuift */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"]::before,
        section[data-testid="stSidebar"] div.stButton > button:focus::before {
            left: -0.16rem !important;
        }
        /* Brand zelf netjes houden: fietsicoon en tekst blijven stabiel */
        .st-key-sidebar_brand_landing {
            margin-left: 0 !important;
            margin-right: 0 !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.92rem !important;
            padding-right: 0.12rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: none !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.02rem !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.98rem !important;
        }
        /* Sidebar-nav iets verder naar links, uitgelijnd met fietsicoon Ribbedebie */
        section[data-testid="stSidebar"] .block-container {
            padding-left: 0.34rem !important;
            padding-right: 0.76rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            padding-left: 0.16rem !important;
            padding-right: 0.56rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            transform: translateX(-0.28rem) !important;
        }
        /* Het actieve bolletje ook mee naar links, zodat de tekstkolom niet opschuift */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"]::before,
        section[data-testid="stSidebar"] div.stButton > button:focus::before {
            left: -0.16rem !important;
        }
        /* Brand zelf netjes houden: fietsicoon en tekst blijven stabiel */
        .st-key-sidebar_brand_landing {
            margin-left: 0 !important;
            margin-right: 0 !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.92rem !important;
            padding-right: 0.12rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: none !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.02rem !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.98rem !important;
        }
        /* Sidebar-nav iets verder naar links, uitgelijnd met fietsicoon Ribbedebie */
        section[data-testid="stSidebar"] .block-container {
            padding-left: 0.34rem !important;
            padding-right: 0.76rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            padding-left: 0.16rem !important;
            padding-right: 0.56rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            transform: translateX(-0.5rem) !important;
        }
        /* Het actieve bolletje ook mee naar links, zodat de tekstkolom niet opschuift */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"]::before,
        section[data-testid="stSidebar"] div.stButton > button:focus::before {
            left: -0.16rem !important;
        }
        /* Brand zelf netjes houden: fietsicoon en tekst blijven stabiel */
        .st-key-sidebar_brand_landing {
            margin-left: 0 !important;
            margin-right: 0 !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.92rem !important;
            padding-right: 0.12rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: none !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.02rem !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.98rem !important;
        }
        /* sidebar-align-to-brand-icon-v1 */
        /* Sidebar-nav iets verder naar links, uitgelijnd met fietsicoon Ribbedebie */
        section[data-testid="stSidebar"] .block-container {
            padding-left: 0.34rem !important;
            padding-right: 0.76rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button {
            padding-left: 0.16rem !important;
            padding-right: 0.56rem !important;
        }
        section[data-testid="stSidebar"] div.stButton > button p {
            transform: translateX(-3rem) !important;
        }
        /* Het actieve bolletje ook mee naar links, zodat de tekstkolom niet opschuift */
        section[data-testid="stSidebar"] div.stButton > button[kind="primary"]::before,
        section[data-testid="stSidebar"] div.stButton > button:focus::before {
            left: -0.16rem !important;
        }
        /* Brand zelf netjes houden: fietsicoon en tekst blijven stabiel */
        .st-key-sidebar_brand_landing {
            margin-left: 0 !important;
            margin-right: 0 !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.92rem !important;
            padding-right: 0.12rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: none !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.02rem !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.98rem !important;
        }
        /* Ribbedebie-brand iets verder naar links, passend bij de menu-uitlijning */
        .st-key-sidebar_brand_landing {
            margin-left: -0.42rem !important;
            margin-right: 0.10rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.48rem !important;
            padding-right: 0.20rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.22rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.10rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.38rem !important;
            transform: translateX(-0.10rem) !important;
        }
        /* Ribbedebie-brand iets verder naar links, passend bij de menu-uitlijning */
        .st-key-sidebar_brand_landing {
            margin-left: -0.72rem !important;
            margin-right: 0.10rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.48rem !important;
            padding-right: 0.20rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.22rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.10rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.38rem !important;
            transform: translateX(-0.10rem) !important;
        }
        /* Ribbedebie-brand iets verder naar links, passend bij de menu-uitlijning */
        .st-key-sidebar_brand_landing {
            margin-left: -0.1rem !important;
            margin-right: 0.10rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.48rem !important;
            padding-right: 0.20rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.22rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.10rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.38rem !important;
            transform: translateX(-0.10rem) !important;
        }
        /* Ribbedebie-brand iets verder naar links, passend bij de menu-uitlijning */
        .st-key-sidebar_brand_landing {
            margin-left: -2.42rem !important;
            margin-right: 0.10rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.48rem !important;
            padding-right: 0.20rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.22rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.10rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.38rem !important;
            transform: translateX(-0.10rem) !important;
        }
        /* Ribbedebie-brand iets verder naar links, passend bij de menu-uitlijning */
        .st-key-sidebar_brand_landing {
            margin-left: -0.42rem !important;
            margin-right: 0.10rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.48rem !important;
            padding-right: 0.20rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.22rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.10rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.38rem !important;
            transform: translateX(-0.10rem) !important;
        }
        /* Afstand tussen fietsicoon en Ribbedebie-tekst kleiner maken */
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.05rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.16rem !important;
            width: 2.45rem !important;
            height: 2.45rem !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.16rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.02rem !important;
            transform: translateX(-0.16rem) !important;
        }
        /* Afstand tussen fietsicoon en Ribbedebie-tekst kleiner maken */
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 2.05rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.16rem !important;
            width: 2.45rem !important;
            height: 2.45rem !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.16rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 2.02rem !important;
            transform: translateX(-0.16rem) !important;
        }
        /* Afstand tussen fietsicoon en Ribbedebie-tekst kleiner maken */
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 1.05rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.16rem !important;
            width: 2.45rem !important;
            height: 2.45rem !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.16rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 1.02rem !important;
            transform: translateX(-0.16rem) !important;
        }
        /* Afstand tussen fietsicoon en Ribbedebie-tekst instelbaar */
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 1.85rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.16rem !important;
            width: 2.45rem !important;
            height: 2.45rem !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.16rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 1.82rem !important;
            transform: translateX(-0.16rem) !important;
        }
        /* Afstand tussen fietsicoon en Ribbedebie-tekst instelbaar */
        .st-key-sidebar_brand_landing div.stButton > button {
            padding-left: 1.85rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before {
            left: -0.16rem !important;
            width: 2.45rem !important;
            height: 2.45rem !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p {
            transform: translateX(-0.16rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 1.82rem !important;
            transform: translateX(-0.16rem) !important;
        }
        /*
        Instelbare afstand tussen fietsicoon en Ribbedebie.
        Deze versie target zowel de container-key als de button-key.
        */
        .st-key-sidebar_brand_landing div.stButton > button,
        .st-key-sidebar_brand_landing_button button,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button,
        [class*="st-key-sidebar_brand_landing_button"] button {
            padding-left: 1.55rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before,
        .st-key-sidebar_brand_landing_button button::before,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button::before,
        [class*="st-key-sidebar_brand_landing_button"] button::before {
            left: -0.10rem !important;
            width: 2.45rem !important;
            height: 2.45rem !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p,
        .st-key-sidebar_brand_landing_button button p,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button p,
        [class*="st-key-sidebar_brand_landing_button"] button p {
            transform: translateX(-0.08rem) !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: 1.52rem !important;
            transform: translateX(-0.08rem) !important;
        }
        /*
        Eenvoudige instelling:
        --brand-icon-text-gap bepaalt alleen de afstand tussen fietsicoon en Ribbedebie.
        */
        section[data-testid="stSidebar"] {
            --brand-icon-size: 2.45rem;
            --brand-icon-left: -0.08rem;
            --brand-icon-text-gap: 0.1rem;
        }
        .st-key-sidebar_brand_landing div.stButton > button,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button,
        [class*="st-key-sidebar_brand_landing_button"] button {
            padding-left: calc(
                var(--brand-icon-left)
                + var(--brand-icon-size)
                + var(--brand-icon-text-gap)
            ) !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button::before,
        [class*="st-key-sidebar_brand_landing_button"] button::before {
            left: var(--brand-icon-left) !important;
            width: var(--brand-icon-size) !important;
            height: var(--brand-icon-size) !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button p,
        [class*="st-key-sidebar_brand_landing_button"] button p {
            transform: none !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: calc(
                var(--brand-icon-left)
                + var(--brand-icon-size)
                + var(--brand-icon-text-gap)
            ) !important;
            transform: none !important;
        }
        /*
        Eenvoudige instelling:
        --brand-icon-text-gap bepaalt alleen de afstand tussen fietsicoon en Ribbedebie.
        */
        section[data-testid="stSidebar"] {
            --brand-icon-size: 2.45rem;
            --brand-icon-left: -0.08rem;
            --brand-icon-text-gap: 0rem;
        }
        .st-key-sidebar_brand_landing div.stButton > button,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button,
        [class*="st-key-sidebar_brand_landing_button"] button {
            padding-left: calc(
                var(--brand-icon-left)
                + var(--brand-icon-size)
                + var(--brand-icon-text-gap)
            ) !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button::before,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button::before,
        [class*="st-key-sidebar_brand_landing_button"] button::before {
            left: var(--brand-icon-left) !important;
            width: var(--brand-icon-size) !important;
            height: var(--brand-icon-size) !important;
            background-size: 2.35rem 2.35rem !important;
        }
        .st-key-sidebar_brand_landing div.stButton > button p,
        [class*="st-key-sidebar_brand_landing"] div.stButton > button p,
        [class*="st-key-sidebar_brand_landing_button"] button p {
            transform: none !important;
        }
        .sidebar-brand-subtitle-click {
            margin-left: calc(
                var(--brand-icon-left)
                + var(--brand-icon-size)
                + var(--brand-icon-text-gap)
            ) !important;
            transform: none !important;
        }
        /*
        Ribbedebie als echte 2-koloms brand-row.
        Geen pseudo-icon meer; dus de afstand tussen fiets en tekst is stabiel.
        */
        .st-key-sidebar_logo_home_v2 {
            background: #e8f5ee !important;
            border-radius: 0.88rem !important;
            margin: -0.15rem 0 1.05rem 0 !important;
            padding: 0.22rem 0.42rem 0.28rem 0.28rem !important;
        }
        .st-key-sidebar_logo_home_v2 div[data-testid="stHorizontalBlock"] {
            gap: 0.16rem !important;
            align-items: center !important;
        }
        [class*="st-key-sidebar_logo_home_icon_button"] button,
        [class*="st-key-sidebar_logo_home_text_button"] button {
            background: transparent !important;
            background-color: transparent !important;
            background-image: none !important;
            border: none !important;
            box-shadow: none !important;
            outline: none !important;
            padding: 0 !important;
            min-height: 1.90rem !important;
            border-radius: 0.45rem !important;
            transform: none !important;
        }
        [class*="st-key-sidebar_logo_home_icon_button"] button:hover,
        [class*="st-key-sidebar_logo_home_text_button"] button:hover {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
        }
        [class*="st-key-sidebar_logo_home_icon_button"] button p {
            transform: none !important;
            text-align: center !important;
            white-space: nowrap !important;
            margin: 0 !important;
            font-size: 1.42rem !important;
            font-weight: 500 !important;
            line-height: 1 !important;
            color: #047857 !important;
        }
        [class*="st-key-sidebar_logo_home_text_button"] button p {
            transform: none !important;
            text-align: left !important;
            white-space: nowrap !important;
            margin: 0 !important;
            font-size: 1.34rem !important;
            font-weight: 850 !important;
            letter-spacing: -0.055em !important;
            line-height: 1 !important;
            color: #111827 !important;
        }
        [class*="st-key-sidebar_logo_home_icon_button"] button p::first-letter,
        [class*="st-key-sidebar_logo_home_text_button"] button p::first-letter {
            font-size: inherit !important;
            font-weight: inherit !important;
            color: inherit !important;
        }
        [class*="st-key-sidebar_logo_home_text_button"] button:hover p {
            color: #047857 !important;
        }
        .sidebar-logo-home-subtitle {
            margin-top: -0.18rem;
            font-size: 0.70rem;
            font-weight: 500;
            line-height: 1.05;
            color: #64748b !important;
            letter-spacing: -0.01em;
            pointer-events: none;
        }
        /*
        Stabiele Ribbedebie-brand:
        1 knop, fietsicoon en tekst in dezelfde regel.
        Geen pseudo-elementen of kolommen.
        */
        .st-key-sidebar_brand_simple {
            background: #e8f5ee !important;
            border-radius: 0.88rem !important;
            margin: -0.12rem 0 1.05rem 0 !important;
            padding: 0.30rem 0.46rem 0.34rem 0.46rem !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button {
            background: transparent !important;
            background-color: transparent !important;
            background-image: none !important;
            border: none !important;
            box-shadow: none !important;
            outline: none !important;
            padding: 0 !important;
            min-height: 1.70rem !important;
            border-radius: 0.45rem !important;
            justify-content: flex-start !important;
            text-align: left !important;
            transform: none !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button:hover {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button p {
            transform: none !important;
            margin: 0 !important;
            text-align: left !important;
            white-space: nowrap !important;
            color: #111827 !important;
            font-size: 1.34rem !important;
            font-weight: 850 !important;
            letter-spacing: -0.052em !important;
            line-height: 1 !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button p::first-letter {
            font-size: 1.42rem !important;
            font-weight: 500 !important;
            color: #047857 !important;
            letter-spacing: 0 !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button:hover p {
            color: #047857 !important;
        }
        .sidebar-brand-simple-subtitle {
            margin-top: 0.12rem;
            margin-left: 2.05rem;
            font-size: 0.70rem;
            font-weight: 500;
            line-height: 1.05;
            color: #64748b !important;
            letter-spacing: -0.01em;
            pointer-events: none;
        }
        /* sidebar-brand-final-v1 */
        /*
        Finale Ribbedebie-brand:
        - geen groen vlak
        - oud fiets-SVG-symbool
        - titel en subtitel strak links uitgelijnd
        */
        .st-key-sidebar_brand_simple {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            border-radius: 0 !important;
            margin: -0.05rem 0 1.00rem 0 !important;
            padding: 0 !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button {
            position: relative !important;
            display: flex !important;
            align-items: center !important;
            justify-content: flex-start !important;
            min-height: 2.12rem !important;
            padding: 0 0 0 1.95rem !important;
            background: transparent !important;
            background-color: transparent !important;
            background-image: none !important;
            border: none !important;
            box-shadow: none !important;
            outline: none !important;
            border-radius: 0 !important;
            text-align: left !important;
            transform: none !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button:hover,
        [class*="st-key-sidebar_brand_simple_button"] button:focus {
            background: transparent !important;
            background-color: transparent !important;
            border: none !important;
            box-shadow: none !important;
            outline: none !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button::before {
            content: "";
            position: absolute;
            left: 0.02rem;
            top: 50%;
            transform: translateY(-50%);
            width: 1.72rem;
            height: 1.72rem;
            background-repeat: no-repeat;
            background-position: center;
            background-size: 1.68rem 1.68rem;
            background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' fill='none' stroke='%23047857' stroke-width='4' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='18' cy='44' r='10'/%3E%3Ccircle cx='48' cy='44' r='10'/%3E%3Cpath d='M18 44L28 26L38 44H18Z'/%3E%3Cpath d='M28 26H40L48 44'/%3E%3Cpath d='M28 26L24 18H18'/%3E%3Cpath d='M40 26L44 18H50'/%3E%3C/svg%3E");
        }
        [class*="st-key-sidebar_brand_simple_button"] button p {
            margin: 0 !important;
            padding: 0 !important;
            transform: none !important;
            text-align: left !important;
            white-space: nowrap !important;
            color: #111827 !important;
            font-size: 1.34rem !important;
            font-weight: 850 !important;
            letter-spacing: -0.045em !important;
            line-height: 1 !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button p::first-letter {
            font-size: inherit !important;
            font-weight: inherit !important;
            color: inherit !important;
            letter-spacing: inherit !important;
        }
        [class*="st-key-sidebar_brand_simple_button"] button:hover p {
            color: #047857 !important;
        }
        .sidebar-brand-simple-subtitle {
            margin-top: 0.04rem !important;
            margin-left: 1.95rem !important;
            padding: 0 !important;
            transform: none !important;
            text-align: left !important;
            font-size: 0.72rem !important;
            font-weight: 500 !important;
            line-height: 1.05 !important;
            color: #64748b !important;
            letter-spacing: -0.01em !important;
            pointer-events: none !important;
        }
</style>
        """
    )
# dynamic-sidebar-alerts-v1
def build_dashboard_attention_snapshot(rides_df):
    result = {}
    for key in ("ritten", "onderhoud"):
        try:
            if key == "ritten":
                if rides_df is None or (not rides_df.empty and "fiets" not in rides_df.columns):
                    raise ValueError("Fiets-toewijzingen ontbreken in de ritdata.")
                rows = unassigned_ride_warning_rows(rides_df)
                urgent = 0
            else:
                usage = load_maintenance_data()
                if usage is None or usage.empty:
                    raise ValueError("Geen onderhoudsdata beschikbaar.")
                required = {"soort_onderdeel", "status_berekend", "km_totaal_in_gebruik",
                            "km_sinds_laatste_slijtagemeting", "laatste_slijtage_percentage"}
                missing = required.difference(usage.columns)
                if missing:
                    raise ValueError("Ontbrekende kolommen: " + ", ".join(sorted(missing)))
                rows = build_maintenance_action_rows(usage)
                urgent = int(rows["_priority_rank"].eq(1).sum()) if not rows.empty else 0
            result[key] = {"rows": rows, "urgent": urgent, "error": ""}
        except Exception as exc:
            result[key] = {"rows": pd.DataFrame(), "urgent": 0, "error": str(exc)}
    return result


def render_dashboard_attention_sidebar(snapshot):
    from urllib.parse import quote
    shapes = {
        "ok": '<circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/>',
        "warn": '<path d="M12 3 22 20H2Z"/><path d="M12 9v4m0 3h.01"/>',
        "urgent": '<circle cx="12" cy="12" r="9"/><path d="M12 7v6m0 3h.01"/>',
    }
    rules = []
    for key, info in snapshot.items():
        count = len(info["rows"])
        if info["error"]:
            state, color, label = "warn", "#b45309", "?"
        elif info["urgent"]:
            state, color, label = "urgent", "#b91c1c", str(count)
        elif count:
            state, color, label = "warn", "#b45309", str(count)
        else:
            state, color, label = "ok", "#047857", ""
        svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" '
               f'fill="none" stroke="{color}" stroke-width="2.2" '
               'stroke-linecap="round" stroke-linejoin="round">' + shapes[state] + '</svg>')
        selector = ('section[data-testid="stSidebar"] '
                    f'[class*="st-key-sidebar_{key}"] div.stButton > button')
        rules.append(f"""
        {selector} p::after, {selector}[kind="primary"] p::after {{
            content: "{label}" !important;
            display: block !important;
            width: auto !important;
            min-width: 1.2rem !important;
            height: 1.2rem !important;
            box-sizing: content-box !important;
            padding: 0 1.45rem 0 0 !important;
            right: 1.0rem !important;
            font-size: 0.8rem !important;
            line-height: 1.2rem !important;
            font-weight: 800 !important;
            text-align: right !important;
            color: {color} !important;
            background: transparent url("data:image/svg+xml,{quote(svg, safe='')}") no-repeat right center / 1.15rem 1.15rem !important;
            -webkit-mask: none !important;
            mask: none !important;
        }}
        """)
    render_safe_html("<style>" + "\n".join(rules) + "</style>")


def render_dashboard_attention_panel(key, info):
    if info["error"]:
        with st.expander("Aandachtspunten - controle niet beschikbaar", expanded=True):
            st.warning(info["error"])
        return
    rows = info["rows"]
    count = len(rows)
    if not count:
        return
    with st.expander(f"Aandachtspunten ({count})", expanded=True):
        st.caption("Alle fietsen en ritten, onafhankelijk van de huidige filters.")
        if key == "ritten":
            st.warning(f"{count} rit(ten) zonder fiets-toewijzing. Wijs een fiets toe in de kolom Fiets; anders tellen ze niet mee voor onderhoudskilometers.")
            cols = ["start_time", "garmin_title", "distance_km", "sport", "sub_sport", "file_name"]
            preview = rows.copy()
            if "start_time" in preview.columns:
                preview = preview.sort_values("start_time", ascending=False)
            preview = preview[[col for col in cols if col in preview.columns]].rename(columns={
                "start_time": "Start", "garmin_title": "Titel", "distance_km": "Afstand (km)",
                "sport": "Sport", "sub_sport": "Sub-sport", "file_name": "FIT file"})
        else:
            urgent = info["urgent"]
            if urgent:
                st.error(f"{urgent} dringend; {count - urgent} aandacht gewenst.")
            else:
                st.warning(f"{count} onderdeel/onderdelen vragen aandacht.")
            cols = ["prioriteit", "onderdeel", "actie", "reden", "km_info", "status", "rotatiegroep", "fiets"]
            preview = rows[[col for col in cols if col in rows.columns]].rename(columns={
                "prioriteit": "Prioriteit", "onderdeel": "Onderdeel", "actie": "Actie", "reden": "Reden",
                "km_info": "Km-info", "status": "Status", "rotatiegroep": "Rotatiegroep", "fiets": "Fiets"})
        st.dataframe(preview, width="stretch", hide_index=True)


def render_maintenance_page():
    inject_maintenance_redesign_css()
    render_dashboard_attention_panel("onderhoud", dashboard_attention["onderhoud"])
    # Onderhoud-paginatitel bewust verborgen: de tabs vormen hier de paginaheader.
    component_usage = load_maintenance_data()
    chain_condition_segments = load_chain_condition_segments()
    if component_usage.empty:
        st.warning(
            "Geen component_usage-data gevonden. "
            "Draai eerst scripts/10_update_component_usage.py."
        )
        return
    maintenance_workspace_options = [
        "🛠️ Onderdelen beheren",
        "📋 Onderhoudsacties beheren",
        "⛓️ Kettingmetingen beheren",
    ]
    st.session_state.pop("open_recent_maintenance_input_after_rerun", None)
    st.session_state.pop("close_recent_maintenance_input_after_rerun", None)
    if (
        st.session_state.get("maintenance_workspace_tab")
        not in maintenance_workspace_options
    ):
        st.session_state.maintenance_workspace_tab = "🛠️ Onderdelen beheren"
    previous_workspace = st.session_state.get(
        "previous_maintenance_workspace_tab",
        st.session_state.get("maintenance_workspace_tab"),
    )
    maintenance_workspace_target = st.session_state.pop(
        "maintenance_workspace_tab_target",
        None,
    )
    if maintenance_workspace_target in maintenance_workspace_options:
        st.session_state["maintenance_workspace_tab"] = maintenance_workspace_target
    # Oude lokale kettingmeting-filters kunnen de globale fietsfilter visueel tegenwerken.
    for stale_key in [
        "chain_measurements_filter_rotatiegroep",
        "chain_measurements_filter_fiets",
        "chain_measurements_filter_ketting",
        "kettingmetingen_filter_rotatiegroep",
        "kettingmetingen_filter_fiets",
        "kettingmetingen_filter_ketting",
    ]:
        if stale_key in st.session_state:
            st.session_state.pop(stale_key, None)
    header_left, header_right = st.columns([3.4, 1.15])
    with header_left:
        maintenance_workspace = render_maintenance_workspace_pills(
            maintenance_workspace_options
        )
    with header_right:
        onderhoud_filter_fietsen = []
        try:
            onderhoud_filter_source = component_usage.copy()
            if "fiets_component" in onderhoud_filter_source.columns:
                onderhoud_filter_fietsen = sorted(
                    [
                        str(value)
                        for value in onderhoud_filter_source["fiets_component"].dropna().unique()
                        if str(value).strip()
                    ]
                )
        except Exception:
            onderhoud_filter_fietsen = []
        onderhoud_fiets_options = ["Kies fiets"] + onderhoud_filter_fietsen
        current_onderhoud_fiets = st.session_state.get(
            "maintenance_filter_fiets",
            "Kies fiets",
        )
        if current_onderhoud_fiets == "Alle":
            current_onderhoud_fiets = "Kies fiets"
        if current_onderhoud_fiets not in onderhoud_fiets_options:
            current_onderhoud_fiets = "Kies fiets"
        st.selectbox(
            "Fiets",
            onderhoud_fiets_options,
            index=onderhoud_fiets_options.index(current_onderhoud_fiets),
            key="maintenance_filter_fiets",
            label_visibility="collapsed",
            placeholder="Kies fiets",
        )
    if previous_workspace != maintenance_workspace:
        if maintenance_workspace != "🛠️ Onderdelen beheren":
            st.session_state.show_component_entry_form = False
            st.session_state.show_component_edit_form = False
            st.session_state.component_delete_selected_id = ""
        if maintenance_workspace != "📋 Onderhoudsacties beheren":
            st.session_state.show_maintenance_entry_form = False
            st.session_state.show_maintenance_edit_form = False
            st.session_state.maintenance_delete_selected_id = ""
        if maintenance_workspace != "⛓️ Kettingmetingen beheren":
            st.session_state.show_chain_wear_entry_form = False
            st.session_state.show_chain_wear_edit_form = False
            st.session_state.chain_wear_delete_selected_id = ""
    st.session_state.previous_maintenance_workspace_tab = maintenance_workspace
    render_maintenance_inline_feedback()
    if maintenance_workspace == "🛠️ Onderdelen beheren":
        pass
    elif maintenance_workspace == "📋 Onderhoudsacties beheren":
        render_maintenance_management_table(show_toggle=False)
        render_maintenance_entry_form(show_toggle=False)
        render_maintenance_edit_form(show_toggle=False)
        return
    elif maintenance_workspace == "⛓️ Kettingmetingen beheren":
        render_chain_wear_management_table(show_toggle=False)
        render_chain_wear_entry_form(show_toggle=False)
        render_chain_wear_edit_form(show_toggle=False)
        return
    for col in [
        "component_id",
        "rotatiegroep",
        "soort_onderdeel",
        "status_berekend",
        "fiets_component",
        "weergavenaam",
    ]:
        if col not in component_usage.columns:
            component_usage[col] = ""
    # component-top-filters-v2
    # Bovenste filters voor Onderdelen beheren.
    # Deze delen rotatiegroep en onderdeelsoort met de acties-tab.
    # Status delen we bewust niet: bij acties is dat actietype, bij onderdelen componentstatus.
    def _component_top_filter_options(df, column):
        if df is None or df.empty or column not in df.columns:
            return ["Alle"]
    
        values = []
    
        for value in df[column].fillna("").astype(str).str.strip().tolist():
            if not value or value.lower() in {"nan", "none", "nat", "-"}:
                continue
    
            if value not in values:
                values.append(value)
    
        return ["Alle"] + sorted(values, key=lambda item: str(item).lower())
    
    component_filter_source = component_usage.copy()
    component_selected_fiets = st.session_state.get(
        "maintenance_filter_fiets",
        "Kies fiets",
    )
    
    if (
        is_real_fiets_filter(component_selected_fiets)
        and "fiets_component" in component_filter_source.columns
    ):
        component_filter_source = component_filter_source[
            component_filter_source["fiets_component"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(str(component_selected_fiets).strip())
        ].copy()
    
    component_rotatiegroep_options = _component_top_filter_options(
        component_filter_source,
        "rotatiegroep",
    )
    component_soort_options = _component_top_filter_options(
        component_filter_source,
        "soort_onderdeel",
    )
    
    if st.session_state.get("maintenance_filter_rotatiegroep", "Alle") not in component_rotatiegroep_options:
        st.session_state["maintenance_filter_rotatiegroep"] = "Alle"
    
    if st.session_state.get("maintenance_filter_soort_onderdeel", "Alle") not in component_soort_options:
        st.session_state["maintenance_filter_soort_onderdeel"] = "Alle"
    
    component_filter_cols = st.columns([0.72, 1.32, 1.32, 3.0])
    
    with component_filter_cols[0]:
        if st.button(
            "↩️ Reset",
            key="component_top_clear_filters",
            width="stretch",
            type="secondary",
        ):
            st.session_state.pop("maintenance_filter_rotatiegroep", None)
            st.session_state.pop("maintenance_filter_soort_onderdeel", None)
            rb_component_tile_clear()
            st.session_state.component_delete_selected_id = ""
            st.rerun()
    
    with component_filter_cols[1]:
        selected_rotatiegroep = st.selectbox(
            "Rotatiegroep",
            component_rotatiegroep_options,
            key="maintenance_filter_rotatiegroep",
            label_visibility="collapsed",
            format_func=lambda value: "Kies rotatiegroep" if value == "Alle" else value,
        )
    
    with component_filter_cols[2]:
        selected_onderdeel = st.selectbox(
            "Onderdeelsoort",
            component_soort_options,
            key="maintenance_filter_soort_onderdeel",
            label_visibility="collapsed",
            format_func=lambda value: "Kies onderdeelsoort" if value == "Alle" else value,
        )
    
    if selected_rotatiegroep != "Alle":
        component_usage = component_usage[
            component_usage["rotatiegroep"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(str(selected_rotatiegroep).strip())
        ].copy()
    
    if selected_onderdeel != "Alle":
        component_usage = component_usage[
            component_usage["soort_onderdeel"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq(str(selected_onderdeel).strip())
        ].copy()
    
    component_board_group_mode = render_component_summary_cards(component_usage)
    filtered = component_usage.copy()
    shared_filter_keys = [
        "maintenance_filter_rotatiegroep",
        "maintenance_filter_soort_onderdeel",
        "maintenance_filter_status",
        "maintenance_filter_fiets",
    ]
    selected_rotatiegroep = st.session_state.get(
        "maintenance_filter_rotatiegroep",
        "Alle",
    )
    selected_onderdeel = st.session_state.get(
        "maintenance_filter_soort_onderdeel",
        "Alle",
    )
    # component-top-filters-v2: statusfilter van acties-tab niet toepassen op onderdelen-tab.
    selected_status = "Alle"
    selected_fiets = st.session_state.get(
        "maintenance_filter_fiets",
        "Kies fiets",
    )
    if selected_rotatiegroep != "Alle":
        filtered = filtered[
            filtered["rotatiegroep"].astype(str) == selected_rotatiegroep
        ].copy()
        chart_group_df = filtered.copy()
    else:
        chart_group_df = pd.DataFrame()
    if selected_onderdeel != "Alle":
        filtered = filtered[
            filtered["soort_onderdeel"].astype(str) == selected_onderdeel
        ].copy()
    if selected_status != "Alle":
        filtered = filtered[
            filtered["status_berekend"].astype(str) == selected_status
        ].copy()
    if is_real_fiets_filter(selected_fiets):
        filtered = filtered[
            filtered["fiets_component"].astype(str) == selected_fiets
        ].copy()
    filtered = rb_component_tile_filter(filtered)
    numeric_cols = [
        "km_totaal_in_gebruik",
        "km_sinds_laatste_installatie",
        "laatste_slijtage_percentage",
        "laatste_slijtage_kmstand",
        "km_sinds_laatste_slijtagemeting",
    ]
    for col in numeric_cols:
        if col in filtered.columns:
            filtered[col] = pd.to_numeric(filtered[col], errors="coerce")
    if "laatste_slijtage_percentage" in filtered.columns:
        filtered["slijtage_rek_percentage"] = pd.to_numeric(
            filtered["laatste_slijtage_percentage"],
            errors="coerce",
        )
    # Type + nummer compact maken, bv:
    # Ketting 1, Ketting 2, Cassette, Groot kettingblad
    filtered["type_nummer"] = filtered["soort_onderdeel"].fillna("").astype(str)
    if "kettingnummer" in filtered.columns:
        kettingnummer_text = (
            filtered["kettingnummer"]
            .fillna("")
            .astype(str)
            .str.replace(".0", "", regex=False)
            .str.strip()
        )
        is_ketting_met_nummer = (
            filtered["soort_onderdeel"].astype(str).eq("Ketting")
            & kettingnummer_text.ne("")
        )
        filtered.loc[
            is_ketting_met_nummer,
            "type_nummer",
        ] = "Ketting " + kettingnummer_text[is_ketting_met_nummer]
    primary_cols = [
        "rotatiegroep",
        "type_nummer",
        "km_sinds_laatste_installatie",
        "km_totaal_in_gebruik",
        "slijtage_rek_percentage",
        "km_sinds_laatste_slijtagemeting",
        "status_berekend",
    ]
    secondary_cols = [
        "weergavenaam",
        "huidige_fiets",
        "laatste_slijtage_kmstand",
        "laatste_installatie_kmstand",
        "laatste_demontage_kmstand",
        "controle",
    ]
    display_cols = [
        col
        for col in primary_cols + secondary_cols
        if col in filtered.columns
    ]
    if filtered.empty:
        st.info("Geen onderdelen voor deze filters.")
        if st.button(
            "Nieuw onderdeel toevoegen",
            key="component_usage_table_open_new_empty",
            use_container_width=True,
        ):
            st.session_state.show_component_entry_form = True
            st.session_state.show_component_edit_form = False
            st.session_state.component_delete_selected_id = ""
            st.rerun()
        render_component_entry_form(show_toggle=False)
        return
    # component-actions-like-toolbar-v1
    # Werkbalk voor Onderdelen beheren, gelijk aan de acties-tab maar zonder kettingwissel.
    component_view_mode = st.session_state.get(
        "component_management_view_mode",
        "Kaarten",
    )

    # Use a fresh table widget after changing the tile filter, preventing stale row selections.
    component_table_key = "component_usage_management_dataframe_" + str(st.session_state.get("rb_component_tile_revision", 0))
    component_toolbar_selection_df = filtered.copy()

    component_soort_order = {
        "Cassette": 1,
        "Ketting": 2,
        "Groot kettingblad": 3,
        "Klein kettingblad": 4,
        "Voorband": 5,
        "Achterband": 6,
        "Binnenband voor": 7,
        "Binnenband achter": 8,
        "Remblokjes voor": 9,
        "Remblokjes achter": 10,
        "Schijfremblokjes voor": 11,
        "Schijfremblokjes achter": 12,
        "Remschijf voor": 13,
        "Remschijf achter": 14,
        "Stuurlint": 15,
        "Pedaalplaatjes": 16,
        "Bottom bracket": 17,
        "Balhoofdlagers": 18,
        "Derailleurwieltjes": 19,
    }

    if "soort_onderdeel" in component_toolbar_selection_df.columns:
        component_toolbar_selection_df["_soort_sort"] = (
            component_toolbar_selection_df["soort_onderdeel"]
            .astype(str)
            .map(component_soort_order)
            .fillna(99)
        )

    if "rotatiegroep" in component_toolbar_selection_df.columns:
        component_toolbar_selection_df["rotatiegroep_order"] = (
            component_toolbar_selection_df["rotatiegroep"].apply(rotatiegroep_sort_key)
        )

    if "kettingnummer" in component_toolbar_selection_df.columns:
        component_toolbar_selection_df["kettingnummer_sort"] = pd.to_numeric(
            component_toolbar_selection_df["kettingnummer"],
            errors="coerce",
        ).fillna(999)
    else:
        component_toolbar_selection_df["kettingnummer_sort"] = 999

    component_toolbar_sort_cols = [
        col
        for col in [
            "rotatiegroep_order",
            "rotatiegroep",
            "_soort_sort",
            "kettingnummer_sort",
            "weergavenaam",
        ]
        if col in component_toolbar_selection_df.columns
    ]

    if component_toolbar_sort_cols:
        component_toolbar_selection_df = component_toolbar_selection_df.sort_values(
            component_toolbar_sort_cols,
            ascending=True,
            kind="stable",
        ).copy()

    selected_component_id = ""

    if component_view_mode == "Compacte tabel":
        try:
            component_selection_state = st.session_state.get(
                component_table_key,
                {},
            )
            component_selected_rows = component_selection_state.get(
                "selection",
                {},
            ).get("rows", [])
        except Exception:
            component_selected_rows = []

        if component_selected_rows:
            selected_index = component_selected_rows[0]
            component_selection_df_for_selection = component_toolbar_selection_df.reset_index(
                drop=True
            )

            if 0 <= selected_index < len(component_selection_df_for_selection):
                selected_row = component_selection_df_for_selection.iloc[selected_index]

                if "component_id" in component_selection_df_for_selection.columns:
                    selected_component_id = str(
                        selected_row.get("component_id", "")
                    ).strip()
                elif "id" in component_selection_df_for_selection.columns:
                    selected_component_id = str(
                        selected_row.get("id", "")
                    ).strip()

    render_safe_html(
        """
        <style>
        /* component-toolbar-css-align-actions-v1 */

        [class*="st-key-component_add_button_toolbar"] button,
        [class*="st-key-component_edit_button_toolbar"] button,
        [class*="st-key-component_delete_button_toolbar"] button,
        [class*="st-key-component_design_open_new"] button,
        [class*="st-key-component_design_open_edit"] button,
        [class*="st-key-component_design_prepare_delete"] button {
            background: #ffffff !important;
            background-color: #ffffff !important;
            box-shadow: none !important;
            border-radius: 0.72rem !important;
            min-height: 2.28rem !important;
            padding: 0.22rem 0.78rem !important;
            font-size: 0.88rem !important;
            font-weight: 900 !important;
            white-space: nowrap !important;
        }

        [class*="st-key-component_add_button_toolbar"] button,
        [class*="st-key-component_design_open_new"] button {
            border: 1px solid #86efac !important;
            color: #047857 !important;
        }

        [class*="st-key-component_add_button_toolbar"] button *,
        [class*="st-key-component_design_open_new"] button * {
            color: #047857 !important;
        }

        [class*="st-key-component_edit_button_toolbar"] button,
        [class*="st-key-component_design_open_edit"] button {
            border: 1px solid #bfdbfe !important;
            color: #1d4ed8 !important;
        }

        [class*="st-key-component_edit_button_toolbar"] button *,
        [class*="st-key-component_design_open_edit"] button * {
            color: #1d4ed8 !important;
        }

        [class*="st-key-component_delete_button_toolbar"] button,
        [class*="st-key-component_design_prepare_delete"] button {
            border: 1px solid #fecaca !important;
            color: #b91c1c !important;
        }

        [class*="st-key-component_delete_button_toolbar"] button *,
        [class*="st-key-component_design_prepare_delete"] button * {
            color: #b91c1c !important;
        }

        [class*="st-key-component_view_cards_inactive"] button,
        [class*="st-key-component_view_table_inactive"] button {
            background: #ffffff !important;
            border: 1px solid #e2e8f0 !important;
            color: #475569 !important;
            border-radius: 0.72rem !important;
            min-height: 2.28rem !important;
            font-weight: 900 !important;
            box-shadow: none !important;
        }

        [class*="st-key-component_view_cards_inactive"] button *,
        [class*="st-key-component_view_table_inactive"] button * {
            color: #475569 !important;
        }

        [class*="st-key-component_view_cards_active"] button,
        [class*="st-key-component_view_table_active"] button {
            background: #047857 !important;
            border: 1px solid #047857 !important;
            color: #ffffff !important;
            border-radius: 0.72rem !important;
            min-height: 2.28rem !important;
            font-weight: 950 !important;
            box-shadow: 0 3px 10px rgba(4, 120, 87, 0.16) !important;
        }

        [class*="st-key-component_view_cards_active"] button *,
        [class*="st-key-component_view_table_active"] button * {
            color: #ffffff !important;
        }

        [class*="st-key-component_edit_button_toolbar"] button:disabled,
        [class*="st-key-component_delete_button_toolbar"] button:disabled,
        [class*="st-key-component_design_open_edit"] button:disabled,
        [class*="st-key-component_design_prepare_delete"] button:disabled {
            opacity: 0.42 !important;
            background: #f8fafc !important;
            border-color: #e5e7eb !important;
            color: #94a3b8 !important;
        }

        [class*="st-key-component_edit_button_toolbar"] button:disabled *,
        [class*="st-key-component_delete_button_toolbar"] button:disabled *,
        [class*="st-key-component_design_open_edit"] button:disabled *,
        [class*="st-key-component_design_prepare_delete"] button:disabled * {
            color: #94a3b8 !important;
        }
        </style>
        """
    )

    with st.container(border=True):
        toolbar_left, toolbar_right = st.columns([3.95, 1.45])

        with toolbar_left:
            action_cols = st.columns([0.92, 0.92, 0.92, 2.70])

            with action_cols[0]:
                with st.container(key="component_add_button_toolbar"):
                    if st.button(
                        "＋ Toevoegen",
                        key="component_design_open_new",
                        width="stretch",
                        type="secondary",
                        help="Nieuw onderdeel toevoegen",
                    ):
                        reset_component_entry_form_state()
                        st.session_state.show_component_entry_form = True
                        st.session_state.show_component_edit_form = False
                        st.session_state.component_delete_selected_id = ""
                        st.rerun()

            with action_cols[1]:
                if component_view_mode == "Compacte tabel":
                    with st.container(key="component_edit_button_toolbar"):
                        if st.button(
                            "✎ Bewerken",
                            key="component_design_open_edit",
                            disabled=not selected_component_id,
                            width="stretch",
                            type="secondary",
                            help="Geselecteerd onderdeel bewerken",
                        ):
                            selected_choice = component_choice_by_id(selected_component_id)

                            if not selected_choice:
                                st.error(
                                    "Kon het geselecteerde onderdeel niet koppelen "
                                    "aan het bewerkformulier."
                                )
                                return

                            st.session_state.show_component_entry_form = False
                            st.session_state.show_component_edit_form = True
                            st.session_state.component_edit_choice = selected_choice
                            st.session_state.component_delete_selected_id = ""
                            st.rerun()
                else:
                    st.empty()

            with action_cols[2]:
                if component_view_mode == "Compacte tabel":
                    with st.container(key="component_delete_button_toolbar"):
                        if st.button(
                            "🗑︎ Verwijderen",
                            key="component_design_prepare_delete",
                            disabled=not selected_component_id,
                            width="stretch",
                            type="secondary",
                            help="Geselecteerd onderdeel verwijderen",
                        ):
                            st.session_state.show_component_entry_form = False
                            st.session_state.show_component_edit_form = False
                            st.session_state.component_edit_choice = ""
                            st.session_state.component_delete_selected_id = selected_component_id
                            st.session_state.confirm_delete_selected_component = False
                            st.rerun()
                else:
                    st.empty()

        with toolbar_right:
            view_cols = st.columns([1, 1])

            cards_active = component_view_mode == "Kaarten"
            table_active = component_view_mode == "Compacte tabel"

            with view_cols[0]:
                with st.container(
                    key=(
                        "component_view_cards_active"
                        if cards_active
                        else "component_view_cards_inactive"
                    )
                ):
                    if st.button(
                        "Kaarten",
                        key="component_set_view_cards",
                        width="stretch",
                    ):
                        if not cards_active:
                            st.session_state["component_management_view_mode"] = "Kaarten"
                            st.rerun()

            with view_cols[1]:
                with st.container(
                    key=(
                        "component_view_table_active"
                        if table_active
                        else "component_view_table_inactive"
                    )
                ):
                    if st.button(
                        "Compacte tabel",
                        key="component_set_view_table",
                        width="stretch",
                    ):
                        if not table_active:
                            st.session_state["component_management_view_mode"] = "Compacte tabel"
                            st.rerun()

    # rb-component-render-slot-v5
    # Replace the previous content at this position before drawing the new branch.
    # This avoids keeping an old grid and a new form as separate siblings.
    component_content_slot = st.empty()
    component_content_slot.empty()
    with component_content_slot.container():
        edit_error = st.session_state.pop("rb_component_edit_error_v5", None)
        if edit_error:
            st.error(edit_error)
        if (
            st.session_state.get("show_component_entry_form", False)
            or st.session_state.get("show_component_edit_form", False)
        ):
            render_component_entry_form(show_toggle=False)
            render_component_edit_form(show_toggle=False)
            return

        if component_view_mode == "Kaarten":
            render_component_card_grid(filtered, component_board_group_mode)
            return
    # Keep the existing compact table and its selection handling unchanged.

    # component-compact-table-under-toolbar-v1
    # Compacte tabel op exact dezelfde positie als de kaarten.
    if component_view_mode == "Compacte tabel":
        component_compact_df = component_toolbar_selection_df.copy()

        compact_display_cols = [
            col
            for col in display_cols
            if col in component_compact_df.columns
        ]

        if not compact_display_cols:
            st.info("Geen kolommen om te tonen.")
            return

        def style_component_compact_row(row):
            is_mounted = str(row.get("status_berekend", "")).strip() == "Gemonteerd"

            styles = []

            for col in row.index:
                if is_mounted and col in primary_cols:
                    styles.append(
                        "background-color: rgba(219, 234, 254, 0.95); "
                        "font-weight: 700;"
                    )
                elif col in secondary_cols:
                    styles.append(
                        "background-color: rgba(243, 244, 246, 0.72); "
                        "color: #6b7280;"
                    )
                else:
                    styles.append("")

            return styles

        styled_component_compact_df = component_compact_df[
            compact_display_cols
        ].style.apply(
            style_component_compact_row,
            axis=1,
        )

        event = st.dataframe(
            styled_component_compact_df,
            width="stretch",
            hide_index=True,
            key=component_table_key,
            on_select="rerun",
            selection_mode="single-row",
            column_config={
                "rotatiegroep": st.column_config.TextColumn(
                    "Rotatiegroep",
                    width="medium",
                ),
                "type_nummer": st.column_config.TextColumn(
                    "Type",
                    width="small",
                ),
                "km_sinds_laatste_installatie": st.column_config.NumberColumn(
                    "Huidige montage",
                    format="%.1f km",
                    width="small",
                ),
                "km_totaal_in_gebruik": st.column_config.NumberColumn(
                    "Totaal km",
                    format="%.1f km",
                    width="small",
                ),
                "slijtage_rek_percentage": st.column_config.NumberColumn(
                    "Rek/slijtage",
                    format="%.2f%%",
                    width="small",
                ),
                "km_sinds_laatste_slijtagemeting": st.column_config.NumberColumn(
                    "Sinds check",
                    format="%.1f km",
                    width="small",
                ),
                "status_berekend": st.column_config.TextColumn(
                    "Status",
                    width="medium",
                ),
                "weergavenaam": st.column_config.TextColumn(
                    "Onderdeel",
                    width="large",
                ),
                "huidige_fiets": st.column_config.TextColumn(
                    "Gemonteerd op",
                    width="medium",
                ),
                "laatste_slijtage_kmstand": st.column_config.NumberColumn(
                    "Meting bij",
                    format="%.1f km",
                    width="small",
                ),
                "laatste_installatie_kmstand": st.column_config.NumberColumn(
                    "Installatie bij",
                    format="%.1f km",
                    width="small",
                ),
                "laatste_demontage_kmstand": st.column_config.NumberColumn(
                    "Demontage bij",
                    format="%.1f km",
                    width="small",
                ),
                "controle": st.column_config.TextColumn(
                    "Controle",
                    width="large",
                ),
            },
        )

        if selected_component_id:
            st.caption(f"Geselecteerd onderdeel: {selected_component_id}")
        else:
            st.caption(
                "Selecteer een rij in de compacte tabel. Daarna kun je bovenaan Bewerken of Verwijderen gebruiken."
            )

        delete_component_id = st.session_state.get(
            "component_delete_selected_id",
            "",
        )

        if delete_component_id:
            delete_choice = component_choice_by_id(delete_component_id)

            st.warning("Controleer het geselecteerde onderdeel vóór verwijderen.")

            if delete_choice:
                st.code(delete_choice, language="text")
            else:
                st.code(delete_component_id, language="text")

            references = component_reference_summary(delete_component_id)
            has_references = references["total_count"] > 0

            if has_references:
                st.error(
                    references["summary"]
                    + "\n\nVerwijder eerst de gekoppelde onderhoudsacties "
                    "en/of kettingmetingen via de beheertabellen. "
                    "Daarna kun je dit onderdeel verwijderen."
                )
            else:
                st.caption(
                    "Geen gekoppelde onderhoudsacties of kettingmetingen gevonden. "
                    "Verwijderen is veilig als dit testdata of foutieve invoer was."
                )

            confirm_delete = st.checkbox(
                "Ik wil dit geselecteerde onderdeel verwijderen",
                key="confirm_delete_selected_component",
                disabled=has_references,
            )

            c_delete_1, c_delete_2 = st.columns(2)

            with c_delete_1:
                if st.button(
                    "🗑️ Verwijderen bevestigen",
                    key="component_usage_table_confirm_delete",
                    disabled=(not confirm_delete or has_references),
                    use_container_width=True,
                ):
                    try:
                        row_idx, summary = clear_component_row_by_id(
                            delete_component_id
                        )

                        if row_idx is None:
                            st.info(summary)
                            return

                        log = run_maintenance_workbook_full_update()

                        st.session_state.refresh_success = True
                        st.session_state.refresh_log = (
                            f"Onderdeel verwijderd uit Excel-rij {row_idx}\n"
                            f"{summary}\n\n{log}"
                        )
                        st.session_state.component_delete_selected_id = ""

                        st.rerun()

                    except PermissionError:
                        st.error(
                            "Kon het onderhoudsbestand niet opslaan. "
                            "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                        )

                    except Exception as e:
                        st.error(f"Onderdeel verwijderen is mislukt: {e}")

            with c_delete_2:
                if st.button(
                    "↩️ Verwijderen annuleren",
                    key="component_usage_table_cancel_delete",
                    use_container_width=True,
                ):
                    st.session_state.component_delete_selected_id = ""
                    st.rerun()

        return

    soort_order = {
        "Cassette": 1,
        "Ketting": 2,
        "Groot kettingblad": 3,
        "Klein kettingblad": 4,
        "Voorband": 5,
        "Achterband": 6,
        "Binnenband voor": 7,
        "Binnenband achter": 8,
        "Remblokjes voor": 9,
        "Remblokjes achter": 10,
        "Schijfremblokjes voor": 11,
        "Schijfremblokjes achter": 12,
        "Remschijf voor": 13,
        "Remschijf achter": 14,
        "Stuurlint": 15,
        "Pedaalplaatjes": 16,
        "Bottom bracket": 17,
        "Balhoofdlagers": 18,
        "Derailleurwieltjes": 19,
    }
    filtered["_soort_sort"] = (
        filtered["soort_onderdeel"]
        .astype(str)
        .map(soort_order)
        .fillna(99)
    )
    filtered["rotatiegroep_order"] = (
        filtered["rotatiegroep"]
        .apply(rotatiegroep_sort_key)
    )
    if "kettingnummer" in filtered.columns:
        filtered["kettingnummer_sort"] = pd.to_numeric(
            filtered["kettingnummer"],
            errors="coerce",
        ).fillna(999)
    else:
        filtered["kettingnummer_sort"] = 999
    sort_cols = [
        col
        for col in [
            "rotatiegroep_order",
            "rotatiegroep",
            "_soort_sort",
            "kettingnummer_sort",
            "weergavenaam",
        ]
        if col in filtered.columns
    ]
    filtered = filtered.sort_values(
        sort_cols,
        ascending=True,
        kind="stable",
    ).copy()
    table_df = filtered[display_cols].copy()
    def style_maintenance_row(row):
        is_mounted = str(row.get("status_berekend", "")).strip() == "Gemonteerd"
        styles = []
        for col in row.index:
            if is_mounted and col in primary_cols:
                styles.append(
                    "background-color: rgba(219, 234, 254, 0.95); "
                    "font-weight: 700;"
                )
            elif col in secondary_cols:
                styles.append(
                    "background-color: rgba(243, 244, 246, 0.72); "
                    "color: #6b7280;"
                )
            else:
                styles.append("")
        return styles
    styled_table = table_df.style.apply(
        style_maintenance_row,
        axis=1,
    )
    st.caption(
        f"{len(filtered)} onderdelen gevonden. Selecteer een rij om te bewerken of verwijderen."
    )
    event = st.dataframe(
        styled_table,
        width="stretch",
        hide_index=True,
        key=component_table_key,
        on_select="rerun",
        selection_mode="single-row",
        column_config={
            "rotatiegroep": st.column_config.TextColumn(
                "Rotatiegroep",
                width="medium",
            ),
            "type_nummer": st.column_config.TextColumn(
                "Type",
                width="small",
            ),
            "km_sinds_laatste_installatie": st.column_config.NumberColumn(
                "Huidige montage",
                format="%.1f km",
                width="small",
            ),
            "km_totaal_in_gebruik": st.column_config.NumberColumn(
                "Totaal km",
                format="%.1f km",
                width="small",
            ),
            "slijtage_rek_percentage": st.column_config.NumberColumn(
                "Rek/slijtage",
                format="%.2f%%",
                width="small",
            ),
            "km_sinds_laatste_slijtagemeting": st.column_config.NumberColumn(
                "Sinds check",
                format="%.1f km",
                width="small",
            ),
            "status_berekend": st.column_config.TextColumn(
                "Status",
                width="medium",
            ),
            "weergavenaam": st.column_config.TextColumn(
                "Onderdeel",
                width="large",
            ),
            "huidige_fiets": st.column_config.TextColumn(
                "Gemonteerd op",
                width="medium",
            ),
            "laatste_slijtage_kmstand": st.column_config.NumberColumn(
                "Meting bij",
                format="%.1f km",
                width="small",
            ),
            "laatste_installatie_kmstand": st.column_config.NumberColumn(
                "Installatie bij",
                format="%.1f km",
                width="small",
            ),
            "laatste_demontage_kmstand": st.column_config.NumberColumn(
                "Demontage bij",
                format="%.1f km",
                width="small",
            ),
            "controle": st.column_config.TextColumn(
                "Controle",
                width="large",
            ),
                },
    )
    selected_rows = []
    try:
        selected_rows = event.selection.rows
    except AttributeError:
        try:
            selected_rows = event["selection"]["rows"]
        except Exception:
            selected_rows = []
    selected_component_id = ""
    if selected_rows:
        selected_index = selected_rows[0]
        filtered_for_selection = filtered.reset_index(drop=True)
        if 0 <= selected_index < len(filtered_for_selection):
            selected_row = filtered_for_selection.iloc[selected_index]
            if "component_id" in filtered_for_selection.columns:
                selected_component_id = str(
                    selected_row.get("component_id", "")
                ).strip()
            elif "id" in filtered_for_selection.columns:
                selected_component_id = str(
                    selected_row.get("id", "")
                ).strip()
        else:
            selected_component_id = ""
    if (
        selected_component_id
        and st.session_state.get("show_component_edit_form", False)
        and choice_id_from_label(
            st.session_state.get("component_edit_choice", "")
        ) != selected_component_id
    ):
        selected_choice = component_choice_by_id(selected_component_id)
        if selected_choice:
            st.session_state.component_edit_choice = selected_choice
    elif (
        not selected_component_id
        and st.session_state.get("show_component_edit_form", False)
    ):
        st.session_state.show_component_edit_form = False
        st.session_state.component_edit_choice = ""
    if (
        selected_component_id
        and st.session_state.get("component_delete_selected_id", "")
        and st.session_state.get("component_delete_selected_id", "") != selected_component_id
    ):
        st.session_state.component_delete_selected_id = selected_component_id
        st.session_state.confirm_delete_selected_component = False
    elif (
        not selected_component_id
        and st.session_state.get("component_delete_selected_id", "")
    ):
        st.session_state.component_delete_selected_id = ""
        st.session_state.confirm_delete_selected_component = False
    st.caption(
        "Selecteer een rij in de compacte tabel. Daarna kun je bovenaan Bewerk of Verwijderen gebruiken."
    )

    delete_component_id = st.session_state.get(
        "component_delete_selected_id",
        "",
    )
    if delete_component_id:
        delete_choice = component_choice_by_id(delete_component_id)
        st.warning("Controleer het geselecteerde onderdeel vóór verwijderen.")
        if delete_choice:
            st.code(delete_choice, language="text")
        else:
            st.code(delete_component_id, language="text")
        references = component_reference_summary(delete_component_id)
        has_references = references["total_count"] > 0
        if has_references:
            st.error(
                references["summary"]
                + "\n\nVerwijder eerst de gekoppelde onderhoudsacties "
                "en/of kettingmetingen via de beheertabellen. "
                "Daarna kun je dit onderdeel verwijderen."
            )
        else:
            st.caption(
                "Geen gekoppelde onderhoudsacties of kettingmetingen gevonden. "
                "Verwijderen is veilig als dit testdata of foutieve invoer was."
            )
        confirm_delete = st.checkbox(
            "Ik wil dit geselecteerde onderdeel verwijderen",
            key="confirm_delete_selected_component",
            disabled=has_references,
        )
        c_delete_1, c_delete_2 = st.columns(2)
        with c_delete_1:
            if st.button(
                "🗑️ Verwijderen bevestigen",
                key="component_usage_table_confirm_delete",
                disabled=(not confirm_delete or has_references),
                use_container_width=True,
            ):
                try:
                    row_idx, summary = clear_component_row_by_id(
                        delete_component_id
                    )
                    if row_idx is None:
                        st.info(summary)
                        return
                    log = run_maintenance_workbook_full_update()
                    st.session_state.refresh_success = True
                    st.session_state.refresh_log = (
                        f"Onderdeel verwijderd uit Excel-rij {row_idx}\n"
                        f"{summary}\n\n{log}"
                    )
                    st.session_state.component_delete_selected_id = ""
                    st.rerun()
                except PermissionError:
                    st.error(
                        "Kon het onderhoudsbestand niet opslaan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Onderdeel verwijderen is mislukt: {e}")
        with c_delete_2:
            if st.button(
                "↩️ Verwijderen annuleren",
                key="component_usage_table_cancel_delete",
                use_container_width=True,
            ):
                st.session_state.component_delete_selected_id = ""
                st.rerun()
    render_component_entry_form(show_toggle=False)
    render_component_edit_form(show_toggle=False)
    # Onderdelenkaarten standaard tonen onder de statuskaarten en onderdelenbeheer.
    # Compacte kettinggrafiek onder de tabel:
    # per ketting: totaal km en huidige montage naast elkaar.
    if selected_rotatiegroep != "Alle" and not chart_group_df.empty:
        group_df = chart_group_df.copy()
        cassette_df = group_df[
            group_df["soort_onderdeel"].astype(str).eq("Cassette")
        ].copy()
        chain_df = group_df[
            group_df["soort_onderdeel"].astype(str).eq("Ketting")
        ].copy()
        if not chain_df.empty:
            for col in [
                "km_totaal_in_gebruik",
                "km_sinds_laatste_installatie",
            ]:
                chain_df[col] = pd.to_numeric(
                    chain_df.get(col, 0),
                    errors="coerce",
                ).fillna(0)
            if "kettingnummer" in chain_df.columns:
                chain_df["kettingnummer_sort"] = pd.to_numeric(
                    chain_df["kettingnummer"],
                    errors="coerce",
                ).fillna(999)
                chain_df["ketting_label"] = (
                    "Ketting "
                    + chain_df["kettingnummer"]
                    .fillna("")
                    .astype(str)
                    .str.replace(".0", "", regex=False)
                    .str.strip()
                )
            else:
                chain_df["kettingnummer_sort"] = 999
                chain_df["ketting_label"] = (
                    chain_df["weergavenaam"]
                    .fillna("")
                    .astype(str)
                )
            chain_df = chain_df.sort_values(
                ["kettingnummer_sort", "ketting_label"],
                ascending=True,
            ).copy()
            chart_col, cassette_col = st.columns([4, 1.35])
            with chart_col:
                condition_color_map = {
                    "< 0,50% rek": "#16a34a",
                    "0,50% rek bereikt": "#f59e0b",
                    "0,75% rek bereikt": "#dc2626",
                    "Onbekend": "#94a3b8",
                }
                condition_order = [
                    "< 0,50% rek",
                    "0,50% rek bereikt",
                    "0,75% rek bereikt",
                    "Onbekend",
                ]
                chain_order = chain_df["component_id"].astype(str).tolist()
                chain_label_by_component = dict(
                    zip(
                        chain_df["component_id"].astype(str),
                        chain_df["ketting_label"].astype(str),
                    )
                )
                segments_for_chart = pd.DataFrame()
                if not chain_condition_segments.empty:
                    segments_for_chart = chain_condition_segments.copy()
                    for col in [
                        "component_id",
                        "segment_km",
                        "conditie_label",
                    ]:
                        if col not in segments_for_chart.columns:
                            segments_for_chart[col] = ""
                    segments_for_chart["component_id"] = (
                        segments_for_chart["component_id"]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                    )
                    segments_for_chart = segments_for_chart[
                        segments_for_chart["component_id"].isin(chain_order)
                    ].copy()
                    segments_for_chart["segment_km"] = pd.to_numeric(
                        segments_for_chart["segment_km"],
                        errors="coerce",
                    ).fillna(0)
                    segments_for_chart["conditie_label"] = (
                        segments_for_chart["conditie_label"]
                        .fillna("Onbekend")
                        .astype(str)
                        .str.strip()
                    )
                    segments_for_chart.loc[
                        ~segments_for_chart["conditie_label"].isin(condition_order),
                        "conditie_label",
                    ] = "Onbekend"
                if segments_for_chart.empty:
                    segments_for_chart = chain_df[
                        [
                            "component_id",
                            "km_totaal_in_gebruik",
                        ]
                    ].copy()
                    segments_for_chart["component_id"] = (
                        segments_for_chart["component_id"]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                    )
                    segments_for_chart["segment_km"] = pd.to_numeric(
                        segments_for_chart["km_totaal_in_gebruik"],
                        errors="coerce",
                    ).fillna(0)
                    segments_for_chart["conditie_label"] = "Onbekend"
                segments_for_chart["ketting_label"] = (
                    segments_for_chart["component_id"]
                    .map(chain_label_by_component)
                    .fillna(segments_for_chart["component_id"])
                )
                # Als de laatste bekende rek/slijtage wel bekend is, maar
                # ketting_conditie_segmenten geen bruikbare segmentpositie heeft,
                # toon dan de volledige totaalstaaf in de laatst bekende conditie.
                # Dit voorkomt dat een ketting met 0,75% rek nog groen lijkt.
                forced_condition_rows = []
                for _, chain_row in chain_df.iterrows():
                    component_id = str(chain_row.get("component_id", "")).strip()
                    if not component_id:
                        continue
                    latest_wear = pd.to_numeric(
                        pd.Series([chain_row.get("laatste_slijtage_percentage")]),
                        errors="coerce",
                    ).iloc[0]
                    if pd.isna(latest_wear) or float(latest_wear) < 0.50:
                        continue
                    if float(latest_wear) >= 0.75:
                        forced_label = "0,75% rek bereikt"
                    else:
                        forced_label = "0,50% rek bereikt"
                    has_matching_segment = (
                        segments_for_chart["component_id"].eq(component_id)
                        & segments_for_chart["conditie_label"].eq(forced_label)
                    ).any()
                    if has_matching_segment:
                        continue
                    total_km = pd.to_numeric(
                        pd.Series([chain_row.get("km_totaal_in_gebruik")]),
                        errors="coerce",
                    ).iloc[0]
                    if pd.isna(total_km) or float(total_km) <= 0:
                        continue
                    segments_for_chart = segments_for_chart[
                        ~segments_for_chart["component_id"].eq(component_id)
                    ].copy()
                    forced_condition_rows.append(
                        {
                            "component_id": component_id,
                            "ketting_label": chain_label_by_component.get(
                                component_id,
                                component_id,
                            ),
                            "segment_km": float(total_km),
                            "conditie_label": forced_label,
                        }
                    )
                if forced_condition_rows:
                    segments_for_chart = pd.concat(
                        [
                            segments_for_chart,
                            pd.DataFrame(forced_condition_rows),
                        ],
                        ignore_index=True,
                    )
                segment_plot = (
                    segments_for_chart.groupby(
                        [
                            "component_id",
                            "ketting_label",
                            "conditie_label",
                        ],
                        dropna=False,
                    )["segment_km"]
                    .sum()
                    .reset_index()
                )
                fig_chains = go.Figure()
                chain_labels = [
                    chain_label_by_component.get(component_id, component_id)
                    for component_id in chain_order
                ]
                check_info = [
                    chain_check_text_and_color(row)
                    for row in chain_df.to_dict("records")
                ]
                check_texts = [item[0] for item in check_info]
                check_colors = [item[1] for item in check_info]
                total_km_for_labels = pd.to_numeric(
                    chain_df["km_totaal_in_gebruik"],
                    errors="coerce",
                ).fillna(0)
                label_y_offset = max(total_km_for_labels.max() * 0.04, 25)
                check_label_y = total_km_for_labels + label_y_offset
                for condition_label in condition_order:
                    condition_df = (
                        segment_plot[
                            segment_plot["conditie_label"].eq(condition_label)
                        ]
                        .set_index("component_id")
                        .reindex(chain_order)
                        .reset_index()
                    )
                    y_values = pd.to_numeric(
                        condition_df["segment_km"],
                        errors="coerce",
                    ).fillna(0)
                    if y_values.sum() <= 0:
                        continue
                    fig_chains.add_bar(
                        x=[
                            chain_labels,
                            ["Totaal gebruik"] * len(chain_labels),
                        ],
                        y=y_values,
                        name=condition_label,
                        marker_color=condition_color_map.get(
                            condition_label,
                            "#94a3b8",
                        ),
                        hovertemplate=(
                            "<b>%{x[0]}</b><br>"
                            "Staaf: %{x[1]}<br>"
                            f"Slijtagefase: {condition_label}<br>"
                            "Segment: %{y:.1f} km"
                            "<extra></extra>"
                        ),
                    )
                fig_chains.add_trace(
                    go.Scatter(
                        x=[
                            chain_labels,
                            ["Totaal gebruik"] * len(chain_labels),
                        ],
                        y=check_label_y,
                        mode="text",
                        text=check_texts,
                        textposition="top center",
                        textfont={
                            "size": 15,
                            "color": check_colors,
                            "family": "Arial Black, Arial, sans-serif",
                        },
                        hovertemplate=(
                            "<b>%{x[0]}</b><br>"
                            "%{text}"
                            "<extra></extra>"
                        ),
                        showlegend=False,
                    )
                )
                mounted_km = pd.to_numeric(
                    chain_df["km_sinds_laatste_installatie"],
                    errors="coerce",
                ).fillna(0)
                fig_chains.add_bar(
                    x=[
                        chain_labels,
                        ["Gebruik sinds laatste montage"] * len(chain_labels),
                    ],
                    y=mounted_km,
                    name="Gebruik sinds laatste montage",
                    marker_color="#1f77b4",
                    showlegend=False,
                    hovertemplate=(
                        "<b>%{x[0]}</b><br>"
                        "Gebruik sinds laatste montage: %{y:.1f} km<br>"
                        "<extra></extra>"
                    ),
                )
                fig_chains.update_layout(
                    title={
                        "text": f"Kettinggebruik en slijtagefase binnen {selected_rotatiegroep}",
                        "font": {
                            "size": 17,
                            "color": "#111827",
                        },
                    },
                    barmode="stack",
                    height=335,
                    margin=dict(l=25, r=20, t=68, b=45),
                    xaxis_title="",
                    yaxis_title="km",
                    paper_bgcolor="rgba(255,255,255,0)",
                    plot_bgcolor="rgba(255,255,255,0)",
                    font={
                        "color": "#111827",
                        "size": 13,
                    },
                    legend={
                        "orientation": "h",
                        "yanchor": "bottom",
                        "y": 1.02,
                        "xanchor": "right",
                        "x": 1,
                    },
                    hoverlabel={
                        "bgcolor": "rgba(255,255,255,0.96)",
                        "font": {
                            "size": 13,
                            "color": "#111827",
                        },
                        "bordercolor": "rgba(17,24,39,0.20)",
                    },
                )
                fig_chains.update_xaxes(
                    color="#111827",
                    tickfont={
                        "color": "#111827",
                        "size": 12,
                    },
                    showgrid=False,
                )
                y_axis_max = max(
                    total_km_for_labels.max() * 1.18,
                    check_label_y.max() * 1.08,
                    100,
                )
                fig_chains.update_yaxes(
                    color="#111827",
                    title_font={
                        "color": "#111827",
                        "size": 13,
                    },
                    tickfont={
                        "color": "#111827",
                        "size": 12,
                    },
                    gridcolor="rgba(17,24,39,0.12)",
                    range=[0, y_axis_max],
                )
                st.plotly_chart(
                    fig_chains,
                    width="stretch",
                    key=f"maintenance_chain_condition_usage_{selected_rotatiegroep}",
                    config={
                        "displayModeBar": False,
                        "displaylogo": False,
                        "responsive": True,
                    },
                )
            with cassette_col:
                cassette_total_km = pd.NA
                cassette_name = "Cassette"
                cassette_status = ""
                if not cassette_df.empty:
                    cassette_df["km_totaal_in_gebruik"] = pd.to_numeric(
                        cassette_df.get("km_totaal_in_gebruik", 0),
                        errors="coerce",
                    )
                    cassette_df["_is_mounted"] = (
                        cassette_df["status_berekend"]
                        .astype(str)
                        .eq("Gemonteerd")
                        .astype(int)
                    )
                    cassette_df = cassette_df.sort_values(
                        ["_is_mounted", "km_totaal_in_gebruik"],
                        ascending=[False, False],
                    ).copy()
                    cassette = cassette_df.iloc[0]
                    cassette_total_km = cassette.get(
                        "km_totaal_in_gebruik",
                        pd.NA,
                    )
                    cassette_name = str(
                        cassette.get("weergavenaam", "Cassette")
                    )
                    cassette_status = str(
                        cassette.get("status_berekend", "")
                    )
                def format_km_short(value):
                    if pd.isna(value):
                        return "—"
                    return f"{float(value):.0f} km"
                render_safe_html(
                    f"""
                    <div class="custom-metric-card">
                        <div class="custom-metric-label">
                            Cassette totaal
                        </div>
                        <div class="custom-metric-value">
                            {format_km_short(cassette_total_km)}
                        </div>
                        <div style="margin-top:0.45rem;font-size:0.82rem;color:#64748b;font-weight:700;line-height:1.25;">
                            {cassette_name}<br>
                            {cassette_status}
                        </div>
                    </div>
                    """
                )
rides, weekly, monthly, yearly = load_data()
rides = remove_excluded_data(rides)
rides = apply_ride_bike_assignments_to_rides(rides)
weekly = remove_excluded_data(weekly)
monthly = remove_excluded_data(monthly)
yearly = remove_excluded_data(yearly)
if "dashboard_page" not in st.session_state:
    st.session_state.dashboard_page = "Overzicht"
if "period_view" not in st.session_state:
    st.session_state.period_view = "Jaar"
if "selected_period_values" not in st.session_state:
    st.session_state.selected_period_values = []
if "chart_reset_token" not in st.session_state:
    st.session_state.chart_reset_token = 0
dashboard_attention = build_dashboard_attention_snapshot(rides)
with st.sidebar:
    render_safe_html(
        """
        <style>
/* safe-sidebar-mockup-v3 */
/* Sidebar basis */
section[data-testid="stSidebar"] {
    background: #f8fafc !important;
    border-right: 1px solid #e5e7eb !important;
}
section[data-testid="stSidebar"] .block-container {
    padding-top: 0.35rem !important;
    padding-left: 0.78rem !important;
    padding-right: 0.78rem !important;
}
/* Algemene sidebar-knoppen: meer menu, minder knop */
section[data-testid="stSidebar"] div.stButton > button {
    min-height: 2.36rem !important;
    padding: 0.38rem 0.48rem !important;
    margin: 0.02rem 0 !important;
    background: transparent !important;
    background-color: transparent !important;
    background-image: none !important;
    border: none !important;
    box-shadow: none !important;
    outline: none !important;
    border-radius: 0.74rem !important;
    justify-content: flex-start !important;
    text-align: left !important;
    transform: none !important;
}
section[data-testid="stSidebar"] div.stButton > button p {
    margin: 0 !important;
    width: 100% !important;
    text-align: left !important;
    white-space: pre !important;
    color: #111827 !important;
    font-size: 0.96rem !important;
    font-weight: 520 !important;
    line-height: 1.20 !important;
    letter-spacing: -0.012em !important;
    transform: none !important;
}
section[data-testid="stSidebar"] div.stButton > button p::first-letter {
    font-size: 1.18rem !important;
    font-weight: 560 !important;
    color: #334155 !important;
}
section[data-testid="stSidebar"] div.stButton > button:hover {
    background: #eef6f2 !important;
    border: none !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] div.stButton > button:hover p,
section[data-testid="stSidebar"] div.stButton > button:hover p::first-letter {
    color: #047857 !important;
}
/* Actieve pagina: zachte groene achtergrond zoals mockup */
section[data-testid="stSidebar"] div.stButton > button[kind="primary"] {
    background: #e4f1ea !important;
    border: none !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] div.stButton > button[kind="primary"] p::first-letter {
    color: #047857 !important;
    font-weight: 700 !important;
}
/* Alleen echte navigatie-items: actief bolletje links */
section[data-testid="stSidebar"] [class*="st-key-sidebar_nav_"] div.stButton > button[kind="primary"] {
    position: relative !important;
    padding-left: 1.02rem !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_nav_"] div.stButton > button[kind="primary"]::before {
    content: "";
    position: absolute;
    left: 0.34rem;
    top: 50%;
    transform: translateY(-50%);
    width: 0.42rem;
    height: 0.42rem;
    border-radius: 999px;
    background: #047857;
}
/* Brand: geen vlak, fiets links, titel en subtitel strak */
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple"] {
    background: transparent !important;
    background-color: transparent !important;
    border: none !important;
    box-shadow: none !important;
    margin: -0.18rem 0 1.05rem 0 !important;
    padding: 0 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button {
    position: relative !important;
    min-height: 2.16rem !important;
    padding: 0 0 0 2.28rem !important;
    margin: 0 !important;
    background: transparent !important;
    background-color: transparent !important;
    background-image: none !important;
    border: none !important;
    box-shadow: none !important;
    outline: none !important;
    border-radius: 0 !important;
    text-align: left !important;
    transform: none !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button:hover,
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button:focus {
    background: transparent !important;
    border: none !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button::before {
    content: "";
    position: absolute;
    left: 0.02rem;
    top: 50%;
    transform: translateY(-50%);
    width: 1.88rem;
    height: 1.88rem;
    background-repeat: no-repeat;
    background-position: center;
    background-size: 1.82rem 1.82rem;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' fill='none' stroke='%23047857' stroke-width='4' stroke-linecap='round' stroke-linejoin='round'%3E%3Ccircle cx='18' cy='44' r='10'/%3E%3Ccircle cx='48' cy='44' r='10'/%3E%3Cpath d='M18 44L28 26L38 44H18Z'/%3E%3Cpath d='M28 26H40L48 44'/%3E%3Cpath d='M28 26L24 18H18'/%3E%3Cpath d='M40 26L44 18H50'/%3E%3C/svg%3E");
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button p {
    margin: 0 !important;
    padding: 0 !important;
    transform: none !important;
    text-align: left !important;
    white-space: nowrap !important;
    color: #111827 !important;
    font-size: 1.30rem !important;
    font-weight: 820 !important;
    letter-spacing: -0.045em !important;
    line-height: 1 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button p::first-letter {
    font-size: inherit !important;
    font-weight: inherit !important;
    color: inherit !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button:hover p {
    color: #047857 !important;
}
section[data-testid="stSidebar"] .sidebar-brand-simple-subtitle {
    margin-top: -0.03rem !important;
    margin-left: 2.28rem !important;
    padding: 0 !important;
    transform: none !important;
    text-align: left !important;
    white-space: nowrap !important;
    font-size: 0.72rem !important;
    font-weight: 500 !important;
    line-height: 1.05 !important;
    color: #64748b !important;
    letter-spacing: -0.01em !important;
}
/* Refresh subtiel gescheiden */
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] {
    margin-top: 0.20rem !important;
    margin-bottom: 0.20rem !important;
}
/* Lijnen en filters */
section[data-testid="stSidebar"] hr {
    border-color: #e5e7eb !important;
    margin: 0.70rem 0 !important;
}
section[data-testid="stSidebar"] h3 {
    font-size: 0.94rem !important;
    font-weight: 700 !important;
    color: #111827 !important;
    margin-top: 0.82rem !important;
    margin-bottom: 0.35rem !important;
}
section[data-testid="stSidebar"] details {
    background: #ffffff !important;
    border: none !important;
    border-radius: 0.78rem !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06) !important;
}
section[data-testid="stSidebar"] details summary {
    font-size: 0.92rem !important;
    font-weight: 620 !important;
    color: #111827 !important;
}
section[data-testid="stSidebar"] div[data-testid="stCheckbox"] label p {
    font-size: 0.88rem !important;
    font-weight: 500 !important;
    color: #111827 !important;
}
/* sidebar-visible-finetune-v1 */
/* Brand duidelijk hoger */
section[data-testid="stSidebar"] .block-container {
    padding-top: 0.00rem !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple"] {
    margin-top: -2.10rem !important;
    margin-bottom: 1.18rem !important;
}
/* Brand-fiets groter en Ribbedebie netjes ernaast */
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button {
    min-height: 2.80rem !important;
    padding-left: 2.78rem !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button::before {
    left: 0.00rem !important;
    width: 2.28rem !important;
    height: 2.28rem !important;
    background-size: 2.18rem 2.18rem !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_brand_simple_button"] button p {
    font-size: 1.38rem !important;
    font-weight: 820 !important;
    letter-spacing: -0.046em !important;
}
section[data-testid="stSidebar"] .sidebar-brand-simple-subtitle {
    margin-left: 2.78rem !important;
    margin-top: -0.22rem !important;
    font-size: 0.72rem !important;
}
/* Menu-items: tekstkolom optisch verder naar rechts */
section[data-testid="stSidebar"] [class*="st-key-sidebar_nav_"] div.stButton > button,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button {
    padding-left: 0.76rem !important;
    padding-right: 0.55rem !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_nav_"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p {
    white-space: pre !important;
    font-size: 0.98rem !important;
}
/* Actieve bolletje iets links van de tekst, niet door het symbool heen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_nav_"] div.stButton > button[kind="primary"]::before {
    left: 0.24rem !important;
}
/* sidebar-brand-html-v1 */
/* Schone Ribbedebie-brand: geen st.button meer, dus stabielere uitlijning */
section[data-testid="stSidebar"] .sidebar-brand-home-link {
    display: flex !important;
    align-items: center !important;
    gap: 0.58rem !important;
    width: 100% !important;
    margin: -4.00rem 0 1.20rem 0 !important;
    padding: 0.10rem 0.10rem 0.12rem 0.05rem !important;
    text-decoration: none !important;
    color: inherit !important;
    background: transparent !important;
    border: none !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-link:hover {
    text-decoration: none !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-icon {
    flex: 0 0 2.30rem !important;
    width: 2.30rem !important;
    height: 2.30rem !important;
    display: flex !important;
    align-items: center !important;
    justify-content: center !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-icon svg {
    width: 2.18rem !important;
    height: 2.18rem !important;
    stroke: #047857 !important;
    stroke-width: 4.1 !important;
    stroke-linecap: round !important;
    stroke-linejoin: round !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-text {
    display: flex !important;
    flex-direction: column !important;
    justify-content: center !important;
    min-width: 0 !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-title {
    display: block !important;
    color: #111827 !important;
    font-size: 1.38rem !important;
    font-weight: 850 !important;
    letter-spacing: -0.045em !important;
    line-height: 1.00 !important;
    white-space: nowrap !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-subtitle {
    display: block !important;
    margin-top: 0.16rem !important;
    color: #64748b !important;
    font-size: 0.72rem !important;
    font-weight: 500 !important;
    letter-spacing: -0.01em !important;
    line-height: 1.05 !important;
    white-space: nowrap !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-link:hover .sidebar-brand-home-title {
    color: #047857 !important;
}
/* sidebar-brand-size-tweak-v1 */
/* Alleen logo/brand finetune */
section[data-testid="stSidebar"] .sidebar-brand-home-link {
    margin: -4.00rem 0 1.20rem 0 !important;
    gap: 0.70rem !important;
    padding: 0.10rem 0.10rem 0.12rem 0.05rem !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-icon {
    flex: 0 0 2.85rem !important;
    width: 2.85rem !important;
    height: 2.85rem !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-icon svg {
    width: 2.70rem !important;
    height: 2.70rem !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-title {
    font-size: 1.52rem !important;
    font-weight: 860 !important;
    letter-spacing: -0.047em !important;
    line-height: 0.98 !important;
}
section[data-testid="stSidebar"] .sidebar-brand-home-subtitle {
    margin-top: 0.10rem !important;
    font-size: 0.76rem !important;
    font-weight: 500 !important;
    line-height: 1.05 !important;
}
/* sidebar-menu-hard-clean-v1 */
/* Oude pseudo-iconen hard resetten */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button::after {
    content: none !important;
    display: none !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button {
    position: relative !important;
    display: block !important;
    min-height: 2.46rem !important;
    height: 2.46rem !important;
    padding: 0 !important;
    margin: 0.035rem 0 !important;
    border-radius: 0.82rem !important;
    background: transparent !important;
    background-color: transparent !important;
    background-image: none !important;
    border: none !important;
    box-shadow: none !important;
    outline: none !important;
    text-align: left !important;
    overflow: visible !important;
}
/* Tekstkolom */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p {
    position: absolute !important;
    left: 0 !important;
    right: 0 !important;
    top: 50% !important;
    transform: translateY(-50%) !important;
    margin: 0 !important;
    padding-left: 3.45rem !important;
    padding-right: 2.45rem !important;
    width: 100% !important;
    box-sizing: border-box !important;
    text-align: left !important;
    white-space: nowrap !important;
    color: #111827 !important;
    font-size: 0.98rem !important;
    font-weight: 540 !important;
    line-height: 1 !important;
    letter-spacing: -0.012em !important;
    overflow: visible !important;
}
/* Oude first-letter styling neutraliseren */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::first-letter {
    color: inherit !important;
    font-size: inherit !important;
    font-weight: inherit !important;
}
/* Eén vaste symboolkolom */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    position: absolute !important;
    left: 1.25rem !important;
    top: 50% !important;
    transform: translateY(-50%) !important;
    width: 1.45rem !important;
    text-align: center !important;
    color: #334155 !important;
    font-size: 1.22rem !important;
    font-weight: 650 !important;
    line-height: 1 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before {
    content: "⌂";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before {
    content: "◎";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before {
    content: "🚴";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before {
    content: "▥";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before {
    content: "⚙";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    content: "↻";
}
/* Statuskolom rechts */
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::after {
    position: absolute !important;
    right: 1.25rem !important;
    top: 50% !important;
    transform: translateY(-50%) !important;
    min-width: 1.10rem !important;
    text-align: center !important;
    color: #047857 !important;
    font-size: 0.95rem !important;
    font-weight: 760 !important;
    line-height: 1 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::after {
    content: "⚠";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::after {
    content: "⚠";
}
/* Hover */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button:hover,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button:hover,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button:hover,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button:hover,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button:hover,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button:hover {
    background: #eef6f2 !important;
    border: none !important;
    box-shadow: none !important;
}
/* Actieve rij */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] {
    background:
        radial-gradient(circle at 0.42rem 50%, #047857 0, #047857 0.20rem, transparent 0.22rem),
        #e4f1ea !important;
    border: none !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    color: #047857 !important;
    font-weight: 760 !important;
}
/* sidebar-active-menu-override-v1 */
/*
   Finale override voor actieve sidebar-knoppen.
   Dit corrigeert specifiek het primary-button gedrag van Streamlit.
*/
/* Eerst oude actieve button-pseudo's uitschakelen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"]::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"]::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"]::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"]::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"]::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"]::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"]::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"]::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"]::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"]::after {
    content: none !important;
    display: none !important;
}
/* Actieve knop exact hetzelfde box-model geven als de normale knoppen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] {
    position: relative !important;
    display: block !important;
    min-height: 2.46rem !important;
    height: 2.46rem !important;
    padding: 0 !important;
    margin: 0.035rem 0 !important;
    border-radius: 0.82rem !important;
    border: none !important;
    box-shadow: none !important;
    outline: none !important;
    overflow: visible !important;
    text-align: left !important;
    background:
        radial-gradient(circle at 0.42rem 50%, #047857 0, #047857 0.20rem, transparent 0.22rem),
        #e4f1ea !important;
}
/* Actieve tekstkolom hard vastzetten */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p {
    position: absolute !important;
    left: 0 !important;
    right: 0 !important;
    top: 50% !important;
    transform: translateY(-50%) !important;
    margin: 0 !important;
    padding-left: 3.45rem !important;
    padding-right: 2.45rem !important;
    width: 100% !important;
    box-sizing: border-box !important;
    text-align: left !important;
    white-space: nowrap !important;
    color: #047857 !important;
    font-size: 0.98rem !important;
    font-weight: 760 !important;
    line-height: 1 !important;
    letter-spacing: -0.012em !important;
    overflow: visible !important;
}
/* First-letter-effect ook bij actieve knop volledig uitzetten */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::first-letter,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::first-letter {
    color: inherit !important;
    font-size: inherit !important;
    font-weight: inherit !important;
}
/* Actieve symbolen via p::before, niet via button::before */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    position: absolute !important;
    left: 1.25rem !important;
    top: 50% !important;
    transform: translateY(-50%) !important;
    width: 1.45rem !important;
    text-align: center !important;
    color: #047857 !important;
    font-size: 1.22rem !important;
    font-weight: 700 !important;
    line-height: 1 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before {
    content: "⌂";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before {
    content: "◎";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before {
    content: "🚴";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before {
    content: "▥";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    content: "⚙";
}
/* Actieve statussen rechts */
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::after {
    position: absolute !important;
    right: 1.25rem !important;
    top: 50% !important;
    transform: translateY(-50%) !important;
    min-width: 1.10rem !important;
    text-align: center !important;
    color: #047857 !important;
    font-size: 0.95rem !important;
    font-weight: 760 !important;
    line-height: 1 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::after {
    content: "⚠";
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::after {
    content: "⚠";
}
/* sidebar-icon-size-interactive-v1 */
/* Alleen symboolgroottes aanpassen; uitlijning blijft ongemoeid */
/* Normale menu-symbolen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    font-size: 1.9rem !important;
}
/* Actieve menu-symbool */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    font-size: 2.2rem !important;
}
/* Statussymbolen rechts, zoals waarschuwing/vinkje */
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::after {
    font-size: 1.5rem !important;
}
/* sidebar-svg-icons-v1 */
/* SVG-iconen in plaats van Unicode-symbolen */
/* Basis voor alle menu-iconen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    content: "" !important;
    display: block !important;
    height: 1.36rem !important;
    background-color: #334155 !important;
    background-image: none !important;
    background-repeat: no-repeat !important;
    background-position: center !important;
    background-size: contain !important;
    -webkit-mask-repeat: no-repeat !important;
    mask-repeat: no-repeat !important;
    -webkit-mask-position: center !important;
    mask-position: center !important;
    -webkit-mask-size: contain !important;
    mask-size: contain !important;
}
/* Active iconkleur */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    background-color: #047857 !important;
}
/* Per menu-item het SVG-masker */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M3%2010.8%2012%203l9%207.8v9.7a.8.8%200%200%201-.8.8h-5.4v-6.4H9.2v6.4H3.8a.8.8%200%200%201-.8-.8v-9.7Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M3%2010.8%2012%203l9%207.8v9.7a.8.8%200%200%201-.8.8h-5.4v-6.4H9.2v6.4H3.8a.8.8%200%200%201-.8-.8v-9.7Z%22/%3E%20%3C/svg%3E") !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M12%202a10%2010%200%201%200%200%2020%2010%2010%200%200%200%200-20Zm0%202.3a7.7%207.7%200%201%201%200%2015.4%207.7%207.7%200%200%201%200-15.4Zm0%203.1a4.6%204.6%200%201%200%200%209.2%204.6%204.6%200%200%200%200-9.2Zm0%203.1a1.5%201.5%200%201%201%200%203%201.5%201.5%200%200%201%200-3Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M12%202a10%2010%200%201%200%200%2020%2010%2010%200%200%200%200-20Zm0%202.3a7.7%207.7%200%201%201%200%2015.4%207.7%207.7%200%200%201%200-15.4Zm0%203.1a4.6%204.6%200%201%200%200%209.2%204.6%204.6%200%200%200%200-9.2Zm0%203.1a1.5%201.5%200%201%201%200%203%201.5%201.5%200%200%201%200-3Z%22/%3E%20%3C/svg%3E") !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M7.3%2018.5a3.3%203.3%200%201%201%200-6.6%203.3%203.3%200%200%201%200%206.6Zm0-1.8a1.5%201.5%200%201%200%200-3%201.5%201.5%200%200%200%200%203Zm9.4%201.8a3.3%203.3%200%201%201%200-6.6%203.3%203.3%200%200%201%200%206.6Zm0-1.8a1.5%201.5%200%201%200%200-3%201.5%201.5%200%200%200%200%203ZM8.6%2011.1l2.1-4H8.8V5.3h3.6l1.1%202.1h2.8v1.8h-1.9l1.3%202.4h-2L12.4%209%2010.5%2012H8.6Zm3.4%201.1H7.9l2.2-4.1%201.9%204.1Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M7.3%2018.5a3.3%203.3%200%201%201%200-6.6%203.3%203.3%200%200%201%200%206.6Zm0-1.8a1.5%201.5%200%201%200%200-3%201.5%201.5%200%200%200%200%203Zm9.4%201.8a3.3%203.3%200%201%201%200-6.6%203.3%203.3%200%200%201%200%206.6Zm0-1.8a1.5%201.5%200%201%200%200-3%201.5%201.5%200%200%200%200%203ZM8.6%2011.1l2.1-4H8.8V5.3h3.6l1.1%202.1h2.8v1.8h-1.9l1.3%202.4h-2L12.4%209%2010.5%2012H8.6Zm3.4%201.1H7.9l2.2-4.1%201.9%204.1Z%22/%3E%20%3C/svg%3E") !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M8.2%203.5h2L9.5%208h4.2l.7-4.5h2L15.7%208h3.2v2h-3.5l-.6%204h3.1v2h-3.4l-.7%204.5h-2l.7-4.5H8.3l-.7%204.5h-2l.7-4.5H3.1v-2h3.5l.6-4H4.1V8h3.4l.7-4.5Zm1%206.5-.6%204h4.2l.6-4H9.2Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M8.2%203.5h2L9.5%208h4.2l.7-4.5h2L15.7%208h3.2v2h-3.5l-.6%204h3.1v2h-3.4l-.7%204.5h-2l.7-4.5H8.3l-.7%204.5h-2l.7-4.5H3.1v-2h3.5l.6-4H4.1V8h3.4l.7-4.5Zm1%206.5-.6%204h4.2l.6-4H9.2Z%22/%3E%20%3C/svg%3E") !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M21.1%206.4a5.7%205.7%200%200%201-7.2%207.2l-6.6%206.6a2.4%202.4%200%200%201-3.4-3.4l6.6-6.6a5.7%205.7%200%200%201%207.2-7.2l-3.4%203.4%203.4%203.4%203.4-3.4ZM5.6%2018.9a.7.7%200%201%200%200-1.4.7.7%200%200%200%200%201.4Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M21.1%206.4a5.7%205.7%200%200%201-7.2%207.2l-6.6%206.6a2.4%202.4%200%200%201-3.4-3.4l6.6-6.6a5.7%205.7%200%200%201%207.2-7.2l-3.4%203.4%203.4%203.4%203.4-3.4ZM5.6%2018.9a.7.7%200%201%200%200-1.4.7.7%200%200%200%200%201.4Z%22/%3E%20%3C/svg%3E") !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M12%204a8%208%200%200%201%207.3%204.7l1.1-2.4%201.8.8-2.4%205.2-5.2-2.4.8-1.8%202.1%201A6%206%200%200%200%206%2012H4a8%208%200%200%201%208-8Zm-7.8%207.7%205.2%202.4-.8%201.8-2.1-1A6%206%200%200%200%2018%2012h2a8%208%200%200%201-15.3%203.3l-1.1%202.4-1.8-.8%202.4-5.2Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M12%204a8%208%200%200%201%207.3%204.7l1.1-2.4%201.8.8-2.4%205.2-5.2-2.4.8-1.8%202.1%201A6%206%200%200%200%206%2012H4a8%208%200%200%201%208-8Zm-7.8%207.7%205.2%202.4-.8%201.8-2.1-1A6%206%200%200%200%2018%2012h2a8%208%200%200%201-15.3%203.3l-1.1%202.4-1.8-.8%202.4-5.2Z%22/%3E%20%3C/svg%3E") !important;
}
/* Statussymbolen ook als SVG, dus geen Unicode-waarschuwing meer */
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::after {
    content: "" !important;
    display: block !important;
    width: 1.02rem !important;
    height: 1.02rem !important;
    background-color: #047857 !important;
    -webkit-mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M12%203%2022%2020H2L12%203Zm-1%206v5h2V9h-2Zm0%207v2h2v-2h-2Z%22/%3E%20%3C/svg%3E") !important;
    mask-image: url("data:image/svg+xml,%3Csvg%20xmlns=%22http://www.w3.org/2000/svg%22%20viewBox=%220%200%2024%2024%22%3E%20%3Cpath%20fill=%22black%22%20d=%22M12%203%2022%2020H2L12%203Zm-1%206v5h2V9h-2Zm0%207v2h2v-2h-2Z%22/%3E%20%3C/svg%3E") !important;
    -webkit-mask-repeat: no-repeat !important;
    mask-repeat: no-repeat !important;
    -webkit-mask-position: center !important;
    mask-position: center !important;
    -webkit-mask-size: contain !important;
    mask-size: contain !important;
}
/* sidebar-svg-icon-size-only-v1 */
/* Alleen SVG-iconen groter/kleiner; tekst blijft exact ongemoeid */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    width: 1.52rem !important;
    height: 1.52rem !important;
    font-size: 0 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    width: 1.52rem !important;
    height: 1.52rem !important;
    font-size: 0 !important;
}
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::after,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::after {
    width: 1.14rem !important;
    height: 1.14rem !important;
    font-size: 0 !important;
}
/* sidebar-menu-horizontal-position-v1 */
/* Alleen horizontale positie van symbolen en tekst aanpassen */
/* Normale symbolen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before {
    left: 0.8rem !important;
}
/* Normale tekst */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p {
    padding-left: 3rem !important;
}
/* Actieve symbolen */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {
    left: 0.8rem !important;
}
/* Actieve tekst */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p,
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p {
    padding-left: 3rem !important;
}
/* Actieve groene bolletje */
section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"],
section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] {
    background:
        radial-gradient(circle at 0.2rem 50%, #047857 0, #047857 0.20rem, transparent 0.22rem),
        #e4f1ea !important;
}
</style>
        """
    )
    render_dashboard_attention_sidebar(dashboard_attention)
    render_safe_html('<style>\n/* sidebar-landing-kleuren-v2 */\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"]:hover {\n    background: linear-gradient(180deg, #0057ff 0%, #00d4ff 52%, #00ffb3 100%) left center / 4px 78% no-repeat transparent !important;\n    border: none !important;\n    box-shadow: none !important;\n    filter: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"]:hover {\n    background-color: #e7f5fb !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p {\n    color: #111827 !important;\n    font-weight: 540 !important;\n    text-shadow: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p {\n    color: #0074b8 !important;\n    font-weight: 760 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button p::before, section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] p::before {\n    background-color: #0074b8 !important;\n}\n\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"]:hover {\n    background: linear-gradient(180deg, #00b341 0%, #aaff00 52%, #fff200 100%) left center / 4px 78% no-repeat transparent !important;\n    border: none !important;\n    box-shadow: none !important;\n    filter: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"]:hover {\n    background-color: #f0f7df !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p {\n    color: #111827 !important;\n    font-weight: 540 !important;\n    text-shadow: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p {\n    color: #51820b !important;\n    font-weight: 760 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button p::before, section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] p::before {\n    background-color: #51820b !important;\n}\n\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"]:hover {\n    background: linear-gradient(180deg, #ff006a 0%, #ff4d00 52%, #ffd000 100%) left center / 4px 78% no-repeat transparent !important;\n    border: none !important;\n    box-shadow: none !important;\n    filter: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"]:hover {\n    background-color: #fff1e8 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p {\n    color: #111827 !important;\n    font-weight: 540 !important;\n    text-shadow: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p {\n    color: #c2410c !important;\n    font-weight: 760 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button p::before, section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] p::before {\n    background-color: #c2410c !important;\n}\n\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"]:hover {\n    background: linear-gradient(180deg, #7c3aed 0%, #ec4899 52%, #facc15 100%) left center / 4px 78% no-repeat transparent !important;\n    border: none !important;\n    box-shadow: none !important;\n    filter: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"]:hover {\n    background-color: #f6edfc !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p {\n    color: #111827 !important;\n    font-weight: 540 !important;\n    text-shadow: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p {\n    color: #9333b5 !important;\n    font-weight: 760 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button p::before, section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] p::before {\n    background-color: #9333b5 !important;\n}\n\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"]:hover {\n    background: linear-gradient(180deg, #0f172a 0%, #2563eb 52%, #22c55e 100%) left center / 4px 78% no-repeat transparent !important;\n    border: none !important;\n    box-shadow: none !important;\n    filter: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"]:hover {\n    background-color: #eaf2fe !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p {\n    color: #111827 !important;\n    font-weight: 540 !important;\n    text-shadow: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p {\n    color: #2563eb !important;\n    font-weight: 760 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button p::before, section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] p::before {\n    background-color: #2563eb !important;\n}\n\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"]:hover {\n    background: linear-gradient(180deg, #111827 0%, #2563eb 52%, #06b6d4 100%) left center / 4px 78% no-repeat transparent !important;\n    border: none !important;\n    box-shadow: none !important;\n    filter: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button:hover, section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"], section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"]:hover {\n    background-color: #e8f6f9 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p {\n    color: #111827 !important;\n    font-weight: 540 !important;\n    text-shadow: none !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"] p {\n    color: #087f99 !important;\n    font-weight: 760 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button p::before, section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"] p::before {\n    background-color: #087f99 !important;\n}\n\n\n/* sidebar-compact-v3 */\n\nsection[data-testid="stSidebar"][data-testid="stSidebar"] [data-testid="stVerticalBlock"] {\n    gap: 0.20rem !important;\n}\nsection[data-testid="stSidebar"] .sidebar-brand-home-link {\n    margin-bottom: 0.35rem !important;\n}\nsection[data-testid="stSidebar"] .sidebar-brand-home-title,\nsection[data-testid="stSidebar"] .sidebar-brand-home-link:hover .sidebar-brand-home-title {\n    color: #ffe600 !important;\n    -webkit-text-stroke: 0.45px #665800;\n    text-shadow: 0 1px 2px rgba(15,23,42,0.28) !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] {\n    margin-top: 0 !important;\n    margin-bottom: 0 !important;\n}\nsection[data-testid="stSidebar"] .rb-sidebar-section-heading {\n    color: #334155 !important;\n    font-size: 0.86rem !important;\n    font-weight: 720 !important;\n    line-height: 1.15 !important;\n    margin: 0.55rem 0 0.12rem 0 !important;\n    padding: 0 !important;\n}\nsection[data-testid="stSidebar"][data-testid="stSidebar"] details {\n    margin: 0 !important;\n}\nsection[data-testid="stSidebar"][data-testid="stSidebar"] details summary {\n    min-height: 2rem !important;\n    padding: 0.30rem 0.65rem !important;\n    box-sizing: border-box !important;\n}\nsection[data-testid="stSidebar"][data-testid="stSidebar"] hr {\n    margin: 0.25rem 0 !important;\n}\n\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_overzicht"] div.stButton > button[kind="primary"] {\n    height: 2.12rem !important;\n    min-height: 2.12rem !important;\n    margin: 0 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_goal"] div.stButton > button[kind="primary"] {\n    height: 2.12rem !important;\n    min-height: 2.12rem !important;\n    margin: 0 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_ritten"] div.stButton > button[kind="primary"] {\n    height: 2.12rem !important;\n    min-height: 2.12rem !important;\n    margin: 0 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_eddington"] div.stButton > button[kind="primary"] {\n    height: 2.12rem !important;\n    min-height: 2.12rem !important;\n    margin: 0 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_onderhoud"] div.stButton > button[kind="primary"] {\n    height: 2.12rem !important;\n    min-height: 2.12rem !important;\n    margin: 0 !important;\n}\nsection[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button, section[data-testid="stSidebar"] [class*="st-key-sidebar_refresh_data"] div.stButton > button[kind="primary"] {\n    height: 2.12rem !important;\n    min-height: 2.12rem !important;\n    margin: 0 !important;\n}\n</style>')
    # sidebar-brand-home-html-render-robust-v1
    render_safe_html(
        """<a class="sidebar-brand-home-link" href="?landing=1" target="_self" aria-label="Terug naar landing page">
<span class="sidebar-brand-home-icon" aria-hidden="true">
<svg viewBox="0 0 64 64" fill="none">
<circle cx="18" cy="44" r="10"></circle>
<circle cx="48" cy="44" r="10"></circle>
<path d="M18 44L28 26L38 44H18Z"></path>
<path d="M28 26H40L48 44"></path>
<path d="M28 26L24 18H18"></path>
<path d="M40 26L44 18H50"></path>
</svg>
</span>
<span class="sidebar-brand-home-text">
<span class="sidebar-brand-home-title">Ribbedebie</span>
<span class="sidebar-brand-home-subtitle">Onderhoud met overzicht</span>
</span>
</a>"""
    )
    with st.container(key="sidebar_nav_overview"):
        if st.button(
            "Dashboard",
            use_container_width=True,
            key="sidebar_overzicht",
            type=("primary" if st.session_state.dashboard_page == "Overzicht" else "secondary"),
        ):
            st.session_state.dashboard_page = "Overzicht"
            clear_overview_filter_state()
            st.query_params.clear()
            st.rerun()
    with st.container(key="sidebar_nav_goal"):
        if st.button(
            "Jaardoel",
            use_container_width=True,
            key="sidebar_goal",
            type=("primary" if st.session_state.dashboard_page == "10.000 km" else "secondary"),
        ):
            st.session_state.dashboard_page = "10.000 km"
            st.session_state.animate_goal_gauge = True
            st.query_params.clear()
            st.rerun()
    with st.container(key="sidebar_nav_rides"):
        if st.button(
            "Ritten",
            use_container_width=True,
            key="sidebar_ritten",
            type=("primary" if st.session_state.dashboard_page == "Ritten" else "secondary"),
        ):
            st.session_state.dashboard_page = "Ritten"
            st.query_params.clear()
            st.rerun()
    with st.container(key="sidebar_nav_eddington"):
        if st.button(
            "Eddington getal",
            use_container_width=True,
            key="sidebar_eddington",
            type=("primary" if st.session_state.dashboard_page == "Eddington" else "secondary"),
        ):
            st.session_state.dashboard_page = "Eddington"
            st.query_params.clear()
            st.rerun()
    with st.container(key="sidebar_nav_maintenance"):
        if st.button(
            "Smeer 'm",
            use_container_width=True,
            key="sidebar_onderhoud",
            type=("primary" if st.session_state.dashboard_page == "Onderhoud" else "secondary"),
        ):
            st.session_state.dashboard_page = "Onderhoud"
            st.query_params.clear()
            st.rerun()
    with st.container(key="sidebar_refresh_data"):
        render_refresh_button(
            button_label="Data bijwerken",
            button_key="sidebar_refresh_data_button",
        )
    render_safe_html('<div class="rb-sidebar-section-heading">Filters</div>')
    available_years = (
        sorted(
            [int(y) for y in rides["year"].dropna().unique()],
            reverse=True,
        )
        if "year" in rides.columns
        else []
    )
    available_sports = (
        sorted(
            [
                str(s)
                for s in rides["sport"].dropna().unique()
                if normalize_text(s) not in EXCLUDED_SPORTS
            ]
        )
        if "sport" in rides.columns
        else []
    )
    selected_years = checkbox_selector(
        "Jaar",
        available_years,
        "overview_year_v2",
        default_open=False,
        default_checked=False,
    )
    selected_sports = checkbox_selector(
        "Sport",
        available_sports,
        "overview_sport_v2",
        default_open=False,
        default_checked=False,
    )
    if "sub_sport" in rides.columns:
        sub_sport_source = rides.copy()
        if selected_sports and "sport" in sub_sport_source.columns:
            sub_sport_source = sub_sport_source[
                sub_sport_source["sport"].astype(str).isin(selected_sports)
            ]
        available_sub_sports = sorted(
            [
                str(s)
                for s in sub_sport_source["sub_sport"].dropna().unique()
                if normalize_text(s) not in EXCLUDED_SUBSPORTS
            ]
        )
    else:
        available_sub_sports = []
    selected_sub_sports = checkbox_selector(
        "Sub-sport",
        available_sub_sports,
        "overview_subsport_v2",
        default_open=False,
        default_checked=False,
    )
    available_devices = (
        sorted(
            [
                str(d)
                for d in rides["device_label"].dropna().unique()
                if str(d).strip()
            ]
        )
        if "device_label" in rides.columns
        else []
    )
    selected_devices = checkbox_selector(
        "Device",
        available_devices,
        "overview_device_v2",
        default_open=False,
        default_checked=False,
    )
    available_bikes = (
        sorted(
            [
                str(b)
                for b in rides["fiets"].dropna().unique()
                if str(b).strip()
            ]
        )
        if "fiets" in rides.columns
        else []
    )
    selected_bikes = checkbox_selector(
        "Fiets",
        available_bikes,
        "overview_bike_v2",
        default_open=False,
        default_checked=False,
)
    render_safe_html('<div class="rb-sidebar-section-heading">Extra</div>')
    show_only_power = st.checkbox(
        "Alleen powerdata",
        value=False,
    )
    show_only_hr = st.checkbox(
        "Alleen hartslagdata",
        value=False,
    )
    include_other_activities_in_totals = st.checkbox(
        "Incl. andere activiteiten in afstand/tijd",
        value=False,
        help=(
            "Uit: afstand en tijd tellen alleen cycling/road mee. "
            "Aan: alle geselecteerde activiteiten tellen mee."
        ),
    )
    if include_other_activities_in_totals:
        st.caption("Afstand/tijd: alle geselecteerde activiteiten")
    else:
        st.caption("Afstand/tijd: alleen cycling/road")
def apply_ride_filters(df):
    out = df.copy()
    if selected_years and "year" in out.columns:
        out = out[out["year"].isin(selected_years)]
    if selected_sports and "sport" in out.columns:
        out = out[out["sport"].astype(str).isin(selected_sports)]
    if selected_sub_sports and "sub_sport" in out.columns:
        out = out[out["sub_sport"].astype(str).isin(selected_sub_sports)]
    if selected_devices and "device_label" in out.columns:
        out = out[out["device_label"].astype(str).isin(selected_devices)]
    if selected_bikes and "fiets" in out.columns:
        out = out[out["fiets"].astype(str).isin(selected_bikes)]
    if show_only_power and "has_power" in out.columns:
        out = out[out["has_power"] == 1]
    if show_only_hr and "has_heart_rate" in out.columns:
        out = out[out["has_heart_rate"] == 1]
    return out
def apply_summary_filters(df):
    out = df.copy()
    if selected_years:
        if "year" in out.columns:
            out = out[out["year"].isin(selected_years)]
        elif "iso_year" in out.columns:
            out = out[out["iso_year"].isin(selected_years)]
    if selected_sports and "sport" in out.columns:
        out = out[out["sport"].astype(str).isin(selected_sports)]
    if selected_sub_sports and "sub_sport" in out.columns:
        out = out[out["sub_sport"].astype(str).isin(selected_sub_sports)]
    return out
def get_selected_period_values():
    return st.session_state.get("selected_period_values", [])
def update_selected_period_values_from_event(event):
    if not event:
        return False
    points = event.get("selection", {}).get("points", [])
    selected_values = []
    for point in points:
        if "x" in point:
            selected_values.append(point["x"])
    if not selected_values:
        return False
    old_values = st.session_state.get("selected_period_values", [])
    if selected_values != old_values:
        st.session_state.selected_period_values = selected_values
        return True
    return False
def get_selected_xaxis_range(period_col):
    selected_values = get_selected_period_values()
    if not selected_values:
        return None
    period_view = st.session_state.get("period_view", "Jaar")
    if period_view == "Jaar" and period_col == "year":
        selected_years = []
        for value in selected_values:
            try:
                selected_years.append(int(float(value)))
            except (TypeError, ValueError):
                pass
        if selected_years:
            min_year = min(selected_years)
            max_year = max(selected_years)
            return [min_year - 0.6, max_year + 0.6]
    selected_dates = pd.to_datetime(selected_values, errors="coerce")
    selected_dates = selected_dates.dropna()
    if selected_dates.empty:
        return None
    min_date = selected_dates.min()
    max_date = selected_dates.max()
    if period_view == "Maand" and period_col == "month_start":
        start = min_date.to_period("M").start_time
        end = max_date.to_period("M").end_time
        return [start, end]
    if period_view == "Week" and period_col == "week_start":
        start = min_date.to_period("W").start_time
        end = max_date.to_period("W").end_time
        return [start, end]
    if period_view == "Dag" and period_col == "day_start":
        start = min_date.normalize()
        end = max_date.normalize() + pd.Timedelta(days=1)
        return [start, end]
    return None
def get_current_period_filtered_rides(df):
    if st.session_state.dashboard_page != "Overzicht":
        return df.copy()
    if "start_time" not in df.columns:
        return df.copy()
    out = df.dropna(subset=["start_time"]).copy()
    if out.empty:
        return out
    selected_values = get_selected_period_values()
    if not selected_values:
        return out
    period_view = st.session_state.get("period_view", "Jaar")
    if period_view == "Jaar":
        selected_years_from_chart = []
        for value in selected_values:
            try:
                selected_years_from_chart.append(int(float(value)))
            except (TypeError, ValueError):
                pass
        if selected_years_from_chart:
            return out[out["start_time"].dt.year.isin(selected_years_from_chart)].copy()
    if period_view == "Maand":
        selected_months = pd.to_datetime(selected_values, errors="coerce")
        selected_months = selected_months.dropna().to_period("M").unique()
        if len(selected_months) > 0:
            return out[out["start_time"].dt.to_period("M").isin(selected_months)].copy()
    if period_view == "Week":
        selected_weeks = pd.to_datetime(selected_values, errors="coerce")
        selected_weeks = selected_weeks.dropna().to_period("W").unique()
        if len(selected_weeks) > 0:
            return out[out["start_time"].dt.to_period("W").isin(selected_weeks)].copy()
    if period_view == "Dag":
        selected_days = pd.to_datetime(selected_values, errors="coerce")
        selected_days = selected_days.dropna().normalize().unique()
        if len(selected_days) > 0:
            return out[out["start_time"].dt.normalize().isin(selected_days)].copy()
    return out
rides_f = apply_ride_filters(rides)
weekly_f = apply_summary_filters(weekly)
monthly_f = apply_summary_filters(monthly)
yearly_f = apply_summary_filters(yearly)
rides_totals_f = filter_for_distance_and_time_totals(
    rides_f,
    include_other_activities_in_totals,
)
rides_display_f = get_current_period_filtered_rides(rides_f)
rides_display_totals_f = get_current_period_filtered_rides(rides_totals_f)
weekly_totals_f = filter_for_distance_and_time_totals(
    weekly_f,
    include_other_activities_in_totals,
)
monthly_totals_f = filter_for_distance_and_time_totals(
    monthly_f,
    include_other_activities_in_totals,
)
yearly_totals_f = filter_for_distance_and_time_totals(
    yearly_f,
    include_other_activities_in_totals,
)
dashboard_page = st.session_state.dashboard_page
app_startup_perf_mark("voor pagina-dispatch")
if dashboard_page == "10.000 km":
    goal_year_for_metrics = pd.Timestamp.today().year
    goal_metrics_data = build_goal_progress_data(
        rides,
        goal_year=goal_year_for_metrics,
        annual_goal_km=ANNUAL_GOAL_KM,
    )
    gm0, gm1, gm2, gm3 = st.columns(4)
    gm0.metric(
        "Deze maand",
        f"{format_number_nl(goal_metrics_data['current_month_actual'])} km",
    )
    with gm1:
        colored_metric(
            "Voor/achter deze maand",
            f"{format_signed_number_nl(goal_metrics_data['current_month_delta'])} km",
            goal_metrics_data["current_month_delta"],
        )
    gm2.metric(
        "Gefietst",
        f"{format_number_nl(goal_metrics_data['actual_to_date'])} km",
    )
    gm3.metric(
        "Nog te gaan",
        f"{format_number_nl(goal_metrics_data['remaining_km'])} km",
    )
if dashboard_page == "Overzicht":
    # overview-period-header-v4
    with st.container(key="overview_period_header"):
        try:
            period_label, period1, period2, period3, period4 = st.columns(
                [2.4, 1, 1.4, 1.1, 1], gap="small", vertical_alignment="center"
            )
        except TypeError:
            period_label, period1, period2, period3, period4 = st.columns(
                [2.4, 1, 1.4, 1.1, 1], gap="small"
            )
        with period_label:
            render_safe_html("""<style>
            .st-key-overview_period_header {
                --rb-period-font: clamp(1.15rem, 1.6vw, 1.65rem);
            }
            .st-key-overview_period_header [data-testid="stHorizontalBlock"] {
                display:flex !important; flex-wrap:wrap !important;
                align-items:center !important; justify-content:flex-start !important;
                gap:.65rem !important;
            }
            .st-key-overview_period_header [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                flex:0 0 auto !important; width:auto !important;
                min-width:0 !important; max-width:100% !important;
            }
            .st-key-overview_period_header .rb-period-title {
                font-size:var(--rb-period-font); font-weight:800;
                line-height:1.25; color:#0f172a; white-space:nowrap; margin:0;
                padding:0;
            }
            .st-key-overview_period_header [data-testid="stButton"] {
                width:auto !important;
            }
            .st-key-overview_period_header.st-key-overview_period_header button[kind="primary"],
            .st-key-overview_period_header.st-key-overview_period_header button[kind="secondary"] {
                width:max-content !important; min-width:0 !important;
                min-height:0 !important; height:auto !important;
                padding:0 .06rem !important; margin:0 !important;
                background:transparent !important; background-image:none !important;
                border:0 !important; border-radius:0 !important; box-shadow:none !important;
                color:#64748b !important; cursor:pointer;
            }
            .st-key-overview_period_header.st-key-overview_period_header button[kind="primary"] p,
            .st-key-overview_period_header.st-key-overview_period_header button[kind="secondary"] p {
                font-size:var(--rb-period-font) !important; line-height:1.25 !important;
                font-weight:400 !important; color:#64748b !important;
                white-space:nowrap !important; margin:0 !important;
            }
            .st-key-overview_period_header.st-key-overview_period_header button[kind="primary"] p {
                color:#0f172a !important; font-weight:800 !important;
            }
            .st-key-overview_period_header.st-key-overview_period_header button[kind="secondary"]:hover p {
                color:#334155 !important;
            }
            .st-key-overview_period_header.st-key-overview_period_header button:focus-visible {
                outline:2px solid #0891b2 !important; outline-offset:3px !important;
            }
            </style><div class="rb-period-title">De cijfers per</div>""")
        for period_col_ui, label, key in (
            (period1, "Jaar", "period_jaar"),
            (period2, "Maand", "period_maand"),
            (period3, "Week", "period_week"),
            (period4, "Dag", "period_dag"),
        ):
            with period_col_ui:
                period_tile(label, key, selected=st.session_state.period_view == label)
    # overview-metrics-speed-v1
    col1, col2, col3, col4, col5 = st.columns(5)
    total_distance = (
        rides_display_totals_f["distance_km"].sum()
        if "distance_km" in rides_display_totals_f.columns
        else 0
    )
    total_moving_hours = (
        rides_display_totals_f["moving_time_hours"].sum()
        if "moving_time_hours" in rides_display_totals_f.columns
        else 0
    )
    total_ascent = (
        pd.to_numeric(rides_display_totals_f["total_ascent_m"], errors="coerce").sum(min_count=1)
        if "total_ascent_m" in rides_display_totals_f.columns
        else float("nan")
    )
    total_kj = (
        rides_display_f["total_work_kj"].sum()
        if "total_work_kj" in rides_display_f.columns
        else 0
    )
    total_activities = len(rides_display_f)
    inject_overview_style_v2()
    with col1:
        render_overview_metric("Afstand", f"{format_number_nl(total_distance)} km", "#2563eb", "distance")
    with col2:
        render_overview_metric("Moving time", overview_duration_text(total_moving_hours), "#0891b2", "time", f"{format_number_nl(total_moving_hours)} uur")
    with col3:
        render_overview_metric("Hoogtemeters", overview_ascent_text(total_ascent), "#16a34a", "ascent")
    with col4:
        render_overview_metric("Energie (kJ)", format_number_nl(total_kj), "#ea580c", "energy")
    with col5:
        render_overview_metric("Activiteiten", format_number_nl(total_activities), "#9333ea", "activities")
    if include_other_activities_in_totals:
        render_safe_html('<div class="rb-ov-caption">Afstand, tijd en hoogtemeters: alle geselecteerde activiteiten.</div>')
    else:
        render_safe_html('<div class="rb-ov-caption">Afstand, tijd en hoogtemeters: alleen cycling/road.</div>')
if dashboard_page == "Overzicht":
    if get_selected_period_values():
        if st.button("Selectie wissen", key="clear_period_selection"):
            st.session_state.selected_period_values = []
            st.session_state.chart_reset_token += 1
            st.rerun()
    period_view = st.session_state.period_view
    show_yearly = period_view == "Jaar"
    show_monthly = period_view == "Maand"
    show_weekly = period_view == "Week"
    show_day = period_view == "Dag"
    if show_yearly:
        if not yearly_f.empty:
            yearly_plot = aggregate_for_period_chart(
                yearly_f,
                "year",
            ).sort_values("year")
            yearly_totals_plot = aggregate_for_period_chart(
                yearly_totals_f,
                "year",
            ).sort_values("year")
            yearly_plot = merge_metric_and_total_plot(
                yearly_plot,
                yearly_totals_plot,
                "year",
            )
            render_overview_charts(
                yearly_plot,
                "year",
                "jaar",
                "year",
                speed_rides=rides_totals_f,
            )
        else:
            st.info("Geen jaardata voor deze filters.")
    if show_monthly:
        if not monthly_f.empty:
            if "month_start" in monthly_f.columns:
                monthly_plot = aggregate_for_period_chart(
                    monthly_f,
                    "month_start",
                ).sort_values("month_start")
            else:
                monthly_plot = monthly_f.copy()
            if "month_start" in monthly_totals_f.columns:
                monthly_totals_plot = aggregate_for_period_chart(
                    monthly_totals_f,
                    "month_start",
                ).sort_values("month_start")
            else:
                monthly_totals_plot = monthly_totals_f.copy()
            monthly_plot = merge_metric_and_total_plot(
                monthly_plot,
                monthly_totals_plot,
                "month_start",
            )
            render_overview_charts(
                monthly_plot,
                "month_start",
                "maand",
                "month",
                speed_rides=rides_totals_f,
            )
        else:
            st.info("Geen maanddata voor deze filters.")
    if show_weekly:
        if not weekly_f.empty:
            if "week_start" in weekly_f.columns:
                weekly_plot = aggregate_for_period_chart(
                    weekly_f,
                    "week_start",
                ).sort_values("week_start")
            else:
                weekly_plot = weekly_f.copy()
            if "week_start" in weekly_totals_f.columns:
                weekly_totals_plot = aggregate_for_period_chart(
                    weekly_totals_f,
                    "week_start",
                ).sort_values("week_start")
            else:
                weekly_totals_plot = weekly_totals_f.copy()
            weekly_plot = merge_metric_and_total_plot(
                weekly_plot,
                weekly_totals_plot,
                "week_start",
            )
            render_overview_charts(
                weekly_plot,
                "week_start",
                "week",
                "week",
                speed_rides=rides_totals_f,
            )
        else:
            st.info("Geen weekdata voor deze filters.")
    if show_day:
        day_plot = aggregate_for_day_chart(rides_f)
        day_totals_plot = aggregate_for_day_chart(rides_totals_f)
        if not day_plot.empty:
            day_plot = merge_metric_and_total_plot(
                day_plot,
                day_totals_plot,
                "day_start",
            )
            render_overview_charts(
                day_plot,
                "day_start",
                "dag",
                "day",
                speed_rides=rides_totals_f,
            )
        else:
            st.info("Geen dagdata voor deze filters.")
if dashboard_page == "10.000 km":
    goal_year = pd.Timestamp.today().year
    goal_data = build_goal_progress_data(
        rides,
        goal_year=goal_year,
        annual_goal_km=ANNUAL_GOAL_KM,
    )
    monthly_goal_df = goal_data["monthly_df"].copy()
    def make_goal_gauge(value):
        fig = go.Figure(
            go.Indicator(
                mode="gauge",
                value=value,
                title={"text": ""},
                gauge={
                    "axis": {"range": [0, goal_data["annual_goal_km"]]},
                    "bar": {
                        "thickness": 0.28,
                    },
                    "steps": [
                        {
                            "range": [
                                0,
                                goal_data["target_through_prev_month"],
                            ],
                            "color": "#dcfce7",
                        },
                        {
                            "range": [
                                goal_data["target_through_prev_month"],
                                goal_data["target_through_current_month"],
                            ],
                            "color": "#93c5fd",
                        },
                        {
                            "range": [
                                goal_data["target_through_current_month"],
                                goal_data["annual_goal_km"],
                            ],
                            "color": "#f2f2f2",
                        },
                    ],
                    "threshold": {
                        "line": {"color": "red", "width": 5},
                        "thickness": 0.9,
                        "value": goal_data["expected_to_date"],
                    },
                },
            )
        )
        fig.add_annotation(
            x=0.5,
            y=0.12,
            text=f"{format_signed_number_nl(goal_data['delta_vs_schedule'])} km",
            showarrow=False,
            font={
                "size": 36,
                "color": delta_color(goal_data["delta_vs_schedule"]),
            },
        )
        fig.add_trace(
            go.Scatter(
                x=[0.97],
                y=[0.05],
                mode="markers+text",
                text=["ⓘ"],
                textposition="middle center",
                marker={
                    "size": 28,
                    "color": "rgba(255,255,255,0.01)",
                    "line": {
                        "color": "rgba(17,24,39,0.25)",
                        "width": 1,
                    },
                },
                textfont={
                    "size": 20,
                    "color": "#475569",
                },
                hovertemplate=(
                    "Groen = doel t/m vorige maand<br>"
                    "Blauw = doel huidige maand<br>"
                    "Rode markering = doel t/m vandaag"
                    "<extra></extra>"
                ),
                showlegend=False,
            )
        )
        fig.update_layout(
            height=520,
            margin=dict(l=20, r=20, t=0, b=0),
            paper_bgcolor="rgba(255,255,255,0)",
            plot_bgcolor="rgba(255,255,255,0)",
            font=dict(color="#1f2937"),
            xaxis={
                "visible": False,
                "range": [0, 1],
                "fixedrange": True,
            },
            yaxis={
                "visible": False,
                "range": [0, 1],
                "fixedrange": True,
            },
            hoverlabel={
                "bgcolor": "rgba(255,255,255,0.96)",
                "font": {
                    "size": 14,
                    "color": "#111827",
                },
                "bordercolor": "rgba(17,24,39,0.20)",
            },
        )
        return fig
    gauge_placeholder = st.empty()
    should_animate = st.session_state.get("animate_goal_gauge", False)
    if should_animate:
        target_value = float(goal_data["actual_to_date"])
        steps = 28
        for step in range(steps + 1):
            animated_value = target_value * (step / steps)
            gauge_placeholder.plotly_chart(
                make_goal_gauge(animated_value),
                width="stretch",
                key=f"goal_gauge_chart_anim_{step}",
                config={"displayModeBar": False},
            )
            time.sleep(0.018)
        st.session_state.animate_goal_gauge = False
    else:
        gauge_placeholder.plotly_chart(
            make_goal_gauge(goal_data["actual_to_date"]),
            width="stretch",
            key="goal_gauge_chart",
            config={"displayModeBar": False},
        )
    monthly_goal_df["bar_color"] = monthly_goal_df["delta_vs_target_km"].apply(
        lambda value: "rgba(34, 197, 94, 0.46)"
        if value >= 0
        else "rgba(248, 113, 113, 0.46)"
    )
    fig_month = go.Figure()
    fig_month.add_bar(
        x=monthly_goal_df["month_label"],
        y=monthly_goal_df["actual_km"],
        name="Gefietst",
        text=monthly_goal_df["delta_label"],
        textposition="outside",
        textfont={
            "size": 18,
            "color": "#111827",
        },
        marker={
            "color": monthly_goal_df["bar_color"],
            "line": {
                "color": "rgba(17,24,39,0.42)",
                "width": 1,
            },
        },
        hovertemplate=(
            "<b>%{x}</b><br>"
            "Gefietst: %{y:.0f} km<br>"
            "Voor/achter maanddoel: %{text}"
            "<extra></extra>"
        ),
        showlegend=False,
    )
    fig_month.add_shape(
        type="line",
        xref="paper",
        x0=0,
        x1=1,
        yref="y",
        y0=monthly_goal_df["target_km"].iloc[0],
        y1=monthly_goal_df["target_km"].iloc[0],
        line={
            "color": "#991b1b",
            "width": 3,
        },
    )
    fig_month.add_annotation(
        x=1,
        xref="paper",
        y=monthly_goal_df["target_km"].iloc[0],
        yref="y",
        text="Doel per maand",
        showarrow=False,
        xanchor="right",
        yanchor="bottom",
        font={
            "size": 14,
            "color": "#991b1b",
        },
        bgcolor="rgba(255,255,255,0.60)",
        bordercolor="rgba(153,27,27,0.20)",
        borderwidth=1,
        borderpad=3,
    )
    fig_month.update_layout(
        title={
            "text": f"Afstand per maand in {goal_year}",
            "font": {
                "size": 20,
                "color": "#111827",
            },
        },
        showlegend=False,
        height=380,
        margin=dict(l=30, r=30, t=55, b=35),
        yaxis_title="km",
        uniformtext_minsize=15,
        uniformtext_mode="show",
        paper_bgcolor="rgba(255,255,255,0)",
        plot_bgcolor="rgba(255,255,255,0)",
        font={
            "color": "#111827",
            "size": 15,
        },
        hoverlabel={
            "bgcolor": "rgba(255,255,255,0.96)",
            "font": {
                "size": 14,
                "color": "#111827",
            },
            "bordercolor": "rgba(17,24,39,0.20)",
        },
    )
    fig_month.update_xaxes(
        tickangle=0,
        color="#111827",
        title_font={"color": "#111827", "size": 16},
        tickfont={"color": "#111827", "size": 15},
        showgrid=False,
    )
    fig_month.update_yaxes(
        color="#111827",
        title_font={"color": "#111827", "size": 16},
        tickfont={"color": "#111827", "size": 15},
        gridcolor="rgba(17,24,39,0.16)",
    )
    st.plotly_chart(
        fig_month,
        width="stretch",
        key="goal_monthly_chart",
        config={
            "displayModeBar": False,
            "scrollZoom": False,
            "responsive": True,
        },
    )
if dashboard_page == "Eddington":
    render_safe_html('<div class="dashboard-page-title">Eddington</div>')
    eddington_data = build_eddington_data(rides_f)
    eddington = eddington_data["eddington"]
    eddington_df = eddington_data["eddington_df"]
    em1, em2, em3 = st.columns(3)
    em1.metric("Eddington-score", eddington)
    if not eddington_df.empty:
        rides_at_eddington = eddington_df.loc[
            eddington_df["distance_km"] == eddington,
            "rides_at_least",
        ].sum()
        next_target = eddington + 1
        rides_for_next = eddington_df.loc[
            eddington_df["distance_km"] == next_target,
            "rides_at_least",
        ].sum()
        rides_needed_next = max(next_target - rides_for_next, 0)
        em2.metric(
            f"Ritten ≥ {eddington} km",
            format_number_nl(rides_at_eddington),
        )
        em3.metric(
            f"Nodig voor E{next_target}",
            f"{format_number_nl(rides_needed_next)} ritten",
        )
        fig_eddington = go.Figure()
        fig_eddington.add_trace(
            go.Bar(
                x=eddington_df["distance_km"],
                y=eddington_df["rides_at_least"],
                name="Aantal ritten ≥ afstand",
                marker_color=BAR_BLUE,
                hovertemplate=(
                    "Afstand: %{x} km<br>"
                    "Ritten van minimaal deze afstand: %{y}"
                    "<extra></extra>"
                ),
            )
        )
        max_distance_axis = int(eddington_df["distance_km"].max())
        max_frequency_axis = int(eddington_df["rides_at_least"].max())
        max_y_axis = max_frequency_axis + max(10, int(max_frequency_axis * 0.08))
        fig_eddington.add_trace(
            go.Scatter(
                x=list(range(0, max_distance_axis + 1)),
                y=list(range(0, max_y_axis + 1)),
                mode="lines",
                name="Eddington-grens",
                line={
                    "color": "rgba(220, 38, 38, 0.85)",
                    "width": 3,
                    "dash": "dash",
                },
                hovertemplate="Eddington-grens: %{x}<extra></extra>",
            )
        )
        fig_eddington.add_trace(
            go.Scatter(
                x=[eddington],
                y=[rides_at_eddington],
                mode="markers+text",
                name="Huidige Eddington",
                text=[f"E{eddington}"],
                textposition="top center",
                marker={
                    "size": 18,
                    "color": "#facc15",
                    "line": {
                        "color": "#111827",
                        "width": 2,
                    },
                },
                textfont={
                    "size": 18,
                    "color": "#111827",
                },
                hovertemplate=(
                    "Eddington-score: %{x}<br>"
                    "Ritten ≥ %{x} km: %{y}"
                    "<extra></extra>"
                ),
            )
        )
        fig_eddington.update_layout(
            title={
                "text": "Eddington: ritten per afstandsdrempel",
                "font": {
                    "size": 20,
                    "color": "#111827",
                },
            },
            height=560,
            margin=dict(l=30, r=30, t=60, b=45),
            xaxis_title="Afstandsdrempel (km)",
            yaxis_title="Aantal ritten met minimaal deze afstand",
            paper_bgcolor="rgba(255,255,255,0)",
            plot_bgcolor="rgba(255,255,255,0)",
            font={
                "color": "#111827",
                "size": 15,
            },
            hoverlabel={
                "bgcolor": "rgba(255,255,255,0.96)",
                "font": {
                    "size": 14,
                    "color": "#111827",
                },
                "bordercolor": "rgba(17,24,39,0.20)",
            },
            legend={
                "orientation": "h",
                "yanchor": "bottom",
                "y": 1.02,
                "xanchor": "right",
                "x": 1,
            },
        )
        fig_eddington.update_xaxes(
            color="#111827",
            title_font={"color": "#111827", "size": 16},
            tickfont={"color": "#111827", "size": 14},
            gridcolor="rgba(17,24,39,0.12)",
            range=[0, max_distance_axis],
        )
        fig_eddington.update_yaxes(
            color="#111827",
            title_font={"color": "#111827", "size": 16},
            tickfont={"color": "#111827", "size": 14},
            gridcolor="rgba(17,24,39,0.12)",
            range=[0, max_y_axis],
        )
        st.plotly_chart(
            fig_eddington,
            width="stretch",
            key="eddington_chart",
            config={
                "displayModeBar": True,
                "displaylogo": False,
                "responsive": True,
            },
        )
        hist_source = rides_f[is_road_cycling_df(rides_f)].copy()
        # ==========================================
        # Histogram afstanden (bins van 10 km)
        # ==========================================
        if "distance_km" in hist_source.columns:
            distance_hist_df = hist_source.copy()
            distance_hist_df["distance_km"] = pd.to_numeric(
                distance_hist_df["distance_km"],
                errors="coerce",
            )
            distance_hist_df = distance_hist_df.dropna(subset=["distance_km"]).copy()
            distance_hist_df = distance_hist_df[
                distance_hist_df["distance_km"] > 0
            ].copy()
            if not distance_hist_df.empty:
                distance_hist_df["bin_start"] = (
                    (distance_hist_df["distance_km"] // DISTANCE_HIST_BIN_KM)
                    .astype(int)
                    * DISTANCE_HIST_BIN_KM
                )
                distance_hist = (
                    distance_hist_df.groupby("bin_start")
                    .size()
                    .reset_index(name="frequency")
                    .sort_values("bin_start")
                )
                distance_hist["bin_end"] = (
                    distance_hist["bin_start"] + DISTANCE_HIST_BIN_KM
                )
                distance_hist["bin_label"] = distance_hist.apply(
                    lambda row: (
                        f"{int(row['bin_start'])}–{int(row['bin_end'])} km"
                    ),
                    axis=1,
                )
                fig_distance_hist = go.Figure()
                fig_distance_hist.add_trace(
                    go.Bar(
                        x=distance_hist["bin_label"],
                        y=distance_hist["frequency"],
                        name="Aantal ritten",
                        marker_color=BAR_BLUE,
                        hovertemplate=(
                            "Afstand: %{x}<br>"
                            "Aantal ritten: %{y}"
                            "<extra></extra>"
                        ),
                    )
                )
                fig_distance_hist.update_layout(
                    title={
                        "text": f"Afstanden per {DISTANCE_HIST_BIN_KM} km-bin",
                        "font": {
                            "size": 20,
                            "color": "#111827",
                        },
                    },
                    height=380,
                    margin=dict(l=30, r=30, t=60, b=80),
                    xaxis_title="Afstandsbin",
                    yaxis_title="Frequentie",
                    paper_bgcolor="rgba(255,255,255,0)",
                    plot_bgcolor="rgba(255,255,255,0)",
                    font={
                        "color": "#111827",
                        "size": 15,
                    },
                    hoverlabel={
                        "bgcolor": "rgba(255,255,255,0.96)",
                        "font": {
                            "size": 14,
                            "color": "#111827",
                        },
                        "bordercolor": "rgba(17,24,39,0.20)",
                    },
                    bargap=0.08,
                )
                fig_distance_hist.update_xaxes(
                    color="#111827",
                    title_font={"color": "#111827", "size": 16},
                    tickfont={"color": "#111827", "size": 12},
                    tickangle=-45,
                    showgrid=False,
                )
                fig_distance_hist.update_yaxes(
                    color="#111827",
                    title_font={"color": "#111827", "size": 16},
                    tickfont={"color": "#111827", "size": 14},
                    gridcolor="rgba(17,24,39,0.12)",
                    rangemode="tozero",
                )
                st.plotly_chart(
                    fig_distance_hist,
                    width="stretch",
                    key="distance_frequency_histogram",
                    config={
                        "displayModeBar": True,
                        "displaylogo": False,
                        "responsive": True,
                    },
                )
        # ==========================================
        # Histogram hoogtemeters
        # ==========================================
        if "total_ascent_m" in hist_source.columns:
            ascent_hist_df = hist_source.copy()
            ascent_hist_df["total_ascent_m"] = pd.to_numeric(
                ascent_hist_df["total_ascent_m"],
                errors="coerce",
            )
            ascent_hist_df = ascent_hist_df.dropna(subset=["total_ascent_m"]).copy()
            ascent_hist_df = ascent_hist_df[
                ascent_hist_df["total_ascent_m"] >= 0
            ].copy()
            if not ascent_hist_df.empty:
                ascent_hist_df["bin_start"] = (
                    (ascent_hist_df["total_ascent_m"] // ASCENT_HIST_BIN_M)
                    .astype(int)
                    * ASCENT_HIST_BIN_M
                )
                ascent_hist = (
                    ascent_hist_df.groupby("bin_start")
                    .size()
                    .reset_index(name="frequency")
                    .sort_values("bin_start")
                )
                ascent_hist["bin_end"] = (
                    ascent_hist["bin_start"] + ASCENT_HIST_BIN_M
                )
                ascent_hist["bin_label"] = ascent_hist.apply(
                    lambda row: (
                        f"{int(row['bin_start'])}–{int(row['bin_end'])} m"
                    ),
                    axis=1,
                )
                fig_ascent_hist = go.Figure()
                fig_ascent_hist.add_trace(
                    go.Bar(
                        x=ascent_hist["bin_label"],
                        y=ascent_hist["frequency"],
                        name="Aantal ritten",
                        marker_color="rgba(34, 197, 94, 0.75)",
                        hovertemplate=(
                            "Hoogtemeters: %{x}<br>"
                            "Aantal ritten: %{y}"
                            "<extra></extra>"
                        ),
                    )
                )
                fig_ascent_hist.update_layout(
                    title={
                        "text": f"Hoogtemeters per {ASCENT_HIST_BIN_M} m-bin",
                        "font": {
                            "size": 20,
                            "color": "#111827",
                        },
                    },
                    height=380,
                    margin=dict(l=30, r=30, t=60, b=80),
                    xaxis_title="Hoogtemeter-bin",
                    yaxis_title="Frequentie",
                    paper_bgcolor="rgba(255,255,255,0)",
                    plot_bgcolor="rgba(255,255,255,0)",
                    font={
                        "color": "#111827",
                        "size": 15,
                    },
                    hoverlabel={
                        "bgcolor": "rgba(255,255,255,0.96)",
                        "font": {
                            "size": 14,
                            "color": "#111827",
                        },
                        "bordercolor": "rgba(17,24,39,0.20)",
                    },
                    bargap=0.08,
                )
                fig_ascent_hist.update_xaxes(
                    color="#111827",
                    title_font={"color": "#111827", "size": 16},
                    tickfont={"color": "#111827", "size": 12},
                    tickangle=-45,
                    showgrid=False,
                )
                fig_ascent_hist.update_yaxes(
                    color="#111827",
                    title_font={"color": "#111827", "size": 16},
                    tickfont={"color": "#111827", "size": 14},
                    gridcolor="rgba(17,24,39,0.12)",
                    rangemode="tozero",
                )
                st.plotly_chart(
                    fig_ascent_hist,
                    width="stretch",
                    key="ascent_frequency_histogram",
                    config={
                        "displayModeBar": True,
                        "displaylogo": False,
                        "responsive": True,
                    },
                )
        st.caption(
            "Eddington-score: de hoogste afstand E waarvoor je minimaal E ritten van E kilometer of meer hebt gereden."
        )
    else:
        st.info("Geen geschikte ritdata gevonden om Eddington te berekenen.")
if dashboard_page == "Onderhoud":
    app_startup_perf_mark("voor render_maintenance_page")
    render_maintenance_page()
    app_startup_perf_mark("na render_maintenance_page")
if dashboard_page == "Ritdetail":
    app_startup_perf_mark("voor render_ride_detail_page")
    render_ride_detail_page(rides)
    app_startup_perf_mark("na render_ride_detail_page")
if dashboard_page == "Ritten":
    render_safe_html('<div class="dashboard-page-title">Ritten</div>')
    ride_assignment_save_message = st.session_state.pop(
        "ride_assignment_save_message",
        "",
    )
    ride_assignment_save_warning = st.session_state.pop(
        "ride_assignment_save_warning",
        "",
    )
    ride_assignment_save_log = st.session_state.pop(
        "ride_assignment_save_log",
        "",
    )
    if ride_assignment_save_message:
        st.success(ride_assignment_save_message)
    if ride_assignment_save_warning:
        st.warning(ride_assignment_save_warning)
    if ride_assignment_save_log:
        with st.expander("Onderhoudsupdate-log"):
            st.code(ride_assignment_save_log)
    app_startup_perf_mark("voor render_unassigned_ride_warning")
    render_dashboard_attention_panel("ritten", dashboard_attention["ritten"])
    app_startup_perf_mark("na render_unassigned_ride_warning")
    display_cols = [
    "sport",
    "sub_sport",
    "fiets",
    "garmin_title",
    "distance_km",
    "start_time",
    "file_name",
    "device_label",
    "elapsed_time_min",
    "timer_time_min",
    "moving_time_final_hms",
    "avg_speed_kmh",
    "moving_avg_speed_estimated_kmh",
    "avg_heart_rate",
    "avg_power",
    "normalized_power",
    "intensity_factor",
    "training_stress_score",
    "total_work_kj",
    "total_ascent_m",
    "moving_time_source",
]
    display_cols = [c for c in display_cols if c in rides_f.columns]
    if not rides_f.empty:
        if "start_time" in rides_f.columns:
            rides_table = rides_f.sort_values(
                "start_time",
                ascending=False,
            )[display_cols].copy()
        else:
            rides_table = rides_f[display_cols].copy()
        rides_table = rides_table.rename(
            columns={
                "file_name": "FIT file",
                "start_time": "Start",
                "sport": "Sport",
                "sub_sport": "Sub-sport",
                "fiets": "Fiets",
                "device_label": "Device",
                "distance_km": "Afstand (km)",
                "elapsed_time_min": "Verstreken tijd (min)",
                "timer_time_min": "Tijd (min)",
                "moving_time_final_hms": "Tijd bewogen",
                "avg_speed_kmh": "Gem. snelheid (km/u)",
                "moving_avg_speed_estimated_kmh": "Gem. bewogen snelheid (km/u)",
                "avg_heart_rate": "Gem. HS",
                "avg_power": "Gem. vermogen",
                "normalized_power": "NP",
                "intensity_factor": "IF",
                "training_stress_score": "TSS",
                "total_work_kj": "kJ",
                "total_ascent_m": "Stijging (m)",
                "moving_time_source": "Bron tijd bewogen",
            }
        )
        if "Fiets" not in rides_table.columns:
            rides_table["Fiets"] = ""
        rides_table["Fiets"] = (
            rides_table["Fiets"]
            .fillna("")
            .astype(str)
            .str.strip()
        )
        fiets_options = [""] + ride_assignment_bike_options()
        for existing_fiets in sorted(rides_table["Fiets"].dropna().astype(str).unique()):
            existing_fiets = existing_fiets.strip()
            if existing_fiets and existing_fiets not in fiets_options:
                fiets_options.append(existing_fiets)
        st.caption(
            "Wijzig de kolom Fiets om ritten aan een fiets te koppelen. "
            "Vink Detail aan om de detailpagina met kaart te openen."
        )
        rides_table_original = rides_table.copy(deep=True)
        rides_table_for_editor = rides_table.copy(deep=True)
        if "Detail" not in rides_table_for_editor.columns:
            rides_table_for_editor.insert(0, "Detail", False)
        disabled_columns = [
            col
            for col in rides_table_for_editor.columns
            if col not in {"Fiets", "Detail"}
        ]
        edited_rides_table = st.data_editor(
            rides_table_for_editor,
            width="stretch",
            hide_index=True,
            key="rides_table_editor",
            disabled=disabled_columns,
            num_rows="fixed",
            column_config={
                "Detail": st.column_config.CheckboxColumn(
                    "Detail",
                    help="Vink aan om de ritdetailpagina te openen.",
                    default=False,
                ),
                "Fiets": st.column_config.SelectboxColumn(
                    "Fiets",
                    options=fiets_options,
                    required=False,
                ),
            },
        )
        selected_detail_rows = edited_rides_table[
            edited_rides_table["Detail"].fillna(False).astype(bool)
        ].copy()
        if len(selected_detail_rows) == 1:
            selected_file_name = str(
                selected_detail_rows.iloc[0].get("FIT file", "")
            ).strip()
            if selected_file_name:
                st.session_state.selected_ride_file_name = selected_file_name
                st.session_state.dashboard_page = "Ritdetail"
                st.rerun()
        elif len(selected_detail_rows) > 1:
            st.warning("Vink maximaal één rit tegelijk aan voor ritdetail.")
        with st.expander("Debug fiets-toewijzingen", expanded=False):
            st.write("Editor state:")
            st.json(st.session_state.get("rides_table_editor", {}))
            debug_cols = [
                "FIT file",
                "Fiets",
            ]
            st.write("Origineel:")
            st.dataframe(
                rides_table_original[debug_cols].head(10),
                width="stretch",
                hide_index=True,
            )
            st.write("Editor-resultaat:")
            st.dataframe(
                edited_rides_table[debug_cols].head(10),
                width="stretch",
                hide_index=True,
            )
        save_col, _ = st.columns([1.4, 4])
        with save_col:
            if st.button(
                "💾 Fiets-toewijzingen opslaan",
                key="save_ride_bike_assignments",
                use_container_width=True,
            ):
                try:
                    updated_count, missing_files = save_ride_bike_assignments_from_table(
                        edited_rides_table.drop(columns=["Detail"], errors="ignore"),
                        rides_table_original,
                    )
                    if updated_count:
                        log = run_maintenance_usage_update()
                        st.session_state.ride_assignment_save_message = (
                            f"{updated_count} fiets-toewijzing(en) opgeslagen."
                        )
                        if missing_files:
                            st.session_state.ride_assignment_save_warning = (
                                "Niet gevonden in fiets_rit_toewijzing: "
                                + ", ".join(missing_files[:10])
                            )
                        st.session_state.ride_assignment_save_log = log
                        st.cache_data.clear()
                        st.rerun()
                    else:
                        st.info("Geen gewijzigde fiets-toewijzingen gevonden.")
                except PermissionError:
                    st.error(
                        "Kon het onderhoudsbestand niet opslaan. "
                        "Sluit maintenance_v3_test.xlsx in Excel en probeer opnieuw."
                    )
                except Exception as e:
                    st.error(f"Fiets-toewijzingen opslaan is mislukt: {e}")
    else:
        st.info("Geen ritten voor deze filters.")
app_startup_perf_mark("einde script-run")
render_app_startup_perf_log()


