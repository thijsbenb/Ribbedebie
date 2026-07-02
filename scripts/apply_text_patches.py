from pathlib import Path
import argparse
import datetime
import shutil
import sys


PROJECT_DIR = Path(r"C:\Users\thijs\OneDrive\Documenten\garmin-project")

#TARGET_FILE = PROJECT_DIR / "scripts" / "10_update_component_usage.py"
TARGET_FILE = PROJECT_DIR / "scripts" / "06_build_streamlit_dashboard.py"
#TARGET_FILE = PROJECT_DIR / "scripts" / "07_create_maintenance_workbook_v3E.py"
#TARGET_FILE = PROJECT_DIR / "scripts" / "04_add_estimated_moving_metrics.py"
#TARGET_FILE = PROJECT_DIR / "scripts" / "03_build_rides_dataset.py"


# Vul hier per patch OLD en NEW in.
# Laat OLD exact overeenkomen met de tekst in het script.

Set-Location "C:\Users\thijs\OneDrive\Documenten\garmin-project"

@'
from pathlib import Path
from datetime import datetime
import re

path = Path(r"C:\Users\thijs\OneDrive\Documenten\garmin-project\scripts\06_build_streamlit_dashboard.py")
text = path.read_text(encoding="utf-8")

pattern = re.compile(
    r'''    if st\.button\(
        "Alle filters wissen",
        key="sidebar_clear_all_filters",
        use_container_width=True,
    \):
(?P<body>.*?)
        st\.rerun\(\)

    st\.markdown\("---"\)''',
    re.DOTALL,
)

replacement = '''    if st.button(
        "Alle filters wissen",
        key="sidebar_clear_all_filters",
        use_container_width=True,
    ):
        for key in list(st.session_state.keys()):
            key_text = str(key)

            is_filter_checkbox_key = (
                key_text.startswith("year_")
                or key_text.startswith("sport_")
                or key_text.startswith("subsport_")
                or key_text.startswith("device_")
                or key_text.startswith("bike_")
            )

            is_filter_button_key = (
                key_text.endswith("_all_on")
                or key_text.endswith("_all_off")
            )

            if is_filter_checkbox_key and not is_filter_button_key:
                st.session_state[key] = False

        st.session_state.selected_period_values = []
        st.session_state.chart_reset_token += 1
        st.query_params.clear()
        st.rerun()

    st.markdown("---")'''

new_text, count = pattern.subn(replacement, text)

if count != 1:
    print(f"[FOUT] Verwacht 1 vervanging, gevonden: {count}")
    print()
    print("Context rond Alle filters wissen:")
    lines = text.splitlines()
    for idx, line in enumerate(lines, start=1):
        if "Alle filters wissen" in line or "sidebar_clear_all_filters" in line:
            start = max(1, idx - 12)
            end = min(len(lines), idx + 45)
            for i in range(start, end + 1):
                print(f"{i:5}: {lines[i - 1]}")
            print("-----")
    raise SystemExit(1)

stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
backup = path.with_suffix(f".py.bak_{stamp}")
backup.write_text(text, encoding="utf-8")
path.write_text(new_text, encoding="utf-8")

print(f"[OK] Alle filters wissen-blok veilig vervangen")
print(f"[BACKUP] {backup}")
'@ | Set-Content -Path ".\tmp_fix_clear_all_filters.py" -Encoding UTF8

python .\tmp_fix_clear_all_filters.py
python -m streamlit cache clear











def line_number_for_index(text, index):
    return text.count("\n", 0, index) + 1


def make_backup(path):
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = path.with_suffix(path.suffix + f".bak_{timestamp}")
    shutil.copy2(path, backup_path)
    return backup_path


def apply_patches(path, patches, apply_changes=False):
    if not path.exists():
        raise FileNotFoundError(f"Bestand niet gevonden: {path}")

    text = path.read_text(encoding="utf-8")
    original_text = text

    print(f"[BESTAND] {path}")
    print(f"[MODUS] {'APPLY' if apply_changes else 'DRY-RUN'}")
    print()

    for idx, patch in enumerate(patches, start=1):
        name = patch.get("name", f"Patch {idx}")
        old = patch["old"]
        new = patch["new"]

        count = text.count(old)

        print(f"[PATCH {idx}] {name}")

        if count == 0:
            print("[FOUT] Oude tekst niet gevonden.")
            print("       Er is niets aangepast.")
            raise RuntimeError(f"Patch niet gevonden: {name}")

        if count > 1:
            print(f"[FOUT] Oude tekst komt {count} keer voor.")
            print("       Maak OLD specifieker voordat je deze patch toepast.")
            raise RuntimeError(f"Patch niet uniek: {name}")

        start_index = text.index(old)
        line_no = line_number_for_index(text, start_index)

        print(f"[OK] Unieke match gevonden op regel {line_no}.")
        text = text.replace(old, new, 1)
        print()

    if text == original_text:
        print("[INFO] Geen wijzigingen nodig.")
        return

    if not apply_changes:
        print("[DRY-RUN] Alle patches zouden succesvol toegepast worden.")
        print("[DRY-RUN] Bestand is nog niet gewijzigd.")
        print("Gebruik --apply om echt te schrijven.")
        return

    backup_path = make_backup(path)
    path.write_text(text, encoding="utf-8")

    print(f"[BACKUP] {backup_path}")
    print("[KLAAR] Patches toegepast.")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Schrijf wijzigingen echt weg. Zonder deze optie is het dry-run.",
    )
    args = parser.parse_args()

    if not PATCHES:
        print("[INFO] Geen patches ingevuld in PATCHES.")
        sys.exit(0)

    apply_patches(
        path=TARGET_FILE,
        patches=PATCHES,
        apply_changes=args.apply,
    )


if __name__ == "__main__":
    main()