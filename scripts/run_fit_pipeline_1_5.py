from pathlib import Path
import subprocess
import sys


PROJECT_DIR = Path(
    r"C:\Users\thijs\garmin-project"
)

SCRIPT_DIR = PROJECT_DIR / "scripts"
INPUT_DIR = PROJECT_DIR / "fit_files" / "input"
DATA_DIR = PROJECT_DIR / "data"
SELECTED_DIR = PROJECT_DIR / "fit_files" / "output" / "selected_data"

PIPELINE_STEPS = [
    {
        "label": "Stap 1 - FIT-bestanden auditen",
        "script": SCRIPT_DIR / "01_audit_fit_files.py",
    },
    {
        "label": "Stap 2 - FIT-bestanden verplaatsen",
        "script": SCRIPT_DIR / "02_select_fit_files.py",
    },
    {
        "label": "Stap 3 - rides.csv bijwerken",
        "script": SCRIPT_DIR / "03_build_rides_dataset.py",
    },
    {
        "label": "Stap 4 - moving metrics bijwerken",
        "script": SCRIPT_DIR / "04_add_estimated_moving_metrics.py",
    },
    {
        "label": "Stap 5 - dashboard_data.xlsx bouwen",
        "script": SCRIPT_DIR / "05_build_dashboard_tables.py",
    },
]


def run_step(label: str, script_path: Path):
    print()
    print("=" * 70)
    print(label)
    print("=" * 70)
    print(f"Script: {script_path}")

    if not script_path.exists():
        raise FileNotFoundError(f"Script niet gevonden: {script_path}")

    result = subprocess.run(
        [sys.executable, str(script_path)],
        cwd=str(PROJECT_DIR),
        capture_output=True,
        text=True,
    )

    if result.stdout:
        print(result.stdout)

    if result.stderr:
        print(result.stderr)

    if result.returncode != 0:
        raise RuntimeError(
            f"{script_path.name} is mislukt met exitcode {result.returncode}"
        )

    print(f"[OK] {script_path.name} klaar.")


def main():
    print("Garmin FIT pipeline gestart")
    print(f"Projectmap: {PROJECT_DIR}")
    print(f"Scriptmap: {SCRIPT_DIR}")
    print(f"Input-map: {INPUT_DIR}")
    print(f"Selected-map: {SELECTED_DIR}")
    print(f"Datamap: {DATA_DIR}")

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    SELECTED_DIR.mkdir(parents=True, exist_ok=True)

    # fit-zip-import-v1
    from fit_zip_import_v1 import prepare_fit_input
    prepare_fit_input(INPUT_DIR)
    # rb-fit-duplicaten-v1
    from rb_fit_duplicaten_v1 import skip_duplicates
    skip_duplicates(INPUT_DIR, SELECTED_DIR)
    input_files = sorted(INPUT_DIR.rglob("*.fit"))
    print()
    print(f"FIT-bestanden in input-map: {len(input_files)}")

    for step in PIPELINE_STEPS:
        run_step(step["label"], step["script"])

    print()
    print("=" * 70)
    print("Pipeline klaar")
    print("=" * 70)
    print(f"Dashboardbestand: {DATA_DIR / 'dashboard_data.xlsx'}")


if __name__ == "__main__":
    main()