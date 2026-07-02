# Verplaatst FIT-bestanden op basis van de beoordeling in fit_audit.csv:
# - keep bestanden naar fit_files/output/selected_data
# - repair bestanden naar fit_files/output/repair_data
# - unknown bestanden naar fit_files/output/uncertain_data
# - reject bestanden naar fit_files/output/rejected_data

from pathlib import Path
import csv
import shutil

AUDIT_CSV = Path(
    r"C:\Users\thijs\garmin-project\data\output\fit_audit.csv"
)

OUTPUT_DIR = Path(
    r"C:\Users\thijs\garmin-project\fit_files\output"
)

SELECTED_DIR = OUTPUT_DIR / "selected_data"
REPAIR_DIR = OUTPUT_DIR / "repair_data"
UNCERTAIN_DIR = OUTPUT_DIR / "uncertain_data"
REJECTED_DIR = OUTPUT_DIR / "rejected_data"

SELECTED_DIR.mkdir(parents=True, exist_ok=True)
REPAIR_DIR.mkdir(parents=True, exist_ok=True)
UNCERTAIN_DIR.mkdir(parents=True, exist_ok=True)
REJECTED_DIR.mkdir(parents=True, exist_ok=True)


def safe_move(file_path: Path, destination_dir: Path):
    destination = destination_dir / file_path.name
    counter = 1

    while destination.exists():
        destination = destination_dir / f"{file_path.stem}_{counter}{file_path.suffix}"
        counter += 1

    shutil.move(str(file_path), str(destination))


def main():
    moved_selected = 0
    moved_repair = 0
    moved_uncertain = 0
    moved_rejected = 0
    skipped_missing = 0

    with AUDIT_CSV.open("r", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            classification = (row.get("classification") or "").strip().lower()
            full_path = (row.get("full_path") or "").strip()

            file_path = Path(full_path)

            if not file_path.exists():
                skipped_missing += 1
                print(f"[MISSING] {file_path}")
                continue

            if classification == "keep":
                safe_move(file_path, SELECTED_DIR)
                moved_selected += 1
                print(f"[SELECTED] {file_path.name}")

            elif classification == "repair":
                safe_move(file_path, REPAIR_DIR)
                moved_repair += 1
                print(f"[REPAIR] {file_path.name}")

            elif classification == "unknown":
                safe_move(file_path, UNCERTAIN_DIR)
                moved_uncertain += 1
                print(f"[UNCERTAIN] {file_path.name}")

            else:
                safe_move(file_path, REJECTED_DIR)
                moved_rejected += 1
                print(f"[REJECTED] {file_path.name}")

    print()
    print(
        f"Klaar. Selected: {moved_selected}, "
        f"Repair: {moved_repair}, "
        f"Uncertain: {moved_uncertain}, "
        f"Rejected: {moved_rejected}, "
        f"Missing: {skipped_missing}"
    )


if __name__ == "__main__":
    main()