"""Build and populate data/wedding_guests.xlsx from data/guests.csv."""

import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

import db


def main() -> None:
    count = db.seed_excel_from_csv(sync_hf=False)
    print(f"Initialized Excel DB at: {db.EXCEL_PATH}")
    print(f"Populated {count} guests across {len(db.get_locations())} locations and {len(db.get_functions())} functions.")
    print("\nSummary by Location:")
    print(db.get_location_summary_df().to_string(index=False))
    print("\nSummary by Function:")
    print(db.get_function_summary_df().to_string(index=False))


if __name__ == "__main__":
    main()
