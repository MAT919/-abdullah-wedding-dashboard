import csv
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_FILE = BASE_DIR / "data" / "raw_list.csv"
OUT_FILE = BASE_DIR / "data" / "guests.csv"

LOCATION_MAP = {
    "CHOWK BUNDU KHAN": "Chowk Bundu Khan",
    "CHAURAHA ABDUL KAREEM": "Chauraha Abdul Kareem",
    "FARSH/ TANDAN PARA": "Farsh / Tandan Para",
    "CHANDAN SHAEED , SHAJAMAL, BHOJPURA,": "Chandan Shaeed, Shajamal, Bhojpura",
    "SARAI REHMAN AND CIVIL LINE": "Sarai Rehman and Civil Line",
    "OUT OF ALIGARH": "Out of Aligarh",
}


def parse_int(value: str) -> int:
    value = value.strip()
    if not value:
        return 0
    try:
        return int(float(value))
    except ValueError:
        return 0


def parse_raw_list():
    rows = []
    current_location = None
    guest_id = 1

    with RAW_FILE.open("r", encoding="utf-8", newline="") as f:
        reader = csv.reader(f)
        for raw_row in reader:
            # Pad to at least 7 columns
            padded = [c.strip() for c in raw_row] + [""] * max(0, 7 - len(raw_row))

            # Check if this row is a location header
            non_empty = [c for c in padded if c]
            if not non_empty:
                continue

            # Skip title or column header rows
            upper_joined = " ".join(non_empty).upper()
            if "ABDULLAH" in upper_joined and "MARRIAGE" in upper_joined:
                continue
            if padded[0].upper() == "S.N" or padded[1].upper() == "GUEST":
                continue
            if padded[2].upper() == "WALIMA" and padded[3].upper() == "MEHNDI":
                continue

            # Check if any cell matches a known location
            matched_location = None
            for cell in non_empty:
                key = cell.strip().upper()
                if key in LOCATION_MAP:
                    matched_location = LOCATION_MAP[key]
                    break
            if matched_location:
                current_location = matched_location
                continue

            name = padded[1].strip()
            if not name:
                # Skip blank placeholder rows with no guest name
                continue

            walima = parse_int(padded[2])
            mehndi = parse_int(padded[3])
            barat = parse_int(padded[4])
            remark = padded[5].strip()
            cards = parse_int(padded[6])

            # If remark is "C" and cards wasn't specified, default to 1
            if remark.upper() == "C" and cards == 0:
                cards = 1

            rows.append(
                {
                    "ID": guest_id,
                    "Location": current_location or "Other",
                    "Name": " ".join(name.split()),
                    "Walima": walima,
                    "Mehndi": mehndi,
                    "Barat": barat,
                    "Cards": cards,
                    "Remark": remark,
                }
            )
            guest_id += 1

    with OUT_FILE.open("w", encoding="utf-8", newline="") as f:
        fieldnames = ["ID", "Location", "Name", "Walima", "Mehndi", "Barat", "Cards", "Remark"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    print(f"Parsed {len(rows)} guests into {OUT_FILE}")
    by_loc = {}
    for r in rows:
        loc = r["Location"]
        by_loc.setdefault(loc, {"count": 0, "Walima": 0, "Mehndi": 0, "Barat": 0, "Cards": 0})
        by_loc[loc]["count"] += 1
        by_loc[loc]["Walima"] += r["Walima"]
        by_loc[loc]["Mehndi"] += r["Mehndi"]
        by_loc[loc]["Barat"] += r["Barat"]
        by_loc[loc]["Cards"] += r["Cards"]
    for loc, stats in by_loc.items():
        print(f"  {loc}: {stats}")


if __name__ == "__main__":
    parse_raw_list()
