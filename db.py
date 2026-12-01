"""Excel (.xlsx) database layer with optional Hugging Face Dataset cloud sync.

Workbook structure (`data/wedding_guests.xlsx`):
- Sheet `Guests`    : ID, Location, Name, <Functions...>, Cards, Remark
- Sheet `Locations` : Location
- Sheet `Functions` : Function
- Sheet `Summary`   : Auto-calculated totals per Location & Function + GRAND TOTAL

Cloud persistence (free on Hugging Face Spaces):
Set two environment variables (or HF Space Secrets):
- `HF_DATASET_REPO` : e.g. "your-username/abdullah-wedding-data"
- `HF_TOKEN`        : Hugging Face access token with Write permission
"""

from __future__ import annotations

import os
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
EXCEL_PATH = DATA_DIR / "wedding_guests.xlsx"
SEED_CSV = DATA_DIR / "guests.csv"

DEFAULT_FUNCTIONS = ["Walima", "Mehndi", "Barat"]
HF_FILENAME = "wedding_guests.xlsx"

_BASE_FRONT_COLS = ["ID", "Location", "Name"]
_BASE_BACK_COLS = ["Cards", "Remark"]


# ---------------------------------------------------------------------------
# Hugging Face Dataset Sync Helpers
# ---------------------------------------------------------------------------
def _hf_config() -> Tuple[Optional[str], Optional[str]]:
    repo_id = os.environ.get("HF_DATASET_REPO", "").strip()
    token = os.environ.get("HF_TOKEN", "").strip()

    if not (repo_id and token):
        try:
            import streamlit as st

            repo_id = repo_id or str(st.secrets.get("HF_DATASET_REPO", "")).strip()
            token = token or str(st.secrets.get("HF_TOKEN", "")).strip()
        except Exception:
            pass

    if repo_id and token:
        return repo_id, token
    return None, None


def is_hf_configured() -> bool:
    repo_id, token = _hf_config()
    return bool(repo_id and token)


def get_sync_status() -> Tuple[bool, str]:
    repo_id, token = _hf_config()
    if repo_id and token:
        return True, f"Synced with HF Dataset: `{repo_id}`"
    return False, "Local Excel mode (`data/wedding_guests.xlsx`)"


def pull_from_hf() -> Tuple[bool, str]:
    """Download wedding_guests.xlsx from the configured HF Dataset."""
    repo_id, token = _hf_config()
    if not repo_id or not token:
        return False, "HF_DATASET_REPO / HF_TOKEN not set."

    try:
        from huggingface_hub import hf_hub_download

        downloaded = hf_hub_download(
            repo_id=repo_id,
            filename=HF_FILENAME,
            repo_type="dataset",
            token=token,
            force_download=True,
        )
        EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)
        EXCEL_PATH.write_bytes(Path(downloaded).read_bytes())
        return True, f"Downloaded latest Excel from HF Dataset ({repo_id})."
    except Exception as exc:
        return False, f"HF Dataset pull skipped/failed: {exc}"


def push_to_hf(commit_message: str = "Update wedding_guests.xlsx from dashboard") -> Tuple[bool, str]:
    """Upload local wedding_guests.xlsx to the configured HF Dataset."""
    repo_id, token = _hf_config()
    if not repo_id or not token:
        return False, "HF_DATASET_REPO / HF_TOKEN not set."
    if not EXCEL_PATH.exists():
        return False, "Local Excel file does not exist yet."

    try:
        from huggingface_hub import HfApi

        api = HfApi(token=token)
        api.upload_file(
            path_or_fileobj=str(EXCEL_PATH),
            path_in_repo=HF_FILENAME,
            repo_id=repo_id,
            repo_type="dataset",
            commit_message=commit_message,
        )
        return True, f"Synced to HF Dataset ({repo_id})."
    except Exception as exc:
        return False, f"Saved locally, but HF Dataset sync failed: {exc}"


# ---------------------------------------------------------------------------
# Excel Read / Write Core
# ---------------------------------------------------------------------------
def _clean_guests_df(df: pd.DataFrame, functions: List[str]) -> pd.DataFrame:
    cols = _BASE_FRONT_COLS + functions + _BASE_BACK_COLS
    if df is None or df.empty:
        return pd.DataFrame(columns=cols)

    out = df.copy()
    for col in cols:
        if col not in out.columns:
            out[col] = 0 if col in (["ID", "Cards"] + functions) else ""

    out = out[cols]
    for col in ["ID", "Cards"] + functions:
        out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0).astype(int).clip(lower=0)

    for col in ["Location", "Name", "Remark"]:
        out[col] = out[col].fillna("").astype(str).str.strip()

    if out["ID"].eq(0).any() or out["ID"].duplicated().any():
        out["ID"] = range(1, len(out) + 1)

    return out.reset_index(drop=True)


def _compute_location_summary(df: pd.DataFrame, functions: List[str]) -> pd.DataFrame:
    cols = ["Location", "Entries"] + functions + ["Cards Needed"]
    if df.empty:
        return pd.DataFrame(columns=cols)

    agg_spec = {"ID": "count", "Cards": "sum"}
    for fn in functions:
        agg_spec[fn] = "sum"

    summary = df.groupby("Location", as_index=False).agg(agg_spec)
    summary = summary.rename(columns={"ID": "Entries", "Cards": "Cards Needed"})
    sort_col = functions[0] if functions else "Entries"
    summary = summary.sort_values(sort_col, ascending=False).reset_index(drop=True)
    return summary[cols]


def _write_workbook(
    guests_df: pd.DataFrame,
    locations: List[str],
    functions: List[str],
    sync_hf: bool = True,
    commit_message: str = "Update wedding_guests.xlsx",
) -> Tuple[bool, str]:
    EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)
    clean_df = _clean_guests_df(guests_df, functions)

    # Keep locations sorted & deduplicated, including any present in guests_df
    all_locs = sorted({loc.strip() for loc in locations if loc and loc.strip()} | set(clean_df["Location"].dropna().unique()) - {""})
    all_funcs = list(dict.fromkeys([fn.strip() for fn in functions if fn and fn.strip()])) or list(DEFAULT_FUNCTIONS)

    loc_summary = _compute_location_summary(clean_df, all_funcs)
    if not loc_summary.empty:
        grand = {"Location": "GRAND TOTAL", "Entries": int(loc_summary["Entries"].sum())}
        for fn in all_funcs:
            grand[fn] = int(loc_summary[fn].sum())
        grand["Cards Needed"] = int(loc_summary["Cards Needed"].sum())
        summary_sheet = pd.concat([loc_summary, pd.DataFrame([grand])], ignore_index=True)
    else:
        summary_sheet = loc_summary

    with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="Guests", index=False)
        pd.DataFrame({"Location": all_locs}).to_excel(writer, sheet_name="Locations", index=False)
        pd.DataFrame({"Function": all_funcs}).to_excel(writer, sheet_name="Functions", index=False)
        summary_sheet.to_excel(writer, sheet_name="Summary", index=False)

    if sync_hf and is_hf_configured():
        return push_to_hf(commit_message=commit_message)
    return True, "Saved to local Excel file."


def _read_workbook() -> Tuple[pd.DataFrame, List[str], List[str]]:
    ensure_db_ready()
    with pd.ExcelFile(EXCEL_PATH, engine="openpyxl") as xls:
        sheet_names = xls.sheet_names
        raw_guests = pd.read_excel(xls, sheet_name="Guests")

        if "Functions" in sheet_names:
            fn_df = pd.read_excel(xls, sheet_name="Functions")
            functions = [str(v).strip() for v in fn_df.iloc[:, 0].dropna().tolist() if str(v).strip()]
        else:
            functions = [c for c in raw_guests.columns if c not in (_BASE_FRONT_COLS + _BASE_BACK_COLS)]
        if not functions:
            functions = list(DEFAULT_FUNCTIONS)

        guests_df = _clean_guests_df(raw_guests, functions)

        if "Locations" in sheet_names:
            loc_df = pd.read_excel(xls, sheet_name="Locations")
            locations = [str(v).strip() for v in loc_df.iloc[:, 0].dropna().tolist() if str(v).strip()]
        else:
            locations = []

    locations = sorted(set(locations) | (set(guests_df["Location"].dropna().unique()) - {""}))
    return guests_df, locations, functions


def seed_excel_from_csv(sync_hf: bool = False) -> int:
    """Create data/wedding_guests.xlsx populated from data/guests.csv."""
    if SEED_CSV.exists():
        raw = pd.read_csv(SEED_CSV)
    else:
        raw = pd.DataFrame(columns=_BASE_FRONT_COLS + DEFAULT_FUNCTIONS + _BASE_BACK_COLS)

    functions = list(DEFAULT_FUNCTIONS)
    clean_df = _clean_guests_df(raw, functions)
    locations = sorted(set(clean_df["Location"].dropna().unique()) - {""})
    _write_workbook(clean_df, locations, functions, sync_hf=sync_hf, commit_message="Initial seed wedding_guests.xlsx")
    return len(clean_df)


def ensure_db_ready(pull_remote: bool = False) -> None:
    """Ensure local Excel exists; optionally pull from HF Dataset if configured."""
    if pull_remote and is_hf_configured():
        ok, _ = pull_from_hf()
        if ok and EXCEL_PATH.exists():
            return

    if not EXCEL_PATH.exists():
        if is_hf_configured():
            ok, _ = pull_from_hf()
            if ok and EXCEL_PATH.exists():
                return
        seed_excel_from_csv(sync_hf=is_hf_configured())


# ---------------------------------------------------------------------------
# Public Read API
# ---------------------------------------------------------------------------
def get_locations() -> List[str]:
    _, locations, _ = _read_workbook()
    return locations


def get_functions() -> List[str]:
    _, _, functions = _read_workbook()
    return functions


def load_guests_df() -> pd.DataFrame:
    df, _, _ = _read_workbook()
    return df


def get_location_summary_df() -> pd.DataFrame:
    df, _, functions = _read_workbook()
    return _compute_location_summary(df, functions)


def get_function_summary_df() -> pd.DataFrame:
    df, _, functions = _read_workbook()
    rows = []
    for fn in functions:
        rows.append(
            {
                "Function": fn,
                "Invited Entries": int((df[fn] > 0).sum()) if not df.empty else 0,
                "Total People": int(df[fn].sum()) if not df.empty else 0,
            }
        )
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Public Write API
# ---------------------------------------------------------------------------
def add_location(name: str) -> Tuple[bool, str]:
    clean = name.strip()
    if not clean:
        return False, "Location name cannot be empty."
    df, locations, functions = _read_workbook()
    if clean not in locations:
        locations.append(clean)
    return _write_workbook(df, locations, functions, commit_message=f"Add location: {clean}")


def add_function(name: str) -> Tuple[bool, str]:
    clean = name.strip()
    if not clean:
        return False, "Function name cannot be empty."
    df, locations, functions = _read_workbook()
    if clean not in functions:
        functions.append(clean)
        df[clean] = 0
    return _write_workbook(df, locations, functions, commit_message=f"Add function: {clean}")


def add_guest(
    name: str,
    location: str,
    function_counts: Dict[str, int],
    cards: int = 0,
    remark: str = "",
) -> Tuple[bool, str]:
    df, locations, functions = _read_workbook()
    next_id = int(df["ID"].max()) + 1 if not df.empty else 1

    new_row = {
        "ID": next_id,
        "Location": location.strip(),
        "Name": name.strip(),
        "Cards": max(0, int(cards)),
        "Remark": remark.strip(),
    }
    for fn in functions:
        new_row[fn] = max(0, int(function_counts.get(fn, 0)))

    if location.strip() not in locations:
        locations.append(location.strip())

    updated = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    return _write_workbook(updated, locations, functions, commit_message=f"Add guest: {name.strip()}")


def update_guest(
    guest_id: int,
    name: str,
    location: str,
    function_counts: Dict[str, int],
    cards: int,
    remark: str,
) -> Tuple[bool, str]:
    df, locations, functions = _read_workbook()
    mask = df["ID"] == int(guest_id)
    if not mask.any():
        return False, f"Guest #{guest_id} not found."

    df.loc[mask, "Name"] = name.strip()
    df.loc[mask, "Location"] = location.strip()
    df.loc[mask, "Cards"] = max(0, int(cards))
    df.loc[mask, "Remark"] = remark.strip()
    for fn in functions:
        df.loc[mask, fn] = max(0, int(function_counts.get(fn, 0)))

    if location.strip() not in locations:
        locations.append(location.strip())

    return _write_workbook(df, locations, functions, commit_message=f"Update guest: {name.strip()}")


def set_guest_function_count(guest_id: int, function_name: str, count: int) -> Tuple[bool, str]:
    df, locations, functions = _read_workbook()
    mask = df["ID"] == int(guest_id)
    if not mask.any() or function_name not in functions:
        return False, "Guest or function not found."

    guest_name = str(df.loc[mask, "Name"].iloc[0])
    df.loc[mask, function_name] = max(0, int(count))
    return _write_workbook(
        df,
        locations,
        functions,
        commit_message=f"Set {guest_name} {function_name}={int(count)}",
    )


def delete_guest(guest_id: int) -> Tuple[bool, str]:
    df, locations, functions = _read_workbook()
    mask = df["ID"] == int(guest_id)
    guest_name = str(df.loc[mask, "Name"].iloc[0]) if mask.any() else str(guest_id)
    updated = df[~mask].reset_index(drop=True)
    return _write_workbook(updated, locations, functions, commit_message=f"Delete guest: {guest_name}")


def bulk_update_from_df(edited_df: pd.DataFrame) -> Tuple[bool, str]:
    df, locations, functions = _read_workbook()
    merged = df.set_index("ID")
    edited_idx = edited_df.set_index("ID")
    merged.update(edited_idx)
    merged = merged.reset_index()
    return _write_workbook(merged, locations, functions, commit_message="Bulk table update")


def restore_excel_bytes(excel_bytes: bytes) -> Optional[str]:
    """Validate and restore an uploaded Excel (.xlsx) workbook."""
    try:
        xls = pd.ExcelFile(BytesIO(excel_bytes), engine="openpyxl")
        if "Guests" not in xls.sheet_names:
            return "Invalid Excel file: missing required 'Guests' sheet."
        raw = pd.read_excel(xls, sheet_name="Guests")
        for req in ["Location", "Name"]:
            if req not in raw.columns:
                return f"Invalid Excel file: 'Guests' sheet missing column '{req}'."
    except Exception as exc:
        return f"Could not read Excel file: {exc}"

    EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)
    EXCEL_PATH.write_bytes(excel_bytes)
    if is_hf_configured():
        push_to_hf(commit_message="Restore wedding_guests.xlsx from upload")
    return None
