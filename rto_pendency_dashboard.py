"""
RTO Pendency Dashboard
Loads the latest lm___rto_pendency_data_dump file, builds location-wise counts for RTO_MANI_LINK
and RTO_IN (by Consignment Status), pushes to Google Sheet "RTO Dashboard".

When run with --sheet, also sends RTO Dashboard to WhatsApp.
Use --no-whatsapp to skip WhatsApp.

Source: Shared Drive folder (set RTO_PENDENCY_DRIVE_FOLDER_ID) or local Downloads/script dir.
Anyone can drop lm*rto*pendency*dump* in the Shared Drive folder and run the script.

Usage:
    python rto_pendency_dashboard.py --sheet
    python rto_pendency_dashboard.py --sheet --drive-folder FOLDER_ID
    python rto_pendency_dashboard.py --sheet --no-whatsapp   # Skip WhatsApp
    python rto_pendency_dashboard.py --input path/to/file.csv
"""

import argparse
from datetime import date
from pathlib import Path

try:
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass

try:
    import pandas as pd
except ImportError:
    print("Install: pip install pandas openpyxl")
    raise

DOWNLOADS = Path.home() / "Downloads"
SCRIPT_DIR = Path(__file__).resolve().parent
SERVICE_ACCOUNT_FILE = SCRIPT_DIR / "service_account_key.json"
SPREADSHEET_ID = "1qnqzVf-S41F4S6DN8CRtXVgk-BcsaW377aVVEyFrnzg"
RTO_DASHBOARD_WORKSHEET = "RTO Dashboard"
RTO_DATA_WORKSHEET = "RTO Data"

# Consignment status values to count
RTO_MANI_LINK = "RTO_MANI_LINK"
RTO_IN = "RTO_IN"

# Ageing buckets (days): 0, 1, 2, 3, 4, 5+
AGEING_COLS = ["0_Days", "1_Day", "2_Days", "3_Days", "4_Days", ">=5_Days"]


def _find_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    """Return first matching column name (case-insensitive)."""
    cols_lower = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in cols_lower:
            return cols_lower[cand.lower()]
    return None


def find_rto_pendency_file(input_path: str | None, drive_folder_id: str | None = None) -> Path:
    """Find latest RTO pendency dump - explicit path, Shared Drive (if configured), or newest in Downloads."""
    if input_path and Path(input_path).exists():
        return Path(input_path)
    # Try Shared Drive folder (anyone can drop file there)
    try:
        from drive_source_utils import fetch_latest_file_from_drive, get_drive_folder_id
        folder_id = drive_folder_id or get_drive_folder_id("RTO_PENDENCY_DRIVE_FOLDER_ID")
        if folder_id and SERVICE_ACCOUNT_FILE.exists():
            path = fetch_latest_file_from_drive(
                folder_id=folder_id,
                pattern="lm*rto*pendency*dump*",
                service_account_path=SERVICE_ACCOUNT_FILE,
            )
            if path:
                # Ensure extension for load_rto_dump (handles .csv, .xlsx, .xls, "")
                if path.suffix.lower() not in (".csv", ".xlsx", ".xls") and path.suffix:
                    pass  # keep as is, load_rto_dump may fail
                print(f"  Source: Shared Drive (latest lm*rto*pendency*dump*)")
                return path
    except ImportError:
        pass
    # Fallback: local folders
    for folder in [DOWNLOADS, SCRIPT_DIR]:
        candidates = list(folder.glob("lm*rto*pendency*dump*"))
        allowed = (".csv", ".xlsx", ".xls", "")
        candidates = [p for p in candidates if p.suffix.lower() in allowed or p.suffix == ""]
        if candidates:
            return max(candidates, key=lambda p: p.stat().st_mtime)
    raise FileNotFoundError(
        f"No lm*rto*pendency*dump* found. Set RTO_PENDENCY_DRIVE_FOLDER_ID or MEESHO_REPORTS_DRIVE_FOLDER_ID "
        f"for Shared Drive, or place file in {DOWNLOADS} or {SCRIPT_DIR}"
    )


def load_rto_dump(path: Path) -> pd.DataFrame:
    """Load RTO pendency dump (CSV or Excel)."""
    suffix = path.suffix.lower() if path.suffix else ""
    if suffix in (".csv", ""):
        df = pd.read_csv(path, encoding="utf-8", on_bad_lines="skip")
    elif suffix in (".xlsx", ".xls"):
        df = pd.read_excel(path, engine="openpyxl" if suffix == ".xlsx" else None)
    else:
        raise ValueError(f"Unsupported format: {path.suffix}")
    return df


def _add_ageing_bucket(df: pd.DataFrame, last_updated_col: str, today: date) -> pd.DataFrame:
    """Add ageing_days and ageing_bucket (0_Days, 1_Day, ..., >=5_Days)."""
    df = df.copy()
    df["_last_dt"] = pd.to_datetime(df[last_updated_col], errors="coerce")
    df = df[df["_last_dt"].notna()]
    df["_ageing_days"] = (pd.Timestamp(today) - df["_last_dt"]).dt.days.clip(lower=0)
    df["_ageing_bucket"] = df["_ageing_days"].apply(
        lambda d: "0_Days" if d == 0 else "1_Day" if d == 1 else "2_Days" if d == 2 else "3_Days" if d == 3 else "4_Days" if d == 4 else ">=5_Days"
    )
    return df


def _build_ageing_table(
    sub_df: pd.DataFrame,
    loc_col: str,
    wb_col: str,
    today: date,
    all_locations: list | None = None,
) -> pd.DataFrame:
    """Location-wise count with ageing columns (0_Days, 1_Day, ..., >=5_Days, Total). Include all locations even if 0."""
    if sub_df.empty and not all_locations:
        return pd.DataFrame(columns=["S. No", "Location"] + AGEING_COLS + ["Total"])

    if sub_df.empty:
        pivot = pd.DataFrame({loc_col: all_locations})
        for col in AGEING_COLS:
            pivot[col] = 0
    else:
        agg = sub_df.groupby([loc_col, "_ageing_bucket"])[wb_col].nunique().reset_index()
        pivot = agg.pivot(index=loc_col, columns="_ageing_bucket", values=wb_col).reset_index()
        for col in AGEING_COLS:
            if col not in pivot.columns:
                pivot[col] = 0
        pivot = pivot[[loc_col] + AGEING_COLS]
        if all_locations:
            missing = [loc for loc in all_locations if loc not in pivot[loc_col].values]
            if missing:
                for loc in missing:
                    pivot = pd.concat([pivot, pd.DataFrame([{loc_col: loc, **{c: 0 for c in AGEING_COLS}}])], ignore_index=True)
    pivot = pivot[[loc_col] + AGEING_COLS]
    for c in AGEING_COLS:
        pivot[c] = pd.to_numeric(pivot[c], errors="coerce").fillna(0).astype(int)
    pivot["Total"] = pivot[AGEING_COLS].sum(axis=1)
    pivot = pivot.sort_values("Total", ascending=False).reset_index(drop=True)
    pivot.insert(0, "S. No", range(1, len(pivot) + 1))
    total_row = pd.DataFrame([{
        "S. No": "",
        loc_col: "Total",
        **{c: pivot[c].sum() for c in AGEING_COLS},
        "Total": pivot["Total"].sum(),
    }])
    return pd.concat([pivot, total_row], ignore_index=True)


def compute_rto_data_df(df: pd.DataFrame, today: date | None = None) -> pd.DataFrame:
    """
    Build RTO Data sheet: S. No, waybill_no, location, consignment_status, last_updated_at, ageing days.
    """
    today = today or date.today()
    loc_col = _find_col(df, ["location", "Location"])
    wb_col = _find_col(df, ["waybill_no", "Waybill No", "waybill number", "Waybill Number"])
    status_col = _find_col(
        df,
        ["consignment_status", "Consignment Status", "consignment status", "Consignement Status"],
    )
    last_updated_col = _find_col(
        df,
        ["last_updated_at", "Last Updated At", "last_updated", "Last Updated"],
    )
    if not wb_col or not status_col or not last_updated_col:
        return pd.DataFrame(columns=["S. No", "waybill_no", "location", "consignment_status", "last_updated_at", "ageing days"])

    cols = [wb_col, loc_col, status_col, last_updated_col] if loc_col else [wb_col, status_col, last_updated_col]
    result = df[[c for c in cols if c]].copy()
    result["_dt"] = pd.to_datetime(result[last_updated_col], errors="coerce")
    result = result[result["_dt"].notna()]
    result["ageing days"] = (pd.Timestamp(today) - result["_dt"]).dt.days.clip(lower=0)
    rename_map = {wb_col: "waybill_no", status_col: "consignment_status", last_updated_col: "last_updated_at"}
    if loc_col:
        rename_map[loc_col] = "location"
    result = result.rename(columns=rename_map)
    out_cols = ["waybill_no", "location", "consignment_status", "last_updated_at", "ageing days"] if loc_col else ["waybill_no", "consignment_status", "last_updated_at", "ageing days"]
    result = result[out_cols]
    result = result.sort_values(["ageing days", "waybill_no"], ascending=[False, True]).reset_index(drop=True)
    result.insert(0, "S. No", range(1, len(result) + 1))
    return result


def compute_rto_counts(df: pd.DataFrame, today: date | None = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Location-wise count of waybill_no by consignment status, with ageing buckets (Today - last_updated_at).
    Returns (rto_mani_link_table, rto_in_table).
    """
    today = today or date.today()
    loc_col = _find_col(df, ["location", "Location"])
    wb_col = _find_col(df, ["waybill_no", "Waybill No", "waybill number", "Waybill Number"])
    status_col = _find_col(
        df,
        [
            "consignment_status",
            "Consignment Status",
            "consignment status",
            "Consignement Status",
            "consignement status",
        ],
    )
    last_updated_col = _find_col(
        df,
        ["last_updated_at", "Last Updated At", "last_updated", "Last Updated"],
    )
    if not loc_col:
        raise ValueError("Column 'Location' not found")
    if not wb_col:
        raise ValueError("Column 'waybill_no' or 'Waybill No' not found")
    if not status_col:
        raise ValueError(
            "Column 'Consignment Status' not found. Columns: " + ", ".join(df.columns[:20])
        )
    if not last_updated_col:
        raise ValueError(
            "Column 'last_updated_at' not found. Columns: " + ", ".join(df.columns[:20])
        )

    df = df.copy()
    df[status_col] = df[status_col].astype(str).str.strip()
    df[loc_col] = df[loc_col].astype(str).str.strip()

    mani_raw = df[df[status_col] == RTO_MANI_LINK].copy()
    rto_in_raw = df[df[status_col] == RTO_IN].copy()

    all_locations = sorted(df[loc_col].dropna().astype(str).str.strip().unique().tolist())

    mani = _add_ageing_bucket(mani_raw, last_updated_col, today)
    rto_in = _add_ageing_bucket(rto_in_raw, last_updated_col, today)

    mani_table = _build_ageing_table(mani, loc_col, wb_col, today, all_locations=all_locations)
    rto_in_table = _build_ageing_table(rto_in, loc_col, wb_col, today, all_locations=all_locations)

    return mani_table, rto_in_table


def _df_to_values(df: pd.DataFrame) -> list[list]:
    """Convert DataFrame to list of lists, fillna with empty string for Google Sheets."""
    if df.empty:
        return []
    df_fill = df.fillna("").astype(str)
    cols = list(df_fill.columns)
    header = [str(c) for c in cols]
    data = [[str(v) for v in row] for row in df_fill.itertuples(index=False, name=None)]
    return [header] + data


def push_rto_dashboard_to_sheet(
    rto_mani_link_df: pd.DataFrame,
    rto_in_df: pd.DataFrame,
    rto_data_df: pd.DataFrame | None = None,
    spreadsheet_id: str = SPREADSHEET_ID,
) -> bool:
    """Push both tables to RTO Dashboard sheet, one below the other."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError:
        print("  [ERROR] Install: pip install gspread google-auth")
        return False
    if not SERVICE_ACCOUNT_FILE.exists():
        print(f"  [ERROR] service_account_key.json not found at {SERVICE_ACCOUNT_FILE}")
        return False

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(str(SERVICE_ACCOUNT_FILE), scopes=scopes)
    gc = gspread.authorize(creds)
    sh = gc.open_by_key(spreadsheet_id)

    MIN_ROWS, MIN_COLS = 1000, 26

    def _ensure_size(ws) -> None:
        try:
            if ws.row_count < MIN_ROWS or ws.col_count < MIN_COLS:
                ws.resize(rows=max(ws.row_count, MIN_ROWS), cols=max(ws.col_count, MIN_COLS))
        except Exception:
            pass

    try:
        ws = sh.worksheet(RTO_DASHBOARD_WORKSHEET)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(
            title=RTO_DASHBOARD_WORKSHEET,
            rows=max(500, len(rto_mani_link_df) + len(rto_in_df) + 50),
            cols=max(15, 10),
        )

    # Build full content as list of lists for reliable single update
    rows = []
    rows.append([f"RTO_MANI_LINK (Location-wise Waybill Count)"])
    loc_col_mani = next((c for c in rto_mani_link_df.columns if str(c).lower() == "location"), None)
    mani_df = rto_mani_link_df.rename(columns={loc_col_mani: "RTO Bagged - To Connect"}) if loc_col_mani else rto_mani_link_df
    mani_vals = _df_to_values(mani_df)
    if mani_vals:
        rows.extend(mani_vals)
    else:
        rows.append(["RTO Bagged - To Connect"] + AGEING_COLS + ["Total"])
    rows.append([])  # gap
    rows.append([f"RTO_IN (Location-wise Waybill Count)"])
    loc_col_in = next((c for c in rto_in_df.columns if str(c).lower() == "location"), None)
    rto_in_renamed = rto_in_df.rename(columns={loc_col_in: "RTO Marked"}) if loc_col_in else rto_in_df
    rto_in_vals = _df_to_values(rto_in_renamed)
    if rto_in_vals:
        rows.extend(rto_in_vals)
    else:
        rows.append(["RTO Marked"] + AGEING_COLS + ["Total"])

    ws.clear()
    if rows:
        try:
            ws.update(values=rows, range_name="A1", value_input_option="USER_ENTERED")
        except Exception as e:
            print(f"  [ERROR] Failed to write to sheet: {e}")
            return False
    _ensure_size(ws)
    print(f"  Pushed RTO Dashboard ({len(rows)} rows) to: {sh.title} / {ws.title} (ID: {spreadsheet_id})")

    # RTO Data sheet: S. No, waybill_no, consignment_status, last_updated_at, ageing days
    if rto_data_df is not None:
        try:
            rto_data_ws = sh.worksheet(RTO_DATA_WORKSHEET)
        except gspread.WorksheetNotFound:
            rto_data_ws = sh.add_worksheet(
                title=RTO_DATA_WORKSHEET,
                rows=max(1000, len(rto_data_df) + 20) if rto_data_df is not None else 1000,
                cols=10,
            )
        rto_data_rows = _df_to_values(rto_data_df) if rto_data_df is not None and len(rto_data_df) > 0 else [["S. No", "waybill_no", "location", "consignment_status", "last_updated_at", "ageing days"]]
        rto_data_ws.clear()
        if rto_data_rows:
            try:
                rto_data_ws.update(values=rto_data_rows, range_name="A1", value_input_option="USER_ENTERED")
            except Exception as e:
                print(f"  [ERROR] Failed to write RTO Data sheet: {e}")
                return False
        _ensure_size(rto_data_ws)
        n = len(rto_data_df) if rto_data_df is not None else 0
        print(f"  Pushed RTO Data ({n:,} rows) to: {sh.title} / {rto_data_ws.title}")
    return True


def _send_rto_dashboard_to_whatsapp(spreadsheet_id: str) -> None:
    """Send RTO Dashboard sheet to WhatsApp."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        from whatsapp_sheet_image import send_sheet_range_to_whatsapp
    except ImportError:
        print("  [WARN] WhatsApp skip: install gspread google-auth, and whatsapp_sheet_image deps")
        return
    if not SERVICE_ACCOUNT_FILE.exists():
        return
    try:
        creds = Credentials.from_service_account_file(
            str(SERVICE_ACCOUNT_FILE),
            scopes=["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"],
        )
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(spreadsheet_id)
        print("-" * 40)
        print("  Sending RTO Dashboard to WhatsApp...")
        rto_ws = sh.worksheet(RTO_DASHBOARD_WORKSHEET)
        send_sheet_range_to_whatsapp(rto_ws, range="A1:I17", caption="RTO Dashboard")
        print("  WhatsApp done.")
    except Exception as e:
        print(f"  [WARN] WhatsApp send failed: {e}")


def main():
    ap = argparse.ArgumentParser(
        description="RTO Pendency Dashboard - location-wise counts of RTO_MANI_LINK and RTO_IN"
    )
    ap.add_argument(
        "--input",
        "-i",
        help="Path to lm___rto_pendency_data_dump file (default: latest in Downloads)",
    )
    ap.add_argument("--sheet", action="store_true", help="Push to Google Sheet")
    ap.add_argument(
        "--sheet-id", default=None, help="Google Sheet ID (default: SPREADSHEET_ID or last copy)",
    )
    ap.add_argument("--copy-first", action="store_true", help="Copy sheet first (for view-only), then push to copy")
    ap.add_argument("--use-last-copy", action="store_true", help="Use copy ID from last meesho_conversion_report --copy-first run")
    ap.add_argument("--drive-folder", metavar="ID", help="Shared Drive folder ID for source file (or set RTO_PENDENCY_DRIVE_FOLDER_ID)")
    ap.add_argument("--no-whatsapp", action="store_true", help="Skip WhatsApp send after pushing to sheet")
    args = ap.parse_args()

    path = find_rto_pendency_file(args.input, drive_folder_id=args.drive_folder)
    print(f"  Loading: {path}")
    df = load_rto_dump(path)
    print(f"  Loaded: {len(df):,} rows, {len(df.columns)} columns")

    mani_table, rto_in_table = compute_rto_counts(df)
    rto_data_df = compute_rto_data_df(df)
    print(f"  RTO_MANI_LINK: {len(mani_table)} location rows")
    print(f"  RTO_IN: {len(rto_in_table)} location rows")
    print(f"  RTO Data: {len(rto_data_df):,} rows")

    if args.sheet:
        sheet_id = args.sheet_id
        if sheet_id is None and args.use_last_copy:
            from sheet_copy_utils import get_last_copy_id
            sheet_id = get_last_copy_id()
            if sheet_id:
                print(f"  Using last copy ID: {sheet_id}")
        if sheet_id is None and args.copy_first:
            from sheet_copy_utils import copy_sheet_for_analysis, save_last_copy_id
            from datetime import date
            copy_id = copy_sheet_for_analysis(
                source_id=SPREADSHEET_ID,
                copy_title=f"RTO Dashboard - {date.today().isoformat()}",
            )
            if copy_id:
                sheet_id = copy_id
                save_last_copy_id(copy_id)
        if sheet_id is None:
            sheet_id = SPREADSHEET_ID
        ok = push_rto_dashboard_to_sheet(mani_table, rto_in_table, rto_data_df=rto_data_df, spreadsheet_id=sheet_id)
        if ok and not args.no_whatsapp:
            _send_rto_dashboard_to_whatsapp(sheet_id)
    else:
        print("\n--- RTO_MANI_LINK ---")
        print(mani_table.to_string(index=False))
        print("\n--- RTO_IN ---")
        print(rto_in_table.to_string(index=False))


if __name__ == "__main__":
    main()
