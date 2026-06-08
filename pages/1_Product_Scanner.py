import streamlit as st
import json
import re
import warnings
from collections import Counter
from dataclasses import dataclass, asdict
from datetime import datetime, timedelta
from pathlib import Path
import pandas as pd

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==================================================
# Constants & Config
# ==================================================
APP_TITLE = "Studio SKU Scanner"
APP_VERSION = "3.7.1"
DEFAULT_PROJECT_WORKBOOK_NAME = "studio_delivery_list.xlsx"
DEFAULT_MASTER_WORKBOOK_NAME = "studio_master_inventory.xlsx"
CONFIG_PATH = Path.home() / ".studio_sku_scanner_config.json"
RECOVERY_FILE_PATH = Path.home() / ".studio_sku_scanner_recovery.json"
AGING_ALERT_DAYS = 90

warnings.filterwarnings(
    "ignore",
    message="Conditional Formatting extension is not supported and will be removed",
    category=UserWarning,
    module="openpyxl.worksheet._reader",
)

# Page configuration
st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🏷️",
    layout="wide",
)

# Styling details for premium design
st.markdown(
    """
    <style>
    .metric-card {
        background-color: #f8f9fa;
        border-radius: 8px;
        padding: 15px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.05);
        border-left: 5px solid #2B5B84;
    }
    .metric-title {
        font-size: 14px;
        color: #6c757d;
        font-weight: bold;
    }
    .metric-value {
        font-size: 24px;
        color: #2b5b84;
        font-weight: bold;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Main parent folder that contains year folders:
DEFAULT_LIST_ORDERS_ROOT = r"M:\Stock Request\Logistics\List orders"
BASE_LIST_ORDERS_ROOT = Path(DEFAULT_LIST_ORDERS_ROOT)

def load_saved_list_orders_root() -> str:
    try:
        if not CONFIG_PATH.exists():
            return DEFAULT_LIST_ORDERS_ROOT
        with CONFIG_PATH.open("r", encoding="utf-8") as config_file:
            config = json.load(config_file)
        saved_path = config.get("list_orders_root")
        return saved_path if saved_path else DEFAULT_LIST_ORDERS_ROOT
    except Exception:
        return DEFAULT_LIST_ORDERS_ROOT
    
@st.cache_data(show_spinner=False)
def search_delivery_lists_by_msm(search_text: str, root_path_text: str) -> list[tuple[str, str]]:
    """Scan the selected List orders root recursively for Excel delivery lists matching the search text."""
    root_path = Path(root_path_text)

    if not root_path.exists():
        return []

    search_term = search_text.strip().lower()
    if not search_term:
        return []

    results = []

    for file_path in root_path.rglob("*.xlsx"):
        if len(results) >= 30:
            break

        if file_path.name.startswith("~$"):
            continue

        searchable_text = f"{file_path.name} {file_path}".lower()

        if search_term in searchable_text:
            display_name = f"{file_path.name} ({format_project_workbook_path_display(file_path)})"
            results.append((display_name, str(file_path)))

    return results

# ==================================================
# Helper Functions & Serialization
# ==================================================
def load_saved_master_workbook_path() -> Path | None:
    try:
        if not CONFIG_PATH.exists():
            return None
        with CONFIG_PATH.open("r", encoding="utf-8") as config_file:
            config = json.load(config_file)
        saved_path = config.get("master_workbook_path")
        return Path(saved_path) if saved_path else None
    except Exception:
        return None

def load_saved_inventory_sort() -> str:
    default_sort = "Last Updated"
    allowed_sorts = {"SKU", "Last Updated", "Last Project Workbook"}
    try:
        if not CONFIG_PATH.exists():
            return default_sort
        with CONFIG_PATH.open("r", encoding="utf-8") as config_file:
            config = json.load(config_file)
        saved_sort = config.get("inventory_sort", default_sort)
        return saved_sort if saved_sort in allowed_sorts else default_sort
    except Exception:
        return default_sort

def load_saved_user_options() -> list[str]:
    default_users = ["Devin", "emme", "Morgan", "Unassigned"]
    try:
        if not CONFIG_PATH.exists():
            return default_users
        with CONFIG_PATH.open("r", encoding="utf-8") as config_file:
            config = json.load(config_file)
        saved_users = config.get("user_options")
        if not isinstance(saved_users, list):
            return default_users
        cleaned_users = [str(user).strip() for user in saved_users if str(user).strip()]
        return cleaned_users or default_users
    except Exception:
        return default_users

def save_app_config(
    master_path: str,
    user_options: list[str],
    inventory_sort: str,
    list_orders_root: str = DEFAULT_LIST_ORDERS_ROOT,
) -> None:
    config = {
        "master_workbook_path": master_path,
        "user_options": user_options,
        "inventory_sort": inventory_sort,
        "list_orders_root": list_orders_root,
    }
    with CONFIG_PATH.open("w", encoding="utf-8") as config_file:
        json.dump(config, config_file, indent=2)

def save_recovery_state() -> None:
    if not st.session_state.scans:
        clear_recovery_state()
        return

    data = {
        "app_version": APP_VERSION,
        "last_updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "project_workbook_path": st.session_state.project_workbook_path,
        "master_workbook_path": st.session_state.master_workbook_path,
        "movement": st.session_state.movement,
        "user": st.session_state.current_user,
        "sheet_name": st.session_state.sheet_name,
        "items": st.session_state.scans,
    }
    try:
        RECOVERY_FILE_PATH.write_text(json.dumps(data, indent=2), encoding="utf-8")
    except Exception:
        pass

def clear_recovery_state() -> None:
    try:
        if RECOVERY_FILE_PATH.exists():
            RECOVERY_FILE_PATH.unlink()
    except Exception:
        pass

# ==================================================
# State Initialization
# ==================================================
if "scans" not in st.session_state:
    st.session_state.scans = []
if "project_workbook_path" not in st.session_state:
    st.session_state.project_workbook_path = ""
if "master_workbook_path" not in st.session_state:
    saved_master = load_saved_master_workbook_path()
    st.session_state.master_workbook_path = str(saved_master) if saved_master else ""
if "user_options" not in st.session_state:
    st.session_state.user_options = load_saved_user_options()
if "current_user" not in st.session_state:
    st.session_state.current_user = "Select user"
if "movement" not in st.session_state:
    st.session_state.movement = "IN"
if "sheet_name" not in st.session_state:
    st.session_state.sheet_name = f"Scan IN " + datetime.now().strftime("%Y-%m-%d %H%M")
if "inventory_sort" not in st.session_state:
    st.session_state.inventory_sort = load_saved_inventory_sort()
if "master_balance_cache" not in st.session_state:
    st.session_state.master_balance_cache = {}
if "master_balance_cache_loaded" not in st.session_state:
    st.session_state.master_balance_cache_loaded = False
if "delivery_list_skus" not in st.session_state:
    st.session_state.delivery_list_skus = set()
if "delivery_list_source" not in st.session_state:
    st.session_state.delivery_list_source = ""
if "previously_scanned_project_skus" not in st.session_state:
    st.session_state.previously_scanned_project_skus = set()
if "delivery_list_warning_acknowledged" not in st.session_state:
    st.session_state.delivery_list_warning_acknowledged = False
if "project_workbook_warning_acknowledged" not in st.session_state:
    st.session_state.project_workbook_warning_acknowledged = False
if "last_scan_status" not in st.session_state:
    st.session_state.last_scan_status = ""
if "delivery_list_search_text" not in st.session_state:
    st.session_state.delivery_list_search_text = ""
if "delivery_list_search_results" not in st.session_state:
    st.session_state.delivery_list_search_results = []
if "selected_delivery_list_display" not in st.session_state:
    st.session_state.selected_delivery_list_display = ""
if "list_orders_root" not in st.session_state:
    st.session_state.list_orders_root = load_saved_list_orders_root()

# ==================================================
# Core Scanner Logic
# ==================================================
def clean_sku(raw_sku: str) -> str:
    sku_str = raw_sku.strip()
    if sku_str.startswith("1 ") or sku_str.startswith("1\t"):
        sku_str = sku_str[2:].strip()
    elif re.match(r"^1\s+", sku_str):
        sku_str = re.sub(r"^1\s+", "", sku_str)
    cleaned = re.sub(r"[^A-Za-z0-9._#:/\\-]", "", sku_str)
    return cleaned.upper()

def is_eligible_sku(sku: str) -> bool:
    if not sku or len(sku) not in {5, 6}:
        return False
    if sku[0].isalpha():
        return False
    if "I" in sku or "O" in sku:
        return False
    return True

def load_master_balance_cache() -> None:
    st.session_state.master_balance_cache = {}
    st.session_state.master_balance_cache_loaded = False
    
    path = Path(st.session_state.master_workbook_path)
    if not path or not path.exists():
        st.session_state.master_balance_cache_loaded = True
        return

    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        if "Transaction Log" in wb.sheetnames:
            ws = wb["Transaction Log"]
            
            headers = []
            for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
                headers = list(row)
                break
            
            if headers and "SKU" in headers and "Quantity Change" in headers:
                sku_idx = headers.index("SKU")
                qty_idx = headers.index("Quantity Change")
                
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if len(row) > max(sku_idx, qty_idx):
                        sku = row[sku_idx]
                        qty = row[qty_idx]
                        if sku is not None and qty is not None:
                            sku_str = str(sku).strip().upper()
                            try:
                                qty_val = int(qty)
                                st.session_state.master_balance_cache[sku_str] = st.session_state.master_balance_cache.get(sku_str, 0) + qty_val
                            except (ValueError, TypeError):
                                pass
        wb.close()
        st.session_state.master_balance_cache_loaded = True
    except Exception as e:
        st.session_state.master_balance_cache = {}
        st.session_state.master_balance_cache_loaded = False

def current_balance_for_sku(sku: str) -> int:
    balance = st.session_state.master_balance_cache.get(sku, 0)
    for item in st.session_state.scans:
        if item["sku"] == sku:
            balance += item["quantity_change"]
    return balance

def scan_status_and_notes(movement: str, balance_before_scan: int) -> tuple[str, str]:
    if movement == "IN" and balance_before_scan > 0:
        balance_after = balance_before_scan + 1
        return (
            "Duplicate: already in studio",
            f"Existing balance before scan: {balance_before_scan} | Will be {balance_after} in studio now.",
        )

    if movement == "OUT" and balance_before_scan <= 0:
        return "Warning: not currently in studio", ""

    if movement == "OUT" and balance_before_scan > 1:
        balance_after = balance_before_scan - 1
        return (
            "Resolved: scanned out duplicate",
            f"Existing duplicate balance before scan: {balance_before_scan} | Will be {balance_after} in studio now.",
        )

    return "OK", ""

def detect_sku_column(ws) -> int | None:
    preferred_headers = {"sku", "skus", "product sku", "product skus", "su/product", "su product", "item sku", "style sku"}
    fallback_headers = {"product", "item", "style"}

    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 25)):
        for cell in row:
            value = "" if cell.value is None else str(cell.value).strip().lower()
            normalized = " ".join(value.split())
            if normalized in preferred_headers:
                return cell.column

    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 25)):
        for cell in row:
            value = "" if cell.value is None else str(cell.value).strip().lower()
            normalized = " ".join(value.split())
            if normalized in fallback_headers:
                return cell.column
    return None

def detect_pulled_column(ws) -> int | None:
    preferred_headers = {"pulled", "pull", "pulled?", "pulled category", "pull?", "status"}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 25)):
        for cell in row:
            value = "" if cell.value is None else str(cell.value).strip().lower()
            normalized = " ".join(value.split())
            if normalized in preferred_headers:
                return cell.column
    return None

def is_row_highlighted(row) -> bool:
    for cell in row:
        fill = cell.fill
        if fill and fill.fill_type and fill.fill_type not in {"none", None}:
            color = fill.start_color
            if color and color.rgb:
                rgb_str = str(color.rgb).upper()
                if rgb_str not in {"00000000", "FFFFFFFF", "SYSTEMUNSPECIFIED"}:
                    return True
    return False

def load_delivery_list_reference() -> None:
    st.session_state.delivery_list_skus = set()
    st.session_state.delivery_list_source = ""
    st.session_state.previously_scanned_project_skus = set()

    path = Path(st.session_state.project_workbook_path)
    if not path or not path.exists():
        return

    try:
        wb = load_workbook(path, data_only=True)
        if "List" in wb.sheetnames:
            ws = wb["List"]
        else:
            ws = wb.worksheets[0]

        st.session_state.delivery_list_source = ws.title
        sku_column_index = detect_sku_column(ws)
        pulled_column_index = detect_pulled_column(ws)

        if sku_column_index:
            for row in ws.iter_rows(min_row=2):
                if is_row_highlighted(row):
                    continue
                if pulled_column_index:
                    pulled_val = row[pulled_column_index - 1].value if len(row) >= pulled_column_index else None
                    pulled_str = str(pulled_val).strip().upper() if pulled_val is not None else ""
                    if pulled_str != "X":
                        continue

                sku_val = row[sku_column_index - 1].value if len(row) >= sku_column_index else None
                cleaned = clean_sku(str(sku_val)) if sku_val is not None else ""
                if is_eligible_sku(cleaned):
                    st.session_state.delivery_list_skus.add(cleaned)

        if not st.session_state.delivery_list_skus:
            # Fallback
            for row in ws.iter_rows():
                if is_row_highlighted(row):
                    continue
                for cell in row:
                    if cell.value is None:
                        continue
                    cleaned = clean_sku(str(cell.value))
                    if is_eligible_sku(cleaned):
                        st.session_state.delivery_list_skus.add(cleaned)

        st.session_state.previously_scanned_project_skus = scanned_skus_in_workbook(wb)
        wb.close()
    except Exception as e:
        st.session_state.delivery_list_skus = set()
        st.session_state.delivery_list_source = ""
        st.session_state.previously_scanned_project_skus = set()

def scanned_skus_in_workbook(wb) -> set[str]:
    scanned = set()
    for sheet in wb.worksheets:
        if not is_scan_sheet(sheet.title):
            continue

        header_row = None
        sku_column = None

        for row in sheet.iter_rows():
            values = [cell.value for cell in row]
            if "SKU" in values:
                header_row = row[0].row
                sku_column = values.index("SKU") + 1
                break

        if not header_row or not sku_column:
            continue

        for row_index in range(header_row + 1, sheet.max_row + 1):
            value = sheet.cell(row_index, sku_column).value
            if value:
                cleaned = clean_sku(str(value))
                if cleaned:
                    scanned.add(cleaned)
    return scanned

def is_scan_sheet(sheet_name: str) -> bool:
    return (
        sheet_name.startswith("Scan IN ")
        or sheet_name.startswith("Scan OUT ")
        or sheet_name.startswith("Scan ")
    )

def delivery_list_verification_status(sku: str) -> tuple[str, str]:
    if not st.session_state.project_workbook_path:
        return (
            "Warning: delivery list not selected",
            "SKU could not be verified because no delivery list workbook was selected.",
        )

    if not st.session_state.delivery_list_skus:
        load_delivery_list_reference()

    if not st.session_state.delivery_list_skus:
        return (
            "Warning: delivery list unavailable",
            "SKU could not be verified because no SKUs were detected on the first/List sheet.",
        )

    if sku not in st.session_state.delivery_list_skus:
        return (
            "Warning: not on delivery list",
            f"SKU not found on delivery list sheet '{st.session_state.delivery_list_source}'. Flag for reconciliation.",
        )

    return "OK", ""

def combine_status(primary_status: str, secondary_status: str) -> str:
    if not secondary_status or secondary_status == "OK":
        return primary_status
    if primary_status == "OK":
        return secondary_status
    return f"{primary_status}; {secondary_status}"

def combine_notes(primary_notes: str, secondary_notes: str) -> str:
    notes = [note for note in [primary_notes, secondary_notes] if note]
    return " | ".join(notes)

def handle_scan_callback():
    raw_input = st.session_state.sku_input
    st.session_state.sku_input = ""  # Clear input instantly
    
    if not raw_input.strip():
        st.session_state.last_scan_status = "Empty scan ignored."
        return

    user = st.session_state.current_user
    if user == "Select user" or not user:
        st.session_state.last_scan_status = "⚠️ User required before scanning!"
        return

    # Check invalid spaces
    parts = re.split(r"[;,]", raw_input)
    raw_skus = [part.strip() for part in parts if part.strip()]
    
    pre_cleaned_skus = []
    has_invalid_space = False
    for sku_val in raw_skus:
        sku_str = sku_val.strip()
        if sku_str.startswith("1 ") or sku_str.startswith("1\t"):
            sku_str = sku_str[2:].strip()
        elif re.match(r"^1\s+", sku_str):
            sku_str = re.sub(r"^1\s+", "", sku_str)

        if re.search(r"\s", sku_str):
            has_invalid_space = True
        pre_cleaned_skus.append(sku_str)

    if has_invalid_space:
        st.session_state.last_scan_status = "⚠️ Spaces are not allowed in SKU scans!"
        return

    # Warm cache if needed
    if not st.session_state.master_balance_cache_loaded:
        load_master_balance_cache()

    added_count = 0
    movement = st.session_state.movement

    for raw_sku in raw_skus:
        sku = clean_sku(raw_sku)

        if not is_eligible_sku(sku):
            st.session_state.last_scan_status = f"⚠️ Invalid SKU format: {sku or raw_sku}. Must be 5-6 chars, not start with letter, no I/O."
            continue

        if movement == "IN":
            already_scanned_in_session = any(item["sku"] == sku and item["movement"] == "IN" for item in st.session_state.scans)
            if already_scanned_in_session:
                st.session_state.last_scan_status = f"⚠️ SKU '{sku}' already scanned IN this session."
                # We append anyway per warning confirmation in scanner.py, but in web app we record it with status
                # Or prompt user. We can just add it and note the double scan status.

        quantity_change = 1 if movement == "IN" else -1
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        balance_before_scan = current_balance_for_sku(sku)
        status, notes = scan_status_and_notes(movement, balance_before_scan)

        delivery_status, delivery_notes = delivery_list_verification_status(sku)
        status = combine_status(status, delivery_status)
        notes = combine_notes(notes, delivery_notes)

        item = {
            "timestamp": timestamp,
            "user": user,
            "sku": sku,
            "movement": movement,
            "quantity_change": quantity_change,
            "status": status,
            "notes": notes,
        }
        st.session_state.scans.append(item)
        added_count += 1

    if added_count > 0:
        st.session_state.last_scan_status = f"✅ Added {added_count} SKU(s)."
        save_recovery_state()

# ==================================================
# Save & Rebuild Logic
# ==================================================
def load_or_create_workbook(path: Path) -> Workbook:
    if path.exists():
        return load_workbook(path)
    wb = Workbook()
    if wb.active.title == "Sheet":
        wb.remove(wb.active)
    return wb

def safe_save_workbook(wb, path: Path) -> None:
    temp_path = path.parent / f"{path.stem}.tmp{path.suffix}"
    backup_path = path.parent / f"{path.stem}.bak{path.suffix}"

    temp_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(temp_path)

    try:
        test_wb = load_workbook(temp_path, read_only=True)
        test_wb.close()
    except Exception as e:
        if temp_path.exists():
            temp_path.unlink()
        raise RuntimeError(f"Integrity check failed for saved temporary file: {e}")

    if path.exists():
        try:
            if backup_path.exists():
                backup_path.unlink()
            path.rename(backup_path)
        except Exception as e:
            if temp_path.exists():
                temp_path.unlink()
            raise RuntimeError(f"Could not backup existing workbook: {e}")

    try:
        temp_path.rename(path)
    except Exception as e:
        if backup_path.exists() and not path.exists():
            backup_path.rename(path)
        raise RuntimeError(f"Could not rename temporary file to final path: {e}")

    if backup_path.exists():
        try:
            backup_path.unlink()
        except Exception:
            pass

def position_summary_before_scan_sheets(wb) -> None:
    if "Summary" not in wb.sheetnames:
        return
    summary_sheet = wb["Summary"]
    wb._sheets.remove(summary_sheet)
    scan_indexes = [index for index, sheet in enumerate(wb._sheets) if is_scan_sheet(sheet.title)]
    insert_at = min(scan_indexes) if scan_indexes else 0
    wb._sheets.insert(insert_at, summary_sheet)

def workbook_net_quantity_change(wb) -> int:
    net_quantity_change = 0
    for sheet in wb.worksheets:
        if not is_scan_sheet(sheet.title):
            continue

        header_row = None
        quantity_column = None

        for row in sheet.iter_rows():
            values = [cell.value for cell in row]
            if "Quantity Change" in values:
                header_row = row[0].row
                quantity_column = values.index("Quantity Change") + 1
                break

        if not header_row or not quantity_column:
            continue

        for row_index in range(header_row + 1, sheet.max_row + 1):
            value = sheet.cell(row_index, quantity_column).value
            if isinstance(value, int):
                net_quantity_change += value
    return net_quantity_change

def remove_summary_history_log(ws) -> None:
    for row_index in range(1, ws.max_row + 1):
        if ws.cell(row_index, 1).value == "Session History Log":
            ws.delete_rows(row_index, ws.max_row - row_index + 1)
            return

def rebuild_summary_history_log(ws) -> None:
    headers = [ws.cell(1, column_index).value for column_index in range(1, ws.max_column + 1)]
    column_map = {header: index + 1 for index, header in enumerate(headers) if header}

    required_columns = ["Session Saved", "Sheet", "User", "Movement", "Total Scans", "Session Net Quantity Change"]
    if not all(column in column_map for column in required_columns):
        return

    log_rows = []
    for row_index in range(2, ws.max_row + 1):
        session_saved = ws.cell(row_index, column_map["Session Saved"]).value
        if not session_saved:
            continue

        sheet = ws.cell(row_index, column_map["Sheet"]).value
        user = ws.cell(row_index, column_map["User"]).value or "Unassigned"
        movement = ws.cell(row_index, column_map["Movement"]).value or ""
        total_scans = ws.cell(row_index, column_map["Total Scans"]).value
        net_change = ws.cell(row_index, column_map["Session Net Quantity Change"]).value

        timestamp_text = str(session_saved)
        if " " in timestamp_text:
            action_date, action_time = timestamp_text.split(" ", 1)
        else:
            action_date, action_time = timestamp_text, ""

        action = f"Scanned {movement}" if movement else "Scan Session Saved"
        log_rows.append([action, action_date, action_time, user, sheet, movement, total_scans, net_change])

    if not log_rows:
        return

    ws.append([])
    ws.append(["Session History Log"])
    ws.append(["Action", "Date", "Time", "User", "Sheet", "Movement", "Total Scans", "Session Net Quantity Change"])
    for log_row in log_rows:
        ws.append(log_row)

def write_scan_sheet(ws) -> None:
    ws.append(["Saved", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws.append(["Scanner App Version", APP_VERSION])
    ws.append(["Scan Direction", f"SCANNED {st.session_state.movement}"])
    ws.append(["Session User", st.session_state.current_user])
    ws.append(["Total scans", len(st.session_state.scans)])
    ws.append(["Unique SKUs", len(set(item["sku"] for item in st.session_state.scans))])

    if st.session_state.delivery_list_skus:
        scanned_skus = {item["sku"] for item in st.session_state.scans}
        missing_skus = sorted(list(st.session_state.delivery_list_skus - (st.session_state.previously_scanned_project_skus | scanned_skus)))
        if missing_skus:
            ws.append(["Delivery List Status", "ALERT: Not all expected SKUs were scanned in!"])
            ws.append(["Unscanned SKUs", ", ".join(missing_skus)])
        else:
            ws.append(["Delivery List Status", "All expected SKUs successfully scanned in."])

    ws.append([])
    ws.append(["Timestamp", "User", "SKU", "Movement", "Quantity Change", "Status", "Notes"])

    for item in st.session_state.scans:
        ws.append([
            item["timestamp"],
            item["user"],
            item["sku"],
            item["movement"],
            item["quantity_change"],
            item["status"],
            item["notes"],
        ])
    format_sheet(ws)

def write_or_update_project_summary_sheet(wb, saved_sheet_name: str) -> None:
    if "Summary" in wb.sheetnames:
        ws = wb["Summary"]
    else:
        ws = wb.create_sheet("Summary", 0)

    summary_headers = [
        "Session Saved", "Sheet", "User", "Movement", "Total Scans", "Unique SKUs",
        "Session Net Quantity Change", "Project Net Quantity Change", "Unscanned SKUs",
        "Master Inventory Workbook", "App Version"
    ]

    if ws.max_row == 0 or ws.cell(1, 1).value != "Session Saved":
        ws.delete_rows(1, ws.max_row)
        ws.append(summary_headers)
    else:
        for column_index, header in enumerate(summary_headers, start=1):
            ws.cell(1, column_index, header)

    remove_summary_history_log(ws)

    missing_skus = []
    if st.session_state.delivery_list_skus:
        scanned_skus = {item["sku"] for item in st.session_state.scans}
        missing_skus = sorted(list(st.session_state.delivery_list_skus - (st.session_state.previously_scanned_project_skus | scanned_skus)))
    missing_skus_str = ", ".join(missing_skus) if missing_skus else "None"

    saved_timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws.append([
        saved_timestamp,
        saved_sheet_name,
        st.session_state.current_user,
        st.session_state.movement,
        len(st.session_state.scans),
        len(set(item["sku"] for item in st.session_state.scans)),
        sum(item["quantity_change"] for item in st.session_state.scans),
        workbook_net_quantity_change(wb),
        missing_skus_str,
        st.session_state.master_workbook_path,
        APP_VERSION,
    ])

    rebuild_summary_history_log(ws)
    format_sheet(ws)

def format_project_workbook_path_display(path_value: object) -> str:
    if not path_value:
        return ""
    path_text = str(path_value).strip()
    if not path_text:
        return ""
    parts = [part for part in re.split(r"[\\/]+", path_text) if part]
    for index, part in enumerate(parts):
        if re.match(r"^\d{1,2}\s*-\s*[A-Za-z]+", part):
            return "\\".join(parts[index:])
    return parts[-1] if parts else path_text

def append_master_transactions(ws, project_sheet_name: str) -> None:
    headers = [
        "Transaction ID", "Timestamp", "Date", "Time", "User", "SKU", "Movement",
        "Quantity Change", "Status", "Notes", "Delivery List", "Project Sheet",
        "Delivery List Location", "App Version"
    ]

    if ws.max_row == 0 or ws.cell(1, 1).value != "Transaction ID":
        ws.delete_rows(1, ws.max_row)
        ws.append(headers)

    p_workbook = Path(st.session_state.project_workbook_path)
    delivery_list = p_workbook.name if st.session_state.project_workbook_path else ""
    delivery_list_location = str(p_workbook.parent) if st.session_state.project_workbook_path else ""

    for item in st.session_state.scans:
        timestamp_text = item["timestamp"]
        if " " in timestamp_text:
            action_date, action_time = timestamp_text.split(" ", 1)
        else:
            action_date, action_time = timestamp_text, ""

        transaction_id = f"{timestamp_text}-{item['user']}-{item['sku']}-{item['movement']}-{ws.max_row + 1}"

        row_values = [
            transaction_id,
            timestamp_text,
            action_date,
            action_time,
            item["user"],
            item["sku"],
            item["movement"],
            item["quantity_change"],
            item["status"],
            item["notes"],
            delivery_list,
            project_sheet_name,
            delivery_list_location,
            APP_VERSION,
        ]

        ws.insert_rows(2)
        for column_index, value in enumerate(row_values, start=1):
            ws.cell(row=2, column=column_index, value=value)

def start_of_current_week() -> datetime:
    today = datetime.now()
    return datetime(today.year, today.month, today.day) - timedelta(days=today.weekday())

def parse_timestamp(value: object) -> datetime | None:
    try:
        return datetime.strptime(str(value), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None

def timestamp_sort_key(value: object) -> datetime:
    try:
        return datetime.strptime(str(value), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return datetime.min

def inventory_age_note(first_in_timestamp: object) -> str:
    if not first_in_timestamp:
        return ""
    try:
        first_in = datetime.strptime(str(first_in_timestamp), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return ""
    days_in_studio = (datetime.now() - first_in).days
    if days_in_studio >= AGING_ALERT_DAYS:
        return f"In studio for {days_in_studio} days"
    return ""

def sort_current_inventory_rows(rows: list[list[object]]) -> list[list[object]]:
    sort_choice = st.session_state.inventory_sort
    if sort_choice == "Last Updated":
        return sorted(rows, key=lambda row: timestamp_sort_key(row[1]))
    if sort_choice == "Last Project Workbook":
        return sorted(rows, key=lambda row: (str(row[3]).lower(), timestamp_sort_key(row[1])))
    return sorted(rows, key=lambda row: str(row[0]).lower())

def rebuild_current_inventory(transaction_ws, current_ws) -> None:
    current_ws.delete_rows(1, current_ws.max_row)

    headers = [transaction_ws.cell(1, column_index).value for column_index in range(1, transaction_ws.max_column + 1)]
    column_map = {header: index + 1 for index, header in enumerate(headers) if header}

    required_columns = ["Timestamp", "User", "SKU", "Movement", "Quantity Change"]
    if not all(column in column_map for column in required_columns):
        return

    totals = {}
    scanned_in_this_week = 0
    scanned_out_this_week = 0
    week_start = start_of_current_week()

    delivery_list_col = column_map.get("Delivery List") or column_map.get("Project Workbook")
    delivery_list_loc_col = column_map.get("Delivery List Location")

    for row_index in range(transaction_ws.max_row, 1, -1):
        sku = transaction_ws.cell(row_index, column_map["SKU"]).value
        quantity_change = transaction_ws.cell(row_index, column_map["Quantity Change"]).value

        if not sku or not isinstance(quantity_change, int):
            continue

        sku = str(sku).strip().upper()
        movement = transaction_ws.cell(row_index, column_map["Movement"]).value or ""
        user = transaction_ws.cell(row_index, column_map["User"]).value or "Unassigned"
        timestamp = transaction_ws.cell(row_index, column_map["Timestamp"]).value or ""
        project_workbook = transaction_ws.cell(row_index, delivery_list_col).value or "" if delivery_list_col else ""
        project_location = transaction_ws.cell(row_index, delivery_list_loc_col).value or "" if delivery_list_loc_col else ""
        project_sheet = transaction_ws.cell(row_index, column_map["Project Sheet"]).value or ""
        row_note = transaction_ws.cell(row_index, column_map["Notes"]).value if column_map.get("Notes") else ""

        transaction_datetime = parse_timestamp(timestamp)
        if transaction_datetime and transaction_datetime >= week_start:
            if quantity_change > 0 or movement in {"IN", "CORRECTION_ADD"}:
                scanned_in_this_week += abs(quantity_change)
            elif quantity_change < 0 or movement in {"OUT", "CORRECTION_REMOVE", "MANUAL_REMOVE"}:
                scanned_out_this_week += abs(quantity_change)

        if sku not in totals:
            totals[sku] = {
                "in": 0,
                "out": 0,
                "net": 0,
                "first_in_timestamp": "",
                "last_action": "",
                "last_updated": "",
                "last_user": "",
                "last_project_workbook": "",
                "last_project_sheet": "",
                "last_project_location": "",
                "last_note": "",
                "users": set(),
                "projects": set(),
            }

        if quantity_change > 0 or movement in {"IN", "CORRECTION_ADD"}:
            totals[sku]["in"] += abs(quantity_change)
            if not totals[sku]["first_in_timestamp"]:
                totals[sku]["first_in_timestamp"] = timestamp
        elif quantity_change < 0 or movement in {"OUT", "CORRECTION_REMOVE", "MANUAL_REMOVE"}:
            totals[sku]["out"] += abs(quantity_change)
        elif movement == "DATE_ADJUST_IN":
            totals[sku]["first_in_timestamp"] = timestamp

        totals[sku]["net"] += quantity_change

        if movement == "NOTE":
            totals[sku]["last_action"] = "Note Added"
        elif movement == "MANUAL_REMOVE":
            totals[sku]["last_action"] = "Manual Removal"
        elif movement in {"CORRECTION_ADD", "CORRECTION_REMOVE"}:
            totals[sku]["last_action"] = "Correction"
        elif movement in {"DATE_ADJUST_IN", "DATE_ADJUST_OUT"}:
            totals[sku]["last_action"] = "Scan Date Adjusted"
        else:
            totals[sku]["last_action"] = f"Scanned {movement}" if movement else "Scan"

        totals[sku]["last_updated"] = timestamp
        totals[sku]["last_user"] = user
        totals[sku]["last_project_workbook"] = project_workbook
        totals[sku]["last_project_sheet"] = project_sheet
        totals[sku]["last_project_location"] = project_location
        totals[sku]["users"].add(str(user))

        if row_note:
            totals[sku]["last_note"] = str(row_note)

        if project_workbook:
            totals[sku]["projects"].add(str(project_workbook))

    current_inventory_rows = []
    duplicate_count = 0
    aging_count = 0

    for sku, values in totals.items():
        if values["net"] <= 0:
            continue

        notes_parts = []
        if values["net"] > 1:
            duplicate_count += 1
            notes_parts.append(f"Duplicate in studio. Current balance: {values['net']}")

        age_note = inventory_age_note(values["first_in_timestamp"])
        if age_note:
            aging_count += 1
            notes_parts.append(age_note)

        if values["last_note"]:
            notes_parts.append(str(values["last_note"]))

        notes = " | ".join(notes_parts)
        current_inventory_rows.append([
            sku,
            values["last_updated"],
            values["last_user"],
            values["last_project_workbook"],
            values["last_project_sheet"],
            values.get("last_project_location", ""),
            notes,
        ])

    current_inventory_rows = sort_current_inventory_rows(current_inventory_rows)
    total_current_products = len(current_inventory_rows)
    net_change_this_week = scanned_in_this_week - scanned_out_this_week

    current_ws.append(["Current Inventory"])
    current_ws.append(["Updated", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    current_ws.append(["Scanner App Version", APP_VERSION])
    current_ws.append([])

    current_ws.append(["Inventory Summary"])
    current_ws.append(["Total Current Products", total_current_products])
    current_ws.append(["Duplicate SKU Alerts", duplicate_count])
    current_ws.append([f"Products In Studio {AGING_ALERT_DAYS}+ Days", aging_count])
    current_ws.append(["Products Scanned In This Week", scanned_in_this_week])
    current_ws.append(["Products Scanned Out This Week", scanned_out_this_week])
    current_ws.append(["Net Change This Week", net_change_this_week])
    current_ws.append([])

    current_ws.append([
        "SKU", "Last Updated", "Last User", "Last Delivery List",
        "Last Project Sheet", "Last Delivery List Location", "Notes"
    ])

    for row in current_inventory_rows:
        current_ws.append(row)

def create_or_update_admin_sheet(wb) -> None:
    sheet_name = "Admin & Review"
    current_time_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        found = False
        for r in range(1, 15):
            val = ws.cell(row=r, column=1).value
            if val == "Last App Update:":
                ws.cell(row=r, column=2, value=current_time_str)
                found = True
                break
        if not found:
            ws.cell(row=7, column=2, value=current_time_str)
    else:
        ws = wb.create_sheet(sheet_name)
        ws.views.sheetView[0].showGridLines = True

        title_fill = PatternFill("solid", fgColor="000000")
        title_font = Font(name="Segoe UI", size=16, bold=True, color="C8102E")
        title_align = Alignment(horizontal="center", vertical="center")
        section_fill = PatternFill("solid", fgColor="C8102E")
        section_font = Font(name="Segoe UI", size=12, bold=True, color="000000")
        alert_fill = PatternFill("solid", fgColor="F8D7DA")
        alert_font = Font(name="Segoe UI", size=10, bold=True, color="721C24")
        table_header_fill = PatternFill("solid", fgColor="E9ECEF")
        table_header_font = Font(name="Segoe UI", size=10, bold=True)
        bold_font = Font(name="Segoe UI", size=10, bold=True)
        normal_font = Font(name="Segoe UI", size=10)
        thin_border = Border(
            left=Side(style="thin", color="D3D3D3"),
            right=Side(style="thin", color="D3D3D3"),
            top=Side(style="thin", color="D3D3D3"),
            bottom=Side(style="thin", color="D3D3D3")
        )

        ws.merge_cells("A1:H1")
        ws.row_dimensions[1].height = 40
        ws["A1"] = "Admin & Review Dashboard"
        ws["A1"].font = title_font
        ws["A1"].fill = title_fill
        ws["A1"].alignment = title_align

        ws.merge_cells("A3:H3")
        ws.row_dimensions[3].height = 24
        ws["A3"] = "Workbook Info"
        ws["A3"].font = section_font
        ws["A3"].fill = section_fill
        ws["A3"].alignment = Alignment(vertical="center", indent=1)

        info_fields = [
            ("Workbook Name:", "Master Studio Inventory"),
            ("Purpose:", "Tracks current studio product inventory and scan transaction history"),
            ("Managed By:", "Product Scanner App"),
            ("Last App Update:", current_time_str),
            ("Notes Last Updated:", "")
        ]
        for idx, (label, val) in enumerate(info_fields, start=4):
            ws.row_dimensions[idx].height = 20
            ws.cell(row=idx, column=1, value=label).font = bold_font
            ws.cell(row=idx, column=2, value=val).font = normal_font
            ws.cell(row=idx, column=1).alignment = Alignment(horizontal="left", vertical="center")
            ws.cell(row=idx, column=2).alignment = Alignment(horizontal="left", vertical="center")

        ws.merge_cells("A10:H10")
        ws.row_dimensions[10].height = 24
        ws["A10"] = "Important Instructions"
        ws["A10"].font = section_font
        ws["A10"].fill = section_fill
        ws["A10"].alignment = Alignment(vertical="center", indent=1)

        instructions = [
            "1. Do not manually edit Current Inventory or Transaction Log.",
            "2. Use this Admin & Review sheet for notes, comments, and manual review items.",
            "3. Current Inventory and Transaction Log are managed by the Product Scanner app."
        ]
        for idx, inst in enumerate(instructions, start=11):
            ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=8)
            ws.row_dimensions[idx].height = 20
            cell = ws.cell(row=idx, column=1, value=inst)
            cell.font = alert_font
            cell.fill = alert_fill
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells("A15:H15")
        ws.row_dimensions[15].height = 24
        ws["A15"] = "Project Notes"
        ws["A15"].font = section_font
        ws["A15"].fill = section_fill
        ws["A15"].alignment = Alignment(vertical="center", indent=1)

        project_notes_headers = ["Date", "Project / MSM #", "Note Type", "Note", "Added By", "Status"]
        ws.row_dimensions[16].height = 22
        for col_idx, header in enumerate(project_notes_headers, start=1):
            cell = ws.cell(row=16, column=col_idx, value=header)
            cell.font = table_header_font
            cell.fill = table_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
        for r in range(17, 22):
            ws.row_dimensions[r].height = 20
            for c in range(1, 7):
                cell = ws.cell(row=r, column=c, value="")
                cell.font = normal_font
                cell.border = thin_border

        ws.merge_cells("A24:H24")
        ws.row_dimensions[24].height = 24
        ws["A24"] = "SKU Notes"
        ws["A24"].font = section_font
        ws["A24"].fill = section_fill
        ws["A24"].alignment = Alignment(vertical="center", indent=1)

        sku_notes_headers = ["Date", "SKU", "Product Description", "Note", "Added By", "Status"]
        ws.row_dimensions[25].height = 22
        for col_idx, header in enumerate(sku_notes_headers, start=1):
            cell = ws.cell(row=25, column=col_idx, value=header)
            cell.font = table_header_font
            cell.fill = table_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
        for r in range(26, 31):
            ws.row_dimensions[r].height = 20
            for c in range(1, 7):
                cell = ws.cell(row=r, column=c, value="")
                cell.font = normal_font
                cell.border = thin_border

        ws.merge_cells("A33:H33")
        ws.row_dimensions[33].height = 24
        ws["A33"] = "Manual Adjustment Review Queue"
        ws["A33"].font = section_font
        ws["A33"].fill = section_fill
        ws["A33"].alignment = Alignment(vertical="center", indent=1)

        adj_headers = ["Date", "SKU", "Issue", "Requested Adjustment", "Reason", "Requested By", "Reviewed By", "Status"]
        ws.row_dimensions[34].height = 22
        for col_idx, header in enumerate(adj_headers, start=1):
            cell = ws.cell(row=34, column=col_idx, value=header)
            cell.font = table_header_font
            cell.fill = table_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
        for r in range(35, 40):
            ws.row_dimensions[r].height = 20
            for c in range(1, 9):
                cell = ws.cell(row=r, column=c, value="")
                cell.font = normal_font
                cell.border = thin_border

        for column_cells in ws.columns:
            column_letter = get_column_letter(column_cells[0].column)
            ws.column_dimensions[column_letter].width = 20
        ws.column_dimensions["A"].width = 15
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions["D"].width = 30
        ws.column_dimensions["E"].width = 25
        ws.column_dimensions["F"].width = 18

def format_sheet(ws) -> None:
    if ws.title == "Admin & Review":
        return

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    aging_fill = PatternFill("solid", fgColor="FFF2CC")
    bold = Font(bold=True)

    header_values = {
        "Timestamp", "User", "SKU", "Movement", "Quantity Change", "Status", "Notes",
        "Session Saved", "Sheet", "Total Scans", "Unique SKUs", "Session User",
        "Session Net Quantity Change", "Project Net Quantity Change", "Delivery List",
        "Project Sheet", "Delivery List Location", "App Version", "Session History Log",
        "Inventory Summary", "Total Current Products", "Duplicate SKU Alerts",
        f"Products In Studio {AGING_ALERT_DAYS}+ Days", "Products Scanned In This Week",
        "Products Scanned Out This Week", "Net Change This Week", "Action", "Date",
        "Time", "Transaction ID", "Transaction Log", "Current Inventory", "Last Updated",
        "Last User", "Last Delivery List", "Last Project Sheet", "Last Delivery List Location",
        "Delivery List Status", "Unscanned SKUs"
    }

    for row in ws.iter_rows():
        for cell in row:
            if cell.row == 1 or cell.value in header_values:
                cell.font = bold
                cell.fill = header_fill

    if ws.title == "Current Inventory":
        for row in ws.iter_rows(min_row=14):
            notes_cell = row[6] if len(row) >= 7 else None
            if notes_cell and notes_cell.value and "In studio for" in str(notes_cell.value):
                for cell in row:
                    cell.fill = aging_fill

    for column_cells in ws.columns:
        length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            length = max(length, len(value))
        ws.column_dimensions[column_letter].width = min(max(length + 2, 12), 48)

    if ws.title == "Summary":
        ws.freeze_panes = "A2"
    elif ws.title == "Transaction Log":
        ws.freeze_panes = "A2"
    elif ws.title == "Current Inventory":
        ws.freeze_panes = "A14"
    else:
        ws.freeze_panes = "A8"

def write_or_update_master_inventory_workbook(wb, project_sheet_name: str) -> None:
    create_or_update_admin_sheet(wb)

    transaction_ws = load_or_create_workbook_sheet(wb, "Transaction Log")
    current_ws = load_or_create_workbook_sheet(wb, "Current Inventory")

    transaction_ws.protection.sheet = False
    current_ws.protection.sheet = False

    append_master_transactions(transaction_ws, project_sheet_name)
    rebuild_current_inventory(transaction_ws, current_ws)

    format_sheet(transaction_ws)
    format_sheet(current_ws)

    transaction_ws.protection.sheet = True
    current_ws.protection.sheet = True

    sheets_order = ["Admin & Review", "Current Inventory", "Transaction Log"]
    ordered_sheets = []
    for name in sheets_order:
        if name in wb.sheetnames:
            ordered_sheets.append(wb[name])
    for sheet in wb._sheets:
        if sheet not in ordered_sheets:
            ordered_sheets.append(sheet)
    wb._sheets = ordered_sheets

    if "Admin & Review" in wb.sheetnames:
        wb.active = wb.sheetnames.index("Admin & Review")

def load_or_create_workbook_sheet(wb, name: str):
    if name in wb.sheetnames:
        return wb[name]
    return wb.create_sheet(name)

def save_session_logic(sheet_name_val: str) -> tuple[bool, str]:
    if not st.session_state.scans:
        return False, "Scan at least one SKU before saving."

    if not st.session_state.project_workbook_path:
        return False, "Project workbook path must be selected/entered before saving."

    master_path = Path(st.session_state.master_workbook_path)
    if not st.session_state.master_workbook_path or not master_path.exists():
        return False, "Master Inventory path must be set and exist."

    # Validate missing delivery list SKUs
    missing_skus = []
    if st.session_state.delivery_list_skus:
        scanned_skus = {item["sku"] for item in st.session_state.scans}
        missing_skus = sorted(list(st.session_state.delivery_list_skus - (st.session_state.previously_scanned_project_skus | scanned_skus)))

    sheet_name = safe_sheet_name(sheet_name_val.strip() or f"Scan {st.session_state.movement} " + datetime.now().strftime("%Y-%m-%d %H%M"))
    project_saved_successfully = False
    backup_project_path = None
    project_wb = None
    project_path = Path(st.session_state.project_workbook_path)

    # 1. Save Project Workbook
    try:
        project_wb = load_or_create_workbook(project_path)
        sheet_name = unique_sheet_name(project_wb, sheet_name)
        ws = project_wb.create_sheet(title=sheet_name)

        write_scan_sheet(ws)
        write_or_update_project_summary_sheet(project_wb, sheet_name)
        position_summary_before_scan_sheets(project_wb)

        project_wb.active = 0
        safe_save_workbook(project_wb, project_path)
        project_saved_successfully = True
    except Exception as project_exc:
        downloads_dir = Path.home() / "Downloads"
        if not downloads_dir.exists():
            downloads_dir = Path.home()

        orig_name = project_path.name or "delivery_list.xlsx"
        orig_stem = orig_name[:-5] if orig_name.endswith(".xlsx") else orig_name
        backup_project_path = downloads_dir / f"{orig_stem}_Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        try:
            if project_wb is None:
                project_wb = Workbook()
                if project_wb.active.title == "Sheet":
                    project_wb.remove(project_wb.active)

                ws = project_wb.create_sheet(title=sheet_name)
                write_scan_sheet(ws)
                write_or_update_project_summary_sheet(project_wb, sheet_name)
                position_summary_before_scan_sheets(project_wb)

            safe_save_workbook(project_wb, backup_project_path)

        except Exception as backup_exc:
            return False, (
                "Critical Save Failure: Could not save project session or failsafe backup!\n"
                f"Primary: {project_exc}\n"
                f"Backup: {backup_exc}"
            )

    # 2. Save Master Inventory
    try:
        master_wb = load_or_create_workbook(master_path)
        write_or_update_master_inventory_workbook(master_wb, sheet_name)
        safe_save_workbook(master_wb, master_path)
        load_master_balance_cache()
    except Exception as exc:
        return False, f"Master Save Failed: Could not update the master inventory.\n\n{exc}"

    count = len(st.session_state.scans)
    st.session_state.scans = []
    clear_recovery_state()

    # Reset project workbook reference
    st.session_state.project_workbook_path = ""
    st.session_state.delivery_list_skus = set()
    st.session_state.delivery_list_source = ""
    st.session_state.previously_scanned_project_skus = set()
    st.session_state.delivery_list_warning_acknowledged = False
    st.session_state.project_workbook_warning_acknowledged = False

    # Reset sheet name
    st.session_state.sheet_name = f"Scan IN " + datetime.now().strftime("%Y-%m-%d %H%M")

    msg = f"Saved {count} scans to project sheet '{sheet_name}' and updated master inventory."
    if not project_saved_successfully:
        msg = f"Delivery list locked! Backup saved to Downloads as: {backup_project_path.name}. Updated master inventory successfully."
    if missing_skus:
        msg += f"\n\nNote: The following expected SKUs were not scanned: {', '.join(missing_skus)}"
    return True, msg

def unique_sheet_name(wb, base_name: str) -> str:
    base_name = base_name[:31]
    if base_name not in wb.sheetnames:
        return base_name
    for i in range(2, 1000):
        suffix = f" {i}"
        candidate = f"{base_name[:31 - len(suffix)]}{suffix}"
        if candidate not in wb.sheetnames:
            return candidate
    raise ValueError("Could not create a unique sheet name.")

def safe_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[:\\/?*\[\]]", "-", name).strip()
    return cleaned[:31] or "Scan Session"

def delete_scan_by_index(index: int):
    if 0 <= index < len(st.session_state.scans):
        st.session_state.scans.pop(index)
        save_recovery_state()

def undo_last_scan():
    if st.session_state.scans:
        removed = st.session_state.scans.pop()
        save_recovery_state()
        return f"Undid scan for SKU: {removed['sku']}"
    return "Nothing to undo."

# ==================================================
# Streamlit Rendering
# ==================================================
st.title("🏷️ Studio SKU Scanner")
st.caption(f"v{APP_VERSION} | Real-time project SKU check-in/out and master studio sync.")

# Recovery Dialog / Banner
if RECOVERY_FILE_PATH.exists() and not st.session_state.get("recovery_checked", False):
    try:
        with open(RECOVERY_FILE_PATH, "r", encoding="utf-8") as f:
            rec_data = json.load(f)
        items = rec_data.get("items", [])
        last_updated = rec_data.get("last_updated_at", "unknown")
        
        st.info(f"💾 Unfinished session found from **{last_updated}** containing **{len(items)}** scans.")
        col_rec1, col_rec2 = st.columns(2)
        with col_rec1:
            if st.button("Restore Scan Session", use_container_width=True):
                st.session_state.scans = items
                st.session_state.project_workbook_path = rec_data.get("project_workbook_path", "")
                st.session_state.master_workbook_path = rec_data.get("master_workbook_path", "")
                st.session_state.movement = rec_data.get("movement", "IN")
                st.session_state.current_user = rec_data.get("user", "Select user")
                st.session_state.sheet_name = rec_data.get("sheet_name", "")
                st.session_state.recovery_checked = True
                load_delivery_list_reference()
                load_master_balance_cache()
                st.success("Session restored successfully!")
                st.rerun()
        with col_rec2:
            if st.button("Dismiss & Start Fresh", use_container_width=True):
                clear_recovery_state()
                st.session_state.recovery_checked = True
                st.rerun()
    except Exception:
        clear_recovery_state()
        st.session_state.recovery_checked = True

# Top Controls: User Selector
st.subheader("👤 User Configuration")
col_user1, col_user2 = st.columns([2, 1])
with col_user1:
    user_idx = 0
    if st.session_state.current_user in st.session_state.user_options:
        user_idx = st.session_state.user_options.index(st.session_state.current_user)
    elif st.session_state.current_user != "Select user":
        st.session_state.user_options.append(st.session_state.current_user)
        user_idx = len(st.session_state.user_options) - 1

    selected_user = st.selectbox(
        "Select Active User:",
        options=["Select user"] + st.session_state.user_options,
        index=user_idx + 1 if st.session_state.current_user != "Select user" else 0
    )
    if selected_user != st.session_state.current_user:
        st.session_state.current_user = selected_user
        save_recovery_state()
with col_user2:
    with st.expander("Manage User List"):
        new_u = st.text_input("Add User Name:")
        if st.button("Add User"):
            new_u_clean = new_u.strip()
            if new_u_clean and new_u_clean not in st.session_state.user_options:
                st.session_state.user_options.append(new_u_clean)
                save_app_config(
                    st.session_state.master_workbook_path,
                    st.session_state.user_options,
                    st.session_state.inventory_sort
                )
                st.success(f"Added {new_u_clean}")
                st.rerun()
        
        remove_u = st.selectbox("Remove User Name:", options=[""] + [u for u in st.session_state.user_options if u != "Unassigned"])
        if st.button("Remove User"):
            if remove_u and remove_u in st.session_state.user_options:
                st.session_state.user_options.remove(remove_u)
                if st.session_state.current_user == remove_u:
                    st.session_state.current_user = "Select user"
                save_app_config(
                    st.session_state.master_workbook_path,
                    st.session_state.user_options,
                    st.session_state.inventory_sort
                )
                st.success(f"Removed {remove_u}")
                st.rerun()

st.divider()

# Workbooks & Options
col_left, col_right = st.columns(2)

with col_left:
    st.subheader("📂 Active Workbooks")
    with st.expander("Delivery List Search Folder"):
        list_root_input = st.text_input(
        "List Orders Root Folder:",
        value=st.session_state.list_orders_root,
        placeholder=r"M:\Stock Request\Logistics\List orders",
        help="This is the folder the app searches for delivery list workbooks."
    )

    if list_root_input != st.session_state.list_orders_root:
        st.session_state.list_orders_root = list_root_input
        st.session_state.delivery_list_search_results = []

        save_app_config(
            st.session_state.master_workbook_path,
            st.session_state.user_options,
            st.session_state.inventory_sort,
            st.session_state.list_orders_root,
        )

    root_path = Path(st.session_state.list_orders_root)

    if root_path.exists():
        st.success("Folder found.")
    else:
        st.error("Folder not found or not accessible from this computer.")

    st.caption(f"Current search folder: {st.session_state.list_orders_root}")
    st.markdown("### Delivery List Workbook")

    delivery_search = st.text_input(
        "Search delivery lists by MSM, project name, or file name:",
        value=st.session_state.delivery_list_search_text,
        placeholder="Example: MSM12345, project name, or part of file name",
        help="Searches the shared List orders folder for matching Excel delivery lists."
    )

    if delivery_search != st.session_state.delivery_list_search_text:
        st.session_state.delivery_list_search_text = delivery_search
        st.session_state.delivery_list_search_results = []
        st.session_state.selected_delivery_list_display = ""

    col_search_a, col_search_b = st.columns([1, 1])

    with col_search_a:
        if st.button("🔎 Search Delivery Lists", use_container_width=True):
            st.session_state.delivery_list_search_results = search_delivery_lists_by_msm(
                delivery_search,
                st.session_state.list_orders_root
)
            if not st.session_state.delivery_list_search_results:
                st.warning("No matching delivery lists found.")

    with col_search_b:
        if st.button("🧹 Clear Delivery List", use_container_width=True):
            st.session_state.project_workbook_path = ""
            st.session_state.delivery_list_skus = set()
            st.session_state.delivery_list_source = ""
            st.session_state.previously_scanned_project_skus = set()
            st.session_state.delivery_list_search_text = ""
            st.session_state.delivery_list_search_results = []
            st.session_state.selected_delivery_list_display = ""
            save_recovery_state()
            st.rerun()

    if st.session_state.delivery_list_search_results:
        result_display_options = [
            display for display, path in st.session_state.delivery_list_search_results
        ]

        selected_display = st.selectbox(
            "Select matching delivery list:",
            options=["Select a delivery list"] + result_display_options,
            index=0,
            help="Choose the correct delivery list from the search results."
        )

        if selected_display != "Select a delivery list":
            selected_path = next(
                path for display, path in st.session_state.delivery_list_search_results
                if display == selected_display
            )

            if st.button("✅ Use Selected Delivery List", use_container_width=True):
                st.session_state.project_workbook_path = selected_path
                st.session_state.selected_delivery_list_display = selected_display
                st.session_state.delivery_list_skus = set()
                st.session_state.delivery_list_source = ""
                st.session_state.previously_scanned_project_skus = set()

                load_delivery_list_reference()
                save_recovery_state()

                if st.session_state.delivery_list_skus:
                    st.success(
                        f"Delivery list selected. Found {len(st.session_state.delivery_list_skus)} expected SKU(s) "
                        f"on sheet '{st.session_state.delivery_list_source}'."
                    )
                else:
                    st.warning(
                        "Delivery list selected, but no eligible SKUs were detected. "
                        "Check that the first/List sheet has a recognizable SKU column."
                    )

                st.rerun()

    manual_project_path = st.text_input(
        "Or paste delivery list workbook path manually:",
        value=st.session_state.project_workbook_path,
        placeholder="M:\\Stock Request\\Logistics\\List orders\\2026\\...",
        help="Use this only if search does not find the correct file."
    )

    if manual_project_path != st.session_state.project_workbook_path:
        st.session_state.project_workbook_path = manual_project_path
        st.session_state.delivery_list_skus = set()
        st.session_state.delivery_list_source = ""
        st.session_state.previously_scanned_project_skus = set()

        if manual_project_path and Path(manual_project_path).exists():
            load_delivery_list_reference()
            st.success(
                f"Delivery list loaded. Found {len(st.session_state.delivery_list_skus)} expected SKU(s)."
            )
        elif manual_project_path:
            st.warning("Delivery list path not found.")

        save_recovery_state()

    if st.session_state.project_workbook_path:
        st.info(
            f"Active delivery list: **{Path(st.session_state.project_workbook_path).name}**"
        )
        st.caption(st.session_state.project_workbook_path)

        if st.session_state.delivery_list_skus:
            st.caption(
                f"Detected {len(st.session_state.delivery_list_skus)} expected SKU(s) "
                f"from sheet '{st.session_state.delivery_list_source}'."
            )


    # Master Workbook Path
    m_path = st.text_input(
        "Master Studio Inventory Workbook Path:",
        value=st.session_state.master_workbook_path,
        placeholder="M:\\Studio\\studio_master_inventory.xlsx",
        help="Input the absolute path to the studio-wide master inventory workbook."
    )
    if m_path != st.session_state.master_workbook_path:
        st.session_state.master_workbook_path = m_path
        save_app_config(m_path, st.session_state.user_options, st.session_state.inventory_sort)
        save_recovery_state()
        if m_path and Path(m_path).exists():
            load_master_balance_cache()
            st.success("Master inventory cache loaded!")
        elif m_path:
            st.warning("Master workbook path not found.")

    st.subheader("⚙️ Inventory Settings")
    sort_choice = st.selectbox(
        "Rebuild Sort Choice:",
        options=["SKU", "Last Updated", "Last Project Workbook"],
        index=["SKU", "Last Updated", "Last Project Workbook"].index(st.session_state.inventory_sort)
    )
    if sort_choice != st.session_state.inventory_sort:
        st.session_state.inventory_sort = sort_choice
        save_app_config(st.session_state.master_workbook_path, st.session_state.user_options, sort_choice)

with col_right:
    st.subheader("⚡ Scanning Terminal")
    
    # Movement direction toggle
    movement_opt = st.radio("Direction:", options=["IN", "OUT"], horizontal=True, index=0 if st.session_state.movement == "IN" else 1)
    if movement_opt != st.session_state.movement:
        st.session_state.movement = movement_opt
        st.session_state.sheet_name = f"Scan {movement_opt} " + datetime.now().strftime("%Y-%m-%d %H%M")
        save_recovery_state()

    # Sheet name overrides
    s_name = st.text_input("Session Sheet Name:", value=st.session_state.sheet_name)
    if s_name != st.session_state.sheet_name:
        st.session_state.sheet_name = s_name
        save_recovery_state()

    # Scanner input
    # Autofocus allows direct typing/scanning on render
    st.text_input(
        "Scan / Enter SKU:",
        key="sku_input",
        placeholder="Click here and scan a product...",
        on_change=handle_scan_callback,
        help="Type or scan a SKU and press Enter. Supports comma/semicolon separated multiple scans."
    )

    if st.session_state.last_scan_status:
        st.info(st.session_state.last_scan_status)

st.divider()

# Session Stats & Actions
col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)
flagged_count = sum(1 for item in st.session_state.scans if item["status"] != "OK")

with col_stat1:
    st.markdown(f'<div class="metric-card"><div class="metric-title">Total Scans This Session</div><div class="metric-value">{len(st.session_state.scans)}</div></div>', unsafe_allow_html=True)
with col_stat2:
    st.markdown(f'<div class="metric-card"><div class="metric-title">Flagged Warnings</div><div class="metric-value">{flagged_count}</div></div>', unsafe_allow_html=True)
with col_stat3:
    expected_scanned = 0
    if st.session_state.delivery_list_skus:
        current_skus = {item["sku"] for item in st.session_state.scans}
        expected_scanned = len((st.session_state.previously_scanned_project_skus | current_skus) & st.session_state.delivery_list_skus)
    
    expected_total = len(st.session_state.delivery_list_skus) if st.session_state.delivery_list_skus else 0
    st.markdown(f'<div class="metric-card"><div class="metric-title">Delivery List Coverage</div><div class="metric-value">{expected_scanned} / {expected_total}</div></div>', unsafe_allow_html=True)
with col_stat4:
    last_val = "None"
    if st.session_state.scans:
        last_val = f"{st.session_state.scans[-1]['sku']} ({st.session_state.scans[-1]['movement']})"
    st.markdown(f'<div class="metric-card"><div class="metric-title">Last Scanned SKU</div><div class="metric-value">{last_val}</div></div>', unsafe_allow_html=True)

st.write("")

# Action row
col_act1, col_act2, col_act3, col_act4 = st.columns(4)
with col_act1:
    if st.button("⏪ Undo Last Scan", use_container_width=True):
        undo_msg = undo_last_scan()
        st.success(undo_msg)
        st.rerun()
with col_act2:
    if st.button("🗑️ Clear Session", use_container_width=True):
        st.session_state.scans = []
        clear_recovery_state()
        st.success("Session cleared.")
        st.rerun()
with col_act3:
    if st.button("💾 Save Session to Workbooks", use_container_width=True, type="primary"):
        # Confirm verification
        missing_count = 0
        if st.session_state.delivery_list_skus:
            sc_skus = {item["sku"] for item in st.session_state.scans}
            missing_count = len(st.session_state.delivery_list_skus - (st.session_state.previously_scanned_project_skus | sc_skus))
            
        success, save_msg = save_session_logic(st.session_state.sheet_name)
        if success:
            st.success(save_msg)
        else:
            st.error(save_msg)
        st.rerun()

# Display Live Scanned Items
st.subheader("📋 Current Session Scan Log")
if st.session_state.scans:
    df_scans = pd.DataFrame(st.session_state.scans)
    # Re-order columns for display
    df_scans = df_scans[["timestamp", "user", "sku", "movement", "quantity_change", "status", "notes"]]
    df_scans.columns = ["Timestamp", "User", "SKU", "In/Out", "Qty Change", "Status", "Notes"]
    
    # Display table with edit capabilities/deletions
    st.dataframe(df_scans, use_container_width=True)
    
    # Drop individual row selectors
    delete_index = st.number_input("Delete Scan at Row Index (0-indexed):", min_value=0, max_value=len(st.session_state.scans)-1, step=1)
    if st.button("Delete Selected Scan Index"):
        delete_scan_by_index(delete_index)
        st.success("Item removed.")
        st.rerun()
else:
    st.info("No items scanned yet in this session.")

st.divider()

# ==================================================
# Correction Mode & History Cross Reference
# ==================================================
st.subheader("🛠️ Studio Inventory Maintenance")

tab_corr, tab_hist = st.tabs(["Correction Mode", "SKU History Cross-Reference"])

with tab_corr:
    st.write("Use this tool to save manual inventory notes, date adjustments, or remove entries directly in the Master Inventory workbook.")
    
    corr_action = st.radio("Correction Action:", options=["Replace SKU", "Add Note", "Remove SKU from Studio", "Adjust Recorded Scan Date"])
    corr_sku = st.text_input("Target SKU (Invalid / Wrong SKU):")
    corr_user = st.selectbox("Correction User:", options=[""] + st.session_state.user_options)
    corr_notes = st.text_area("Correction Notes / Comments:")
    
    corr_date_adjust = st.text_input("Adjusted Timestamp (YYYY-MM-DD HH:MM:SS):", value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    corr_date_direction = st.selectbox("Adjust Date Action Applies To:", options=["Scan In", "Scan Out"])
    
    new_correct_sku = ""
    if corr_action == "Replace SKU":
        new_correct_sku = st.text_input("Correct SKU (Replacement):")

    if st.button("Submit Maintenance Change to Master"):
        target_sku_clean = clean_sku(corr_sku)
        correct_sku_clean = clean_sku(new_correct_sku) if corr_action == "Replace SKU" else ""
        
        if not corr_user:
            st.error("Select user before saving.")
        elif not is_eligible_sku(target_sku_clean):
            st.error("Target SKU is invalid.")
        elif corr_action == "Replace SKU" and not is_eligible_sku(correct_sku_clean):
            st.error("Replacement SKU is invalid.")
        elif not st.session_state.master_workbook_path or not Path(st.session_state.master_workbook_path).exists():
            st.error("Master Inventory file does not exist.")
        else:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            base_note = corr_notes.strip() or "Manual inventory update."
            
            correction_items = []
            if corr_action == "Replace SKU":
                correction_items = [
                    {
                        "timestamp": timestamp,
                        "user": corr_user,
                        "sku": target_sku_clean,
                        "movement": "CORRECTION_REMOVE",
                        "quantity_change": -1,
                        "status": "Correction: wrong SKU removed",
                        "notes": f"{base_note} Replaced by correct SKU {correct_sku_clean}.",
                    },
                    {
                        "timestamp": timestamp,
                        "user": corr_user,
                        "sku": correct_sku_clean,
                        "movement": "CORRECTION_ADD",
                        "quantity_change": 1,
                        "status": "Correction: correct SKU added",
                        "notes": f"{base_note} Replaces wrong SKU {target_sku_clean}.",
                    }
                ]
            elif corr_action == "Add Note":
                correction_items = [
                    {
                        "timestamp": timestamp,
                        "user": corr_user,
                        "sku": target_sku_clean,
                        "movement": "NOTE",
                        "quantity_change": 0,
                        "status": "Note added",
                        "notes": base_note,
                    }
                ]
            elif corr_action == "Adjust Recorded Scan Date":
                movement_type = "DATE_ADJUST_IN" if corr_date_direction == "Scan In" else "DATE_ADJUST_OUT"
                correction_items = [
                    {
                        "timestamp": corr_date_adjust.strip(),
                        "user": corr_user,
                        "sku": target_sku_clean,
                        "movement": movement_type,
                        "quantity_change": 0,
                        "status": f"Date adjusted: {corr_date_direction}",
                        "notes": f"{base_note} Date adjusted by {corr_user}.",
                    }
                ]
            else: # Remove SKU
                current_bal = current_balance_for_sku(target_sku_clean)
                correction_items = [
                    {
                        "timestamp": timestamp,
                        "user": corr_user,
                        "sku": target_sku_clean,
                        "movement": "MANUAL_REMOVE",
                        "quantity_change": -current_bal,
                        "status": "Manual removal from current inventory",
                        "notes": f"{base_note} Removed without normal scan-out. Previous balance: {current_bal}.",
                    }
                ]

            # Write to Master Inventory directly
            try:
                master_path = Path(st.session_state.master_workbook_path)
                master_wb = load_or_create_workbook(master_path)
                
                # Temporarily replace scans with correction items
                original_scans = st.session_state.scans
                st.session_state.scans = correction_items
                
                write_or_update_master_inventory_workbook(master_wb, "Correction")
                safe_save_workbook(master_wb, master_path)
                
                # Restore original session scans
                st.session_state.scans = original_scans
                load_master_balance_cache()
                
                st.success("Maintenance log successfully saved to Master Studio Inventory!")
            except Exception as ex:
                st.error(f"Failed to save correction details: {ex}")

with tab_hist:
    st.write("Cross-reference all session-scanned SKUs with the Master Transaction history.")
    if st.button("Cross Reference Session SKUs"):
        if not st.session_state.scans:
            st.warning("No scanned SKUs in session to cross reference.")
        elif not st.session_state.master_workbook_path or not Path(st.session_state.master_workbook_path).exists():
            st.error("Master Workbook must exist to verify history.")
        else:
            session_skus = {item["sku"] for item in st.session_state.scans}
            sku_history = {sku: [] for sku in session_skus}
            
            try:
                wb = load_workbook(Path(st.session_state.master_workbook_path), read_only=True, data_only=True)
                if "Transaction Log" in wb.sheetnames:
                    ws = wb["Transaction Log"]
                    headers = []
                    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
                        headers = list(row)
                        break
                    
                    if headers and "SKU" in headers:
                        sku_idx = headers.index("SKU")
                        timestamp_idx = headers.index("Timestamp") if "Timestamp" in headers else None
                        user_idx = headers.index("User") if "User" in headers else None
                        movement_idx = headers.index("Movement") if "Movement" in headers else None
                        notes_idx = headers.index("Notes") if "Notes" in headers else None
                        dl_idx = headers.index("Delivery List") if "Delivery List" in headers else None
                        
                        for row in ws.iter_rows(min_row=2, values_only=True):
                            if len(row) > sku_idx:
                                sku = row[sku_idx]
                                if sku is not None:
                                    sku_str = str(sku).strip().upper()
                                    if sku_str in sku_history:
                                        sku_history[sku_str].append({
                                            "Timestamp": str(row[timestamp_idx]) if (timestamp_idx is not None and len(row) > timestamp_idx) else "N/A",
                                            "User": str(row[user_idx]) if (user_idx is not None and len(row) > user_idx) else "N/A",
                                            "Movement": str(row[movement_idx]) if (movement_idx is not None and len(row) > movement_idx) else "N/A",
                                            "Notes": str(row[notes_idx]) if (notes_idx is not None and len(row) > notes_idx) else "",
                                            "Delivery List": str(row[dl_idx]) if (dl_idx is not None and len(row) > dl_idx) else "",
                                        })
                wb.close()
                
                # Render results nicely
                for sku, txs in sku_history.items():
                    with st.expander(f"SKU: {sku} - Seen {len(txs)} time(s) in studio history"):
                        if txs:
                            df_tx = pd.DataFrame(txs)
                            st.dataframe(df_tx, use_container_width=True)
                        else:
                            st.info("Never seen in studio history.")
            except Exception as err:
                st.error(f"Error checking transaction logs: {err}")
