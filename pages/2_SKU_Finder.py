from pathlib import Path
import os
import subprocess

import pandas as pd
import streamlit as st


# ==================================================
# App setup
# ==================================================
st.set_page_config(
    page_title="SKU Finder",
    page_icon="🔎",
    layout="wide",
)

st.title("🔎 SKU Finder")
st.caption("Search Stock Request files and folders for a SKU.")


# ==================================================
# Configuration
# ==================================================
BASE_LIST_ORDERS_ROOT = Path("M:/Stock Request/Logistics/List orders")
DEFAULT_YEAR = "2026"

ALLOWED_EXTENSIONS = {
    ".xlsx",
    ".xls",
    ".xlsm",
    ".csv",
}

INDEX_COLUMNS = [
    "file_name",
    "year",
    "month",
    "date_folder",
    "project_folder",
    "folder_path",
    "full_path",
    "file_extension",
    "match_type",
    "matched_sheet",
    "matched_column",
    "matched_value",
    "last_modified",
]


# ==================================================
# Helper functions
# ==================================================
def is_year_text(value: str) -> bool:
    """Return True if text looks like a year folder, such as 2025 or 2026."""
    value = str(value).strip()
    return len(value) == 4 and value.startswith("20") and value.isdigit()


def get_available_years(base_path: Path) -> list[str]:
    """Find available year folders."""
    if not base_path.exists():
        return [DEFAULT_YEAR]

    years = []

    for item in base_path.iterdir():
        if item.is_dir() and is_year_text(item.name):
            years.append(item.name)

    if DEFAULT_YEAR not in years:
        years.append(DEFAULT_YEAR)

    return sorted(years, reverse=True)


def get_folder_parts(file_path: Path, root_path: Path) -> dict:
    """
    Pull Year, Month, Date Folder, and Project Folder from the folder structure.

    Supports:
    List orders / 2026 / 01 - January / 2-02-26 / file.xlsx
    or:
    2026 / 01 - January / 2-02-26 / file.xlsx
    """
    try:
        relative_parts = file_path.relative_to(root_path).parts
    except ValueError:
        relative_parts = file_path.parts

    root_name = root_path.name

    if is_year_text(root_name):
        year = root_name
        month = relative_parts[0] if len(relative_parts) > 0 else ""
        date_folder = relative_parts[1] if len(relative_parts) > 1 else ""
        project_folder = relative_parts[2] if len(relative_parts) > 2 else ""
    else:
        year = relative_parts[0] if len(relative_parts) > 0 else ""
        month = relative_parts[1] if len(relative_parts) > 1 else ""
        date_folder = relative_parts[2] if len(relative_parts) > 2 else ""
        project_folder = relative_parts[3] if len(relative_parts) > 3 else ""

    return {
        "year": year,
        "month": month,
        "date_folder": date_folder,
        "project_folder": project_folder,
    }


def normalize_text(value) -> str:
    """Convert any value to a lowercase searchable string."""
    if pd.isna(value):
        return ""

    return str(value).strip().lower()


def sku_matches(value, sku: str, exact_match: bool) -> bool:
    """
    Check whether a cell/file/path value matches the SKU.

    exact_match=True requires the cell value to exactly equal the SKU.
    exact_match=False allows partial contains search.
    """
    value_text = normalize_text(value)
    sku_text = normalize_text(sku)

    if not sku_text:
        return False

    if exact_match:
        return value_text == sku_text

    return sku_text in value_text


def open_path(path: str):
    """Open a file or folder from the local/network drive."""
    try:
        os.startfile(path)
    except AttributeError:
        subprocess.call(["open", path])
    except Exception as error:
        st.error(f"Could not open path: {error}")


def make_result_record(
    file_path: Path,
    root_path: Path,
    match_type: str,
    matched_sheet: str = "",
    matched_column: str = "",
    matched_value: str = "",
) -> dict:
    """Create one result row."""
    folder_info = get_folder_parts(file_path, root_path)

    try:
        modified_time = pd.Timestamp(file_path.stat().st_mtime, unit="s")
    except OSError:
        modified_time = pd.NaT

    return {
        "file_name": file_path.name,
        "year": folder_info["year"],
        "month": folder_info["month"],
        "date_folder": folder_info["date_folder"],
        "project_folder": folder_info["project_folder"],
        "folder_path": str(file_path.parent),
        "full_path": str(file_path),
        "file_extension": file_path.suffix.lower(),
        "match_type": match_type,
        "matched_sheet": matched_sheet,
        "matched_column": matched_column,
        "matched_value": matched_value,
        "last_modified": modified_time,
    }


def search_csv_file(file_path: Path, sku: str, exact_match: bool) -> list[dict]:
    """Search inside a CSV file."""
    results = []

    try:
        df = pd.read_csv(file_path, dtype=str, encoding_errors="ignore")
    except Exception:
        return results

    for column in df.columns:
        matching_rows = df[df[column].apply(lambda value: sku_matches(value, sku, exact_match))]

        if not matching_rows.empty:
            sample_value = matching_rows[column].iloc[0]

            results.append(
                {
                    "matched_sheet": "CSV",
                    "matched_column": str(column),
                    "matched_value": str(sample_value),
                }
            )

    return results


def search_excel_file(file_path: Path, sku: str, exact_match: bool) -> list[dict]:
    """
    Search only the first sheet in an Excel workbook.

    The first sheet is typically named "List", and limiting the search to
    that sheet helps avoid duplicate matches from other tabs.
    """
    results = []

    try:
        excel_file = pd.ExcelFile(file_path)
    except Exception:
        return results

    if not excel_file.sheet_names:
        return results

    first_sheet_name = excel_file.sheet_names[0]

    try:
        df = pd.read_excel(
            file_path,
            sheet_name=first_sheet_name,
            dtype=str,
        )
    except Exception:
        return results

    for column in df.columns:
        matching_rows = df[
            df[column].apply(lambda value: sku_matches(value, sku, exact_match))
        ]

        if not matching_rows.empty:
            sample_value = matching_rows[column].iloc[0]

            results.append(
                {
                    "matched_sheet": str(first_sheet_name),
                    "matched_column": str(column),
                    "matched_value": str(sample_value),
                }
            )

    return results


@st.cache_data(show_spinner=False)
def search_for_sku(
    root_path_string: str,
    sku: str,
    exact_match: bool,
    search_file_names: bool,
    search_file_contents: bool,
) -> pd.DataFrame:
    """
    Search selected folder for a SKU.

    This scans:
    - file names and folder paths
    - Excel file contents
    - CSV file contents
    """
    root_path = Path(root_path_string)
    records = []

    if not root_path.exists():
        return pd.DataFrame(columns=INDEX_COLUMNS)

    if not sku.strip():
        return pd.DataFrame(columns=INDEX_COLUMNS)

    for file_path in root_path.rglob("*"):
        if not file_path.is_file():
            continue

        if file_path.name.startswith("~$"):
            continue

        if file_path.suffix.lower() not in ALLOWED_EXTENSIONS:
            continue

        # Search file name and folder path
        if search_file_names:
            path_text = str(file_path)

            if sku_matches(path_text, sku, exact_match=False):
                records.append(
                    make_result_record(
                        file_path=file_path,
                        root_path=root_path,
                        match_type="File/Folder Path",
                        matched_value=path_text,
                    )
                )

        # Search inside supported file types
        if search_file_contents:
            inside_matches = []

            if file_path.suffix.lower() == ".csv":
                inside_matches = search_csv_file(file_path, sku, exact_match)

            elif file_path.suffix.lower() in [".xlsx", ".xls", ".xlsm"]:
                inside_matches = search_excel_file(file_path, sku, exact_match)

            for match in inside_matches:
                records.append(
                    make_result_record(
                        file_path=file_path,
                        root_path=root_path,
                        match_type="File Contents",
                        matched_sheet=match["matched_sheet"],
                        matched_column=match["matched_column"],
                        matched_value=match["matched_value"],
                    )
                )

    results_df = pd.DataFrame(records, columns=INDEX_COLUMNS)

    if results_df.empty:
        return results_df

    results_df["last_modified"] = pd.to_datetime(
        results_df["last_modified"],
        errors="coerce",
    )

    results_df["last_modified"] = results_df["last_modified"].dt.strftime(
        "%Y-%m-%d %I:%M %p"
    )

    return results_df.sort_values(
        by=["year", "month", "date_folder", "project_folder", "file_name"],
        ascending=[False, True, False, True, True],
    )


# ==================================================
# Sidebar
# ==================================================
st.sidebar.header("Settings")

available_years = get_available_years(BASE_LIST_ORDERS_ROOT)

search_scope = st.sidebar.radio(
    "Search Scope",
    [
        "Current Year",
        "Choose Another Year",
        "All Years",
        "Custom Folder Path",
    ],
)

if search_scope == "Current Year":
    selected_root = BASE_LIST_ORDERS_ROOT / DEFAULT_YEAR

elif search_scope == "Choose Another Year":
    selected_year = st.sidebar.selectbox(
        "Year",
        available_years,
        index=available_years.index(DEFAULT_YEAR)
        if DEFAULT_YEAR in available_years
        else 0,
    )
    selected_root = BASE_LIST_ORDERS_ROOT / selected_year

elif search_scope == "All Years":
    selected_root = BASE_LIST_ORDERS_ROOT

else:
    custom_path = st.sidebar.text_input(
        "Custom Folder Path",
        value=str(BASE_LIST_ORDERS_ROOT / DEFAULT_YEAR),
    )
    selected_root = Path(custom_path)


st.sidebar.caption("Currently scanning:")
st.sidebar.code(str(selected_root))

st.sidebar.divider()

exact_match = st.sidebar.checkbox(
    "Exact cell match",
    value=False,
    help="If checked, a cell must exactly equal the SKU. If unchecked, partial matches are allowed.",
)

search_file_names = st.sidebar.checkbox(
    "Search file names and folder paths",
    value=True,
)

search_file_contents = st.sidebar.checkbox(
    "Search inside Excel/CSV files",
    value=True,
)

if st.sidebar.button("Clear Search Cache"):
    st.cache_data.clear()
    st.sidebar.success("Search cache cleared.")


# ==================================================
# Validate path
# ==================================================
if not selected_root.exists():
    st.error(
        f"Could not find this folder path:\n\n{selected_root}\n\n"
        "Make sure the M: Drive is connected and the folder path is correct."
    )
    st.stop()


# ==================================================
# Main search UI
# ==================================================
sku = st.text_input(
    "Enter SKU",
    placeholder="Example: ABC123-BLK-M",
)

search_button = st.button("Search SKU", type="primary")

if not sku:
    st.info("Enter a SKU, then click Search SKU.")
    st.stop()

if not search_button:
    st.info("Click Search SKU to begin searching.")
    st.stop()


# ==================================================
# Search execution
# ==================================================
with st.spinner("Searching files for SKU..."):
    results_df = search_for_sku(
        root_path_string=str(selected_root),
        sku=sku,
        exact_match=exact_match,
        search_file_names=search_file_names,
        search_file_contents=search_file_contents,
    )


# ==================================================
# Results
# ==================================================
if results_df.empty:
    st.warning("No matching files found.")
    st.stop()


total_matches = len(results_df)
unique_files = results_df["full_path"].nunique()
content_matches = len(results_df[results_df["match_type"] == "File Contents"])
path_matches = len(results_df[results_df["match_type"] == "File/Folder Path"])

col1, col2, col3, col4 = st.columns(4)

col1.metric("Total Matches", total_matches)
col2.metric("Unique Files", unique_files)
col3.metric("Content Matches", content_matches)
col4.metric("Path Matches", path_matches)

st.divider()

st.subheader("SKU Search Results")
st.caption(f"Showing matches for: {sku}")

display_columns = [
    "match_type",
    "file_name",
    "year",
    "month",
    "date_folder",
    "project_folder",
    "matched_sheet",
    "matched_column",
    "matched_value",
    "last_modified",
    "folder_path",
    "full_path",
]

if results_df["year"].nunique() <= 1:
    display_columns.remove("year")

st.dataframe(
    results_df[display_columns],
    use_container_width=True,
    hide_index=True,
)

st.divider()

st.subheader("Open a Matching File or Folder")

selected_file = st.selectbox(
    "Choose a file",
    results_df["full_path"].drop_duplicates().tolist(),
    format_func=lambda path: Path(path).name,
)

open_col1, open_col2, open_col3 = st.columns([1, 1, 4])

with open_col1:
    if st.button("Open File"):
        open_path(selected_file)

with open_col2:
    if st.button("Open Folder"):
        open_path(str(Path(selected_file).parent))

with open_col3:
    st.code(selected_file)


csv = results_df.to_csv(index=False).encode("utf-8")

st.download_button(
    label="Download Search Results",
    data=csv,
    file_name="sku_finder_results.csv",
    mime="text/csv",
)