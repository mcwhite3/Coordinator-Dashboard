from pathlib import Path
import os
import re
import subprocess

import pandas as pd
import streamlit as st


# ==================================================
# App setup
# ==================================================
st.set_page_config(
    page_title="Doc Finder",
    page_icon="📁",
    layout="wide",
)

st.title("📁 Doc Finder")
st.caption("Search Stock Request folders for shot lists and delivery lists.")


# ==================================================
# Configuration
# ==================================================
# Main parent folder that contains year folders:
# M:\Stock Request\Logistics\List orders\2026
# M:\Stock Request\Logistics\List orders\2025
# M:\Stock Request\Logistics\List orders\2024
BASE_LIST_ORDERS_ROOT = Path("M:/Stock Request/Logistics/List orders")

DEFAULT_YEAR = "2026"

ALLOWED_EXTENSIONS = {
    ".xlsx",
    ".xls",
    ".xlsm",
    ".csv",
    ".pdf",
    ".docx",
    ".doc",
}

LIKELY_SHOT_LIST_EXTENSIONS = {
    ".xlsx",
    ".xls",
    ".xlsm",
    ".csv",
}

INDEX_COLUMNS = [
    "file_name",
    "doc_type",
    "msm_project",
    "year",
    "month",
    "date_folder",
    "project_folder",
    "folder_path",
    "full_path",
    "file_extension",
    "last_modified",
]


# ==================================================
# Helper functions
# ==================================================
def is_year_text(value: str) -> bool:
    """Return True if text looks like a year folder, such as 2025 or 2026."""
    return bool(re.fullmatch(r"20\d{2}", str(value).strip()))


def get_available_years(base_path: Path) -> list[str]:
    """Find year folders inside the main List orders directory."""
    if not base_path.exists():
        return [DEFAULT_YEAR]

    years = []

    for item in base_path.iterdir():
        if item.is_dir() and is_year_text(item.name):
            years.append(item.name)

    if DEFAULT_YEAR not in years:
        years.append(DEFAULT_YEAR)

    return sorted(years, reverse=True)


def classify_document(file_path: Path) -> str:
    """
    Classify files based on naming patterns.

    Studio assumption:
    - Delivery lists are usually named with "Delivery List" or "Delivery".
    - Shot lists may be unlabeled.
    - Unlabeled spreadsheet files are kept as "Possible Shot List".
    """
    name = file_path.name.lower()
    suffix = file_path.suffix.lower()

    if name.startswith("~$"):
        return "Ignore"

    # Delivery list patterns get priority.
    delivery_patterns = [
        "delivery list",
        "deliverylist",
        "delivery_list",
        "delivery-list",
        "deliverables",
        "delivery",
    ]

    for pattern in delivery_patterns:
        if pattern in name:
            return "Delivery List"

    # Explicit shot list patterns.
    shot_patterns = [
        "shot list",
        "shotlist",
        "shot_list",
        "shot-list",
        "stock request",
        "stock",
    ]

    for pattern in shot_patterns:
        if pattern in name:
            return "Shot List"

    # If the file is a spreadsheet and not a delivery list,
    # it may be an unlabeled shot list.
    if suffix in LIKELY_SHOT_LIST_EXTENSIONS:
        return "Possible Shot List"

    return "Other"


def extract_msm_project(text: str) -> str:
    """
    Extract MSM project numbers from a file name or path.

    Returns the project number in this format:
    MSM-12345

    Supports:
    MSM12345
    MSM 12345
    MSM-12345
    MSM_12345
    """
    match = re.search(r"MSM[\s\-_]*(\d+)", text, re.IGNORECASE)

    if match:
        number = match.group(1)
        return f"MSM-{number}"

    return ""


def get_folder_parts(file_path: Path, root_path: Path) -> dict:
    """
    Pull Year, Month, Date Folder, and Project Folder from the folder structure.

    Supports both:

    Year root:
    List orders / 2026 / 01 - January / 2-02-26 / file.xlsx

    Main root:
    List orders / 2026 / 01 - January / 2-02-26 / file.xlsx
    """
    try:
        relative_parts = file_path.relative_to(root_path).parts
    except ValueError:
        relative_parts = file_path.parts

    root_name = root_path.name

    year = ""
    month = ""
    date_folder = ""
    project_folder = ""

    if is_year_text(root_name):
        # Root is already the year folder.
        year = root_name
        month = relative_parts[0] if len(relative_parts) > 0 else ""
        date_folder = relative_parts[1] if len(relative_parts) > 1 else ""
        project_folder = relative_parts[2] if len(relative_parts) > 2 else ""
    else:
        # Root is the parent List orders folder.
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


@st.cache_data(show_spinner=False)
def build_document_index(root_path_string: str) -> pd.DataFrame:
    """
    Scan selected folder and build a searchable document index.

    Includes:
    - Delivery Lists
    - clearly labeled Shot Lists
    - Possible Shot Lists, meaning unlabeled spreadsheets
    """
    root_path = Path(root_path_string)
    records = []

    if not root_path.exists():
        return pd.DataFrame(columns=INDEX_COLUMNS)

    for file_path in root_path.rglob("*"):
        if not file_path.is_file():
            continue

        if file_path.name.startswith("~$"):
            continue

        if file_path.suffix.lower() not in ALLOWED_EXTENSIONS:
            continue

        doc_type = classify_document(file_path)

        if doc_type not in ["Shot List", "Possible Shot List", "Delivery List"]:
            continue

        full_path_text = str(file_path)
        folder_info = get_folder_parts(file_path, root_path)

        try:
            modified_time = pd.Timestamp(file_path.stat().st_mtime, unit="s")
        except OSError:
            modified_time = pd.NaT

        records.append(
            {
                "file_name": file_path.name,
                "doc_type": doc_type,
                "msm_project": extract_msm_project(full_path_text),
                "year": folder_info["year"],
                "month": folder_info["month"],
                "date_folder": folder_info["date_folder"],
                "project_folder": folder_info["project_folder"],
                "folder_path": str(file_path.parent),
                "full_path": full_path_text,
                "file_extension": file_path.suffix.lower(),
                "last_modified": modified_time,
            }
        )

    df = pd.DataFrame(records, columns=INDEX_COLUMNS)

    if df.empty:
        return df

    df["last_modified"] = pd.to_datetime(df["last_modified"], errors="coerce")
    df["last_modified"] = df["last_modified"].dt.strftime("%Y-%m-%d %I:%M %p")

    return df.sort_values(
        by=["year", "month", "date_folder", "project_folder", "doc_type", "file_name"],
        ascending=[False, True, False, True, True, True],
    )


def search_documents(df: pd.DataFrame, search_text: str) -> pd.DataFrame:
    """Search across file name, MSM number, folder names, and full path."""
    if df.empty:
        return df

    if not search_text:
        return df

    search_text = search_text.lower().strip()

    searchable_columns = [
        "file_name",
        "doc_type",
        "msm_project",
        "year",
        "month",
        "date_folder",
        "project_folder",
        "folder_path",
        "full_path",
    ]

    mask = df[searchable_columns].astype(str).apply(
        lambda row: row.str.lower().str.contains(search_text, na=False).any(),
        axis=1,
    )

    return df[mask]


def open_path(path: str):
    """Open a file or folder from the local/network drive."""
    try:
        os.startfile(path)
    except AttributeError:
        subprocess.call(["open", path])
    except Exception as error:
        st.error(f"Could not open path: {error}")


def build_folder_summary(df: pd.DataFrame) -> pd.DataFrame:
    """
    Build a folder-level summary showing whether each folder has:
    - Shot List or Possible Shot List
    - Delivery List
    """
    if df.empty:
        return pd.DataFrame()

    summary = (
        df.groupby(
            ["folder_path", "year", "month", "date_folder", "project_folder"],
            dropna=False,
        )
        .agg(
            msm_project=(
                "msm_project",
                lambda values: ", ".join(sorted(set(v for v in values if v))),
            ),
            file_count=("file_name", "count"),
            has_shot_list=(
                "doc_type",
                lambda values: any(
                    v in ["Shot List", "Possible Shot List"] for v in values
                ),
            ),
            has_delivery_list=(
                "doc_type",
                lambda values: any(v == "Delivery List" for v in values),
            ),
        )
        .reset_index()
    )

    def status_label(row):
        if row["has_shot_list"] and row["has_delivery_list"]:
            return "Complete"
        if row["has_shot_list"] and not row["has_delivery_list"]:
            return "Missing Delivery List"
        if not row["has_shot_list"] and row["has_delivery_list"]:
            return "Missing Shot List"
        return "Missing Both"

    summary["folder_status"] = summary.apply(status_label, axis=1)

    return summary.sort_values(
        by=["year", "month", "date_folder", "project_folder"],
        ascending=[False, True, False, True],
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


st.sidebar.caption("Default current year path:")
st.sidebar.code(str(BASE_LIST_ORDERS_ROOT / DEFAULT_YEAR))

st.sidebar.caption("Currently scanning:")
st.sidebar.code(str(selected_root))

if st.sidebar.button("Refresh Folder Index"):
    st.cache_data.clear()
    st.sidebar.success("Folder index refreshed. The folder will rescan now.")


# ==================================================
# Validate folder path
# ==================================================
if not selected_root.exists():
    st.error(
        f"Could not find this folder path:\n\n{selected_root}\n\n"
        "Make sure the M: Drive is connected and the folder path is correct."
    )
    st.stop()


# ==================================================
# Build document index
# ==================================================
with st.spinner("Scanning selected Stock Request folder..."):
    documents_df = build_document_index(str(selected_root))


if documents_df.empty:
    st.warning(
        "The folder was found, but no shot lists or delivery lists were indexed."
    )

    st.markdown(
        """
        This version looks for:

        - clearly named delivery lists
        - clearly named shot lists
        - unlabeled spreadsheet files that may be possible shot lists

        If nothing appears, the folder may not contain matching file types, or we may need to adjust the filename rules.
        """
    )

    st.stop()


folder_summary_df = build_folder_summary(documents_df)


# ==================================================
# Top metrics
# ==================================================
total_docs = len(documents_df)
shot_lists = len(documents_df[documents_df["doc_type"] == "Shot List"])
possible_shot_lists = len(documents_df[documents_df["doc_type"] == "Possible Shot List"])
delivery_lists = len(documents_df[documents_df["doc_type"] == "Delivery List"])

complete_folders = len(folder_summary_df[folder_summary_df["folder_status"] == "Complete"])
missing_delivery = len(folder_summary_df[folder_summary_df["folder_status"] == "Missing Delivery List"])
missing_shot = len(folder_summary_df[folder_summary_df["folder_status"] == "Missing Shot List"])

col1, col2, col3, col4 = st.columns(4)

col1.metric("Indexed Documents", total_docs)
col2.metric("Shot Lists", shot_lists + possible_shot_lists)
col3.metric("Delivery Lists", delivery_lists)
col4.metric("Complete Folders", complete_folders)

st.caption(
    f"Folder Status Summary: Complete: {complete_folders} | "
    f"Missing Delivery List: {missing_delivery} | "
    f"Missing Shot List: {missing_shot}"
)

st.divider()


# ==================================================
# Search and filters
# ==================================================
st.subheader("Search Documents")

search_text = st.text_input(
    "Search by MSM project number, description, file name, or folder name",
    placeholder="Example: MSM12345, Brand Name, Holiday, 2-02-26",
)

filter_col1, filter_col2, filter_col3, filter_col4 = st.columns(4)

with filter_col1:
    doc_type_options = ["All"] + sorted(
        documents_df["doc_type"].dropna().unique().tolist()
    )
    doc_type_filter = st.selectbox("Document Type", doc_type_options)

with filter_col2:
    year_options = ["All"] + sorted(
        documents_df["year"].dropna().unique().tolist(),
        reverse=True,
    )
    year_filter = st.selectbox("Year", year_options)

with filter_col3:
    month_options = ["All"] + sorted(
        documents_df["month"].dropna().unique().tolist()
    )
    month_filter = st.selectbox("Month", month_options)

with filter_col4:
    folder_status_options = [
        "All",
        "Complete",
        "Missing Delivery List",
        "Missing Shot List",
    ]
    folder_status_filter = st.selectbox("Folder Status", folder_status_options)


filtered_df = search_documents(documents_df, search_text)

if doc_type_filter != "All":
    filtered_df = filtered_df[filtered_df["doc_type"] == doc_type_filter]

if year_filter != "All":
    filtered_df = filtered_df[filtered_df["year"] == year_filter]

if month_filter != "All":
    filtered_df = filtered_df[filtered_df["month"] == month_filter]


# ==================================================
# Folder status view
# ==================================================
st.subheader("Folder Status")

filtered_folder_summary = build_folder_summary(filtered_df)

if folder_status_filter != "All" and not filtered_folder_summary.empty:
    filtered_folder_summary = filtered_folder_summary[
        filtered_folder_summary["folder_status"] == folder_status_filter
    ]

    filtered_df = filtered_df[
        filtered_df["folder_path"].isin(filtered_folder_summary["folder_path"])
    ]

if filtered_folder_summary.empty:
    st.info("No folder status available for the current search.")
else:
    folder_display_columns = [
        "folder_status",
        "msm_project",
        "year",
        "month",
        "date_folder",
        "project_folder",
        "file_count",
        "folder_path",
    ]

    # Hide year if only one year is present.
    if filtered_folder_summary["year"].nunique() <= 1:
        folder_display_columns.remove("year")

    st.dataframe(
        filtered_folder_summary[folder_display_columns],
        use_container_width=True,
        hide_index=True,
    )


st.divider()


# ==================================================
# Document results
# ==================================================
st.subheader("Document Results")
st.caption(f"Showing {len(filtered_df)} of {len(documents_df)} indexed documents.")

if filtered_df.empty:
    st.warning("No matching documents found.")
else:
    display_columns = [
        "doc_type",
        "msm_project",
        "file_name",
        "year",
        "month",
        "date_folder",
        "project_folder",
        "last_modified",
        "folder_path",
        "full_path",
    ]

    # Hide year if only one year is present.
    if filtered_df["year"].nunique() <= 1:
        display_columns.remove("year")

    st.dataframe(
        filtered_df[display_columns],
        use_container_width=True,
        hide_index=True,
    )

    st.divider()

    st.subheader("Open a Document or Folder")

    selected_file = st.selectbox(
        "Choose a file",
        filtered_df["full_path"].tolist(),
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

    csv = filtered_df.to_csv(index=False).encode("utf-8")

    st.download_button(
        label="Download Search Results",
        data=csv,
        file_name="doc_finder_results.csv",
        mime="text/csv",
    )