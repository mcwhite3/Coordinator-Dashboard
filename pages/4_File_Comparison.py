"""
Streamlit page: File Comparison

Drop this file into your Streamlit app's pages/ folder, for example:
    pages/3_File_Comparison.py

Expected dependencies:
    streamlit
    pandas
    openpyxl
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from typing import Dict, Iterable, List, Optional, Tuple

import pandas as pd
import streamlit as st


SKU_PATTERN = re.compile(r"^[A-Z0-9]{5,6}$")

PREFERRED_HEADER_TERMS = [
    "sku",
    "product",
    "part",
    "item",
    "material",
    "catalog",
    "stock",
    "mfg",
    "model",
]

SUPPORTED_FILE_TYPES = ["csv", "xlsx", "xlsm", "xls"]


@dataclass
class ExtractionResult:
    records: pd.DataFrame
    detection: pd.DataFrame
    raw_sheets: Dict[str, pd.DataFrame]


def normalize_sku(value: object) -> Optional[str]:
    """Normalize a cell value into a 5- or 6-character alphanumeric SKU."""
    if value is None:
        return None

    if isinstance(value, float) and pd.isna(value):
        return None

    text = str(value).strip().upper()

    if not text or text in {"NAN", "NONE", "NULL"}:
        return None

    # Spreadsheet IDs sometimes arrive as 12345.0; remove that artifact.
    text = re.sub(r"\.0$", "", text)

    # Preserve only alphanumeric characters so values like "SKU: 39K903" still resolve.
    text = re.sub(r"[^A-Z0-9]", "", text)

    if SKU_PATTERN.fullmatch(text):
        return text

    return None


def header_score(column_name: object) -> int:
    """Score how likely a column header is to contain SKUs/products."""
    name = str(column_name).strip().lower()
    score = 0

    for term in PREFERRED_HEADER_TERMS:
        if term in name:
            score += 10 if term in {"sku", "product"} else 4

    return score


def column_sku_stats(series: pd.Series) -> Tuple[int, int, float]:
    """Return count of SKU-like values, nonblank values, and SKU ratio."""
    text_values = series.fillna("").astype(str).str.strip()
    nonblank = int((text_values != "").sum())
    valid = int(text_values.head(5000).apply(normalize_sku).notna().sum())
    ratio = valid / max(nonblank, 1)

    return valid, nonblank, ratio


def choose_sku_column(df: pd.DataFrame) -> Tuple[str, str]:
    """Auto-select the most likely SKU/Product column in a dataframe."""
    if df.empty:
        raise ValueError("Input sheet is empty; no SKU/Product column can be detected.")

    scored: List[Tuple[float, str, str]] = []

    for col in df.columns:
        valid, nonblank, ratio = column_sku_stats(df[col])
        hscore = header_score(col)

        # Prefer relevant headers, but also support unlabeled columns with SKU-like values.
        if hscore > 0 or valid >= 2 or ratio >= 0.20:
            score = hscore + (ratio * 20) + min(valid, 50) * 0.2
            reason = (
                f"header_score={hscore}; "
                f"sku_like_values={valid}; "
                f"nonblank={nonblank}; "
                f"ratio={ratio:.2f}"
            )
            scored.append((score, str(col), reason))

    if not scored:
        raise ValueError(
            "No likely SKU/Product column found. Expected a header like SKU/Product "
            "or 5-6 character alphanumeric values."
        )

    scored.sort(reverse=True, key=lambda item: item[0])
    return scored[0][1], scored[0][2]


def read_uploaded_file(uploaded_file) -> Dict[str, pd.DataFrame]:
    """Read CSV or Excel upload into a sheet-name-to-dataframe mapping."""
    file_name = uploaded_file.name.lower()

    if file_name.endswith(".csv"):
        uploaded_file.seek(0)
        return {
            "CSV": pd.read_csv(
                uploaded_file,
                dtype=str,
                keep_default_na=False,
            )
        }

    if file_name.endswith((".xlsx", ".xlsm")):
        uploaded_file.seek(0)
        return pd.read_excel(
            uploaded_file,
            sheet_name=None,
            dtype=str,
            keep_default_na=False,
            engine="openpyxl",
        )

    if file_name.endswith(".xls"):
        uploaded_file.seek(0)
        return pd.read_excel(
            uploaded_file,
            sheet_name=None,
            dtype=str,
            keep_default_na=False,
        )

    raise ValueError("Unsupported file type. Upload CSV, XLS, XLSX, or XLSM files.")


def get_column_options(raw_sheets: Dict[str, pd.DataFrame]) -> List[str]:
    """Return unique column names found across all sheets."""
    columns: List[str] = []

    for df in raw_sheets.values():
        for col in df.columns:
            col_name = str(col)
            if col_name not in columns:
                columns.append(col_name)

    return columns


def safe_sheet_name(name: str) -> str:
    """Create a safe Excel sheet name capped at 31 characters."""
    cleaned = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(name))
    cleaned = cleaned.strip()

    if not cleaned:
        cleaned = "Sheet"

    return cleaned[:31]


def extract_skus(
    uploaded_file,
    list_label: str,
    explicit_column: Optional[str] = None,
    selected_sheets: Optional[Iterable[str]] = None,
) -> ExtractionResult:
    """Extract normalized SKUs from selected sheets in an uploaded workbook/file."""
    raw_sheets = read_uploaded_file(uploaded_file)
    record_rows: List[dict] = []
    detection_rows: List[dict] = []

    for sheet_name, df in raw_sheets.items():
        if selected_sheets is not None and sheet_name not in selected_sheets:
            continue
        df = df.dropna(how="all").dropna(axis=1, how="all")

        if df.empty:
            detection_rows.append(
                {
                    "List": list_label,
                    "File": uploaded_file.name,
                    "Sheet": sheet_name,
                    "Selected Column": "",
                    "Detection Method": "empty sheet skipped",
                    "Extracted SKUs": 0,
                }
            )
            continue

        if explicit_column and explicit_column != "Auto-detect":
            matches = [
                col
                for col in df.columns
                if str(col).strip().lower() == explicit_column.strip().lower()
            ]

            if not matches:
                detection_rows.append(
                    {
                        "List": list_label,
                        "File": uploaded_file.name,
                        "Sheet": sheet_name,
                        "Selected Column": "",
                        "Detection Method": (
                            f"selected column '{explicit_column}' not found on this sheet"
                        ),
                        "Extracted SKUs": 0,
                    }
                )
                continue

            selected_col = matches[0]
            reason = "manual column override"
        else:
            selected_col, reason = choose_sku_column(df)

        sheet_count = 0

        for idx, raw_value in df[selected_col].items():
            sku = normalize_sku(raw_value)

            if not sku:
                continue

            sheet_count += 1
            record_rows.append(
                {
                    "List": list_label,
                    "SKU": sku,
                    "Source File": uploaded_file.name,
                    "Sheet": sheet_name,
                    "Column": str(selected_col),
                    "Row": int(idx) + 2,
                    "Raw Value": raw_value,
                }
            )

        detection_rows.append(
            {
                "List": list_label,
                "File": uploaded_file.name,
                "Sheet": sheet_name,
                "Selected Column": str(selected_col),
                "Detection Method": reason,
                "Extracted SKUs": sheet_count,
            }
        )

    records = pd.DataFrame(
        record_rows,
        columns=[
            "List",
            "SKU",
            "Source File",
            "Sheet",
            "Column",
            "Row",
            "Raw Value",
        ],
    )

    detection = pd.DataFrame(
        detection_rows,
        columns=[
            "List",
            "File",
            "Sheet",
            "Selected Column",
            "Detection Method",
            "Extracted SKUs",
        ],
    )

    return ExtractionResult(
        records=records,
        detection=detection,
        raw_sheets=raw_sheets,
    )


def compare_skus(
    records_a: pd.DataFrame,
    records_b: pd.DataFrame,
    label_a: str,
    label_b: str,
) -> dict:
    """Build overlap and missing SKU outputs."""
    set_a = set(records_a["SKU"].dropna().unique()) if not records_a.empty else set()
    set_b = set(records_b["SKU"].dropna().unique()) if not records_b.empty else set()

    in_both = sorted(set_a & set_b)
    only_a = sorted(set_a - set_b)
    only_b = sorted(set_b - set_a)
    all_skus = sorted(set_a | set_b)

    reconciliation = pd.DataFrame({"SKU": all_skus})

    if reconciliation.empty:
        reconciliation = pd.DataFrame(
            columns=[
                "SKU",
                f"In {label_a}",
                f"In {label_b}",
                "Status",
            ]
        )
    else:
        reconciliation[f"In {label_a}"] = reconciliation["SKU"].isin(set_a)
        reconciliation[f"In {label_b}"] = reconciliation["SKU"].isin(set_b)

        reconciliation["Status"] = reconciliation.apply(
            lambda row: (
                "In Both"
                if row[f"In {label_a}"] and row[f"In {label_b}"]
                else f"Missing from {label_b}"
                if row[f"In {label_a}"]
                else f"Missing from {label_a}"
            ),
            axis=1,
        )

    summary = pd.DataFrame(
        [
            [f"Unique SKUs in {label_a}", len(set_a)],
            [f"Unique SKUs in {label_b}", len(set_b)],
            ["SKUs in both files", len(in_both)],
            [f"SKUs only in {label_a}", len(only_a)],
            [f"SKUs only in {label_b}", len(only_b)],
            [f"SKUs missing from {label_b}", len(only_a)],
            [f"SKUs missing from {label_a}", len(only_b)],
        ],
        columns=["Metric", "Value"],
    )

    return {
        "summary": summary,
        "in_both": pd.DataFrame({"SKU": in_both}),
        "only_a": pd.DataFrame({"SKU": only_a}),
        "only_b": pd.DataFrame({"SKU": only_b}),
        "reconciliation": reconciliation,
    }


def add_excel_formatting(writer: pd.ExcelWriter, sheet_names: Iterable[str]) -> None:
    """Apply light formatting using openpyxl."""
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    for sheet_name in sheet_names:
        worksheet = writer.sheets.get(sheet_name)

        if worksheet is None:
            continue

        worksheet.freeze_panes = "A2"

        # Format header row.
        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(
                start_color="D9EAF7",
                end_color="D9EAF7",
                fill_type="solid",
            )

        # Auto-size columns, capped to avoid very wide columns.
        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column_cells[0].column)

            for cell in column_cells:
                value = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, len(value))

            worksheet.column_dimensions[column_letter].width = min(max_length + 2, 45)


def build_excel_report(
    comparison: dict,
    records_a: pd.DataFrame,
    records_b: pd.DataFrame,
    detection: pd.DataFrame,
    label_a: str,
    label_b: str,
) -> bytes:
    """Create a downloadable Excel reconciliation workbook."""
    output = io.BytesIO()

    sheet_only_a = safe_sheet_name(f"Only {label_a}")
    sheet_only_b = safe_sheet_name(f"Only {label_b}")

    # Avoid duplicate sheet names if the two files have similar names.
    if sheet_only_a == sheet_only_b:
        sheet_only_a = safe_sheet_name(f"Only File A")
        sheet_only_b = safe_sheet_name(f"Only File B")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        comparison["summary"].to_excel(
            writer,
            index=False,
            sheet_name="Summary",
        )

        comparison["in_both"].to_excel(
            writer,
            index=False,
            sheet_name="In Both",
        )

        comparison["only_a"].to_excel(
            writer,
            index=False,
            sheet_name=sheet_only_a,
        )

        comparison["only_b"].to_excel(
            writer,
            index=False,
            sheet_name=sheet_only_b,
        )

        comparison["reconciliation"].to_excel(
            writer,
            index=False,
            sheet_name="Full Reconciliation",
        )

        pd.concat([records_a, records_b], ignore_index=True).to_excel(
            writer,
            index=False,
            sheet_name="Source Details",
        )

        detection.to_excel(
            writer,
            index=False,
            sheet_name="Column Detection",
        )

        add_excel_formatting(writer, writer.sheets.keys())

    output.seek(0)
    return output.getvalue()


def render_metric_row(comparison: dict, label_a: str, label_b: str) -> None:
    """Render Streamlit metric cards."""
    summary = comparison["summary"]
    values = dict(zip(summary["Metric"], summary["Value"]))

    cols = st.columns(5)

    cols[0].metric(
        f"Unique in {label_a}",
        values.get(f"Unique SKUs in {label_a}", 0),
    )

    cols[1].metric(
        f"Unique in {label_b}",
        values.get(f"Unique SKUs in {label_b}", 0),
    )

    cols[2].metric(
        "In Both",
        values.get("SKUs in both files", 0),
    )

    cols[3].metric(
        f"Only {label_a}",
        values.get(f"SKUs only in {label_a}", 0),
    )

    cols[4].metric(
        f"Only {label_b}",
        values.get(f"SKUs only in {label_b}", 0),
    )


def main() -> None:
    st.set_page_config(
        page_title="File Comparison",
        page_icon="🔎",
        layout="wide",
    )

    st.title("File Comparison")

    st.caption(
        "v1.5.1 | Upload two CSV or Excel files to compare SKU/Product overlap and identify "
        "items missing from either file. SKUs are normalized as 5- or 6-character "
        "alphanumeric values."
    )

    with st.sidebar:
        st.header("Settings")

        show_source_details = st.checkbox(
            "Show source detail tables",
            value=True,
        )

        st.divider()

        st.write("Accepted files: CSV, XLS, XLSX, XLSM")

        st.write(
            "Default column detection prioritizes headers like SKU, Product, Part, "
            "Item, and Material."
        )

    col_a, col_b = st.columns(2)

    with col_a:
        file_a = st.file_uploader(
            "Upload 1st File",
            type=SUPPORTED_FILE_TYPES,
            key="file_a",
        )

    with col_b:
        file_b = st.file_uploader(
            "Upload 2nd File",
            type=SUPPORTED_FILE_TYPES,
            key="file_b",
        )

    if not file_a or not file_b:
        st.info("Upload both files to start the reconciliation.")
        return

    # Use actual document names after upload to prevent confusion.
    label_a = file_a.name
    label_b = file_b.name

    st.success(
        f"Comparing `{label_a}` against `{label_b}`."
    )

    try:
        sheets_a = read_uploaded_file(file_a)
        sheets_b = read_uploaded_file(file_b)
    except Exception as exc:
        st.error(f"Could not read one of the uploaded files: {exc}")
        return

    col_sheet_a, col_sheet_b = st.columns(2)

    with col_sheet_a:
        sheets_list_a = list(sheets_a.keys())
        selected_sheets_a = st.multiselect(
            f"Select sheets to compare for {label_a}",
            options=sheets_list_a,
            default=[sheets_list_a[0]] if sheets_list_a else [],
            key="sheets_a",
        )
        if not selected_sheets_a:
            st.warning("Please select at least one sheet.")
            return

    with col_sheet_b:
        sheets_list_b = list(sheets_b.keys())
        selected_sheets_b = st.multiselect(
            f"Select sheets to compare for {label_b}",
            options=sheets_list_b,
            default=[sheets_list_b[0]] if sheets_list_b else [],
            key="sheets_b",
        )
        if not selected_sheets_b:
            st.warning("Please select at least one sheet.")
            return

    col_select_a, col_select_b = st.columns(2)

    filtered_sheets_a = {k: v for k, v in sheets_a.items() if k in selected_sheets_a}
    filtered_sheets_b = {k: v for k, v in sheets_b.items() if k in selected_sheets_b}

    with col_select_a:
        column_a = st.selectbox(
            f"SKU/Product column for {label_a}",
            options=["Auto-detect"] + get_column_options(filtered_sheets_a),
            index=0,
            key="column_a",
        )

    with col_select_b:
        column_b = st.selectbox(
            f"SKU/Product column for {label_b}",
            options=["Auto-detect"] + get_column_options(filtered_sheets_b),
            index=0,
            key="column_b",
        )

    # Reset file pointers after the preview read above.
    file_a.seek(0)
    file_b.seek(0)

    try:
        result_a = extract_skus(
            uploaded_file=file_a,
            list_label=label_a,
            explicit_column=column_a,
            selected_sheets=selected_sheets_a,
        )

        result_b = extract_skus(
            uploaded_file=file_b,
            list_label=label_b,
            explicit_column=column_b,
            selected_sheets=selected_sheets_b,
        )

    except Exception as exc:
        st.error(f"Could not extract SKUs: {exc}")
        return

    comparison = compare_skus(
        records_a=result_a.records,
        records_b=result_b.records,
        label_a=label_a,
        label_b=label_b,
    )

    detection = pd.concat(
        [result_a.detection, result_b.detection],
        ignore_index=True,
    )

    st.subheader("Results")

    render_metric_row(
        comparison=comparison,
        label_a=label_a,
        label_b=label_b,
    )

    report_bytes = build_excel_report(
        comparison=comparison,
        records_a=result_a.records,
        records_b=result_b.records,
        detection=detection,
        label_a=label_a,
        label_b=label_b,
    )

    st.download_button(
        label="Download Excel Reconciliation Report",
        data=report_bytes,
        file_name="sku_product_reconciliation_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    tab_both, tab_missing_b, tab_missing_a, tab_full, tab_detection = st.tabs(
        [
            "In Both",
            f"Missing from {label_b}",
            f"Missing from {label_a}",
            "Full Reconciliation",
            "Column Detection",
        ]
    )

    with tab_both:
        st.write(f"SKUs found in both `{label_a}` and `{label_b}`.")
        st.dataframe(
            comparison["in_both"],
            use_container_width=True,
            hide_index=True,
        )

    with tab_missing_b:
        st.write(f"SKUs found in `{label_a}` but missing from `{label_b}`.")
        st.dataframe(
            comparison["only_a"],
            use_container_width=True,
            hide_index=True,
        )

    with tab_missing_a:
        st.write(f"SKUs found in `{label_b}` but missing from `{label_a}`.")
        st.dataframe(
            comparison["only_b"],
            use_container_width=True,
            hide_index=True,
        )

    with tab_full:
        st.write("Complete SKU reconciliation across both files.")
        st.dataframe(
            comparison["reconciliation"],
            use_container_width=True,
            hide_index=True,
        )

    with tab_detection:
        st.write("Column detection and extraction details for each uploaded file.")
        st.dataframe(
            detection,
            use_container_width=True,
            hide_index=True,
        )

    if show_source_details:
        with st.expander("Source details", expanded=False):
            st.write(f"Extracted records from `{label_a}`")
            st.dataframe(
                result_a.records,
                use_container_width=True,
                hide_index=True,
            )

            st.write(f"Extracted records from `{label_b}`")
            st.dataframe(
                result_b.records,
                use_container_width=True,
                hide_index=True,
            )


if __name__ == "__main__":
    main()