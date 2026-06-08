# Coordinator Dashboard (v1.5.1)

A central hub for coordinator tools, production file lookup, and SKU reconciliation.

## Features

- **📁 Doc Finder**: Search Stock Request folders for shot lists and delivery lists using MSM project numbers, descriptions, file names, month folders, date folders, and project folder names.
- **🔎 SKU Finder**: Search for specific SKUs across file names, folder paths, and Excel/CSV file contents to locate which project or list contains a specific item.
- **🔎 File Comparison**: Upload two CSV or Excel workbooks to compare SKU/Product overlap, identify items missing from either file, select specific sheets to run comparison on, and download a detailed Excel reconciliation report.

## Setup and Running

1. Install requirements:
   ```bash
   pip install -r requirements.txt
   ```
2. Run the Streamlit application:
   ```bash
   streamlit run Home.py
   ```
