#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 Excel → JSON Converter
================================================================================
 Author: Mohammadhossein Narang
 Repository: https://github.com/<your-username>/excel-to-json
 License: MIT

 Description:
   A universal converter that transforms Excel spreadsheets (.xlsx, .xls)
   into structured JSON files.

   • Reads any Excel file with headers
   • Automatically detects columns
   • Handles empty cells gracefully
   • Supports both “list of records” and “key-value mapping” outputs
   • Outputs clean, UTF-8 encoded JSON with indentation

 Requirements:
   pip install pandas openpyxl

 Example:
   python excel_to_json.py --input data.xlsx --output data.json --sheet 0

================================================================================
"""

import argparse
import os
import json
import pandas as pd

# -----------------------------------------------------------------------------
# FUNCTION: convert_excel_to_json
# -----------------------------------------------------------------------------
def convert_excel_to_json(input_excel, output_json, sheet_name=0, key_column=None):
    """
    Converts an Excel file into a JSON file.

    Parameters
    ----------
    input_excel : str
        Path to the Excel file to be converted.
    output_json : str
        Path to save the resulting JSON file.
    sheet_name : str or int, optional
        Sheet name or index to read from. Default is the first sheet (0).
    key_column : str, optional
        If provided, that column will be used as the dictionary key in JSON output.
        Otherwise, output will be a list of row dictionaries.

    Returns
    -------
    None
    """

    # -------------------------------------------------------------------------
    # 1️⃣ Validate file existence
    # -------------------------------------------------------------------------
    if not os.path.exists(input_excel):
        raise FileNotFoundError(f"❌ Excel file not found: {input_excel}")

    print(f"📘 Reading Excel file: {input_excel}")

    # -------------------------------------------------------------------------
    # 2️⃣ Read Excel file using pandas
    # -------------------------------------------------------------------------
    df = pd.read_excel(input_excel, sheet_name=sheet_name)
    df.columns = [str(c).strip() for c in df.columns]  # Clean column headers
    df = df.fillna("")  # Replace NaN with empty strings

    # -------------------------------------------------------------------------
    # 3️⃣ Convert to JSON structure
    # -------------------------------------------------------------------------
    if key_column and key_column in df.columns:
        # Option B — key-value mapping
        records = {
            str(row[key_column]).strip(): {
                k: v for k, v in row.items() if k != key_column
            }
            for _, row in df.iterrows()
        }
        print(f"🔑 Using column '{key_column}' as dictionary keys.")
    else:
        # Option A — list of records
        records = df.to_dict(orient="records")
        print("📄 Exporting as list of row dictionaries.")

    # -------------------------------------------------------------------------
    # 4️⃣ Save JSON to file
    # -------------------------------------------------------------------------
    with open(output_json, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)

    print(f"✅ JSON file successfully created → {output_json}")


# -----------------------------------------------------------------------------
# MAIN EXECUTION BLOCK
# -----------------------------------------------------------------------------
if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Convert Excel (.xlsx/.xls) files to JSON format."
    )
    parser.add_argument("--input", "-i", required=True, help="Path to Excel file")
    parser.add_argument("--output", "-o", required=True, help="Output JSON file path")
    parser.add_argument(
        "--sheet",
        "-s",
        default=0,
        help="Sheet index or name to read (default: first sheet)",
    )
    parser.add_argument(
        "--key",
        "-k",
        default=None,
        help="Optional column name to use as dictionary key",
    )

    args = parser.parse_args()

    convert_excel_to_json(
        input_excel=args.input,
        output_json=args.output,
        sheet_name=args.sheet,
        key_column=args.key,
    )
