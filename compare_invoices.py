#!/usr/bin/env python3
"""
Compare GSTR-2B and Inward Excel files and generate reconciliation output.

Input files:
    - GSTR-2B Template Version 22-23.xlsx
    - Standard Inward Template_22-23.xlsx

Output file:
    - Invoice_Comparison_Result.xlsx
      Sheets: Matched_Data, Only_in_GSTR2B, Only_in_Inward
"""

import glob
import os
import re
from datetime import datetime

import pandas as pd


FILE_GSTR = "GSTR-2B Template Version 22-23.xlsx"
FILE_INWARD = "Standard Inward Template_22-23.xlsx"
OUTPUT = "Invoice_Comparison_Result.xlsx"

KEY_GSTR_HINT = "Invoice Number"
KEY_INWARD_HINT = "Document Number"

PREFERRED_GSTR_SHEETS = ["B2B"]
PREFERRED_INWARD_SHEETS = ["Inward Supply (Registered-B2B)"]


def normalize_text(value) -> str:
    """Normalize for key matching/comparison."""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    text = re.sub(r"^([+-]?\d+)\.0$", r"\1", text)
    return re.sub(r"\s+", " ", text).upper()


def locate_file(pattern: str) -> str:
    """Locate exact filename or first matching variant in current directory."""
    if os.path.exists(pattern):
        return pattern
    base = os.path.splitext(pattern)[0]
    matches = glob.glob(f"{base}*.xlsx")
    if matches:
        print(f"warning: using '{matches[0]}' for pattern '{pattern}'")
        return matches[0]
    raise FileNotFoundError(f"could not locate file matching '{pattern}' in cwd")


def _norm_header(text) -> str:
    return str(text).strip().lower()


def _is_unnamed_header(col) -> bool:
    name = str(col).strip()
    return name == "" or name.lower() == "nan" or name.lower().startswith("unnamed:")


def _sanitize_headers(raw_cols: list, parent_row: list | None = None) -> list[str]:
    """
    Replace Unnamed/blank headers using parent row labels.
    Keeps source titles while avoiding unusable Unnamed columns.
    """
    cols = []
    used = {}
    for idx, col in enumerate(raw_cols):
        current = "" if col is None else str(col).strip()
        candidate = current
        if _is_unnamed_header(current):
            parent_val = ""
            if parent_row is not None and idx < len(parent_row):
                raw_parent = parent_row[idx]
                if not pd.isna(raw_parent):
                    parent_val = str(raw_parent).strip()
            candidate = parent_val if parent_val else f"Column_{idx + 1}"

        if candidate in used:
            used[candidate] += 1
            candidate = f"{candidate}_{used[candidate]}"
        else:
            used[candidate] = 1
        cols.append(candidate)
    return cols


def read_table_with_key(path: str, key_hint: str, preferred_sheets=None, scan_rows: int = 50):
    """
    Detect sheet + header row containing key_hint and read table from that row.
    Supports templates with title rows above real headers.
    """
    xl = pd.ExcelFile(path)
    sheets = list(xl.sheet_names)

    if preferred_sheets:
        preferred = [s for s in preferred_sheets if s in sheets]
        others = [s for s in sheets if s not in preferred]
        sheets = preferred + others

    target = _norm_header(key_hint)

    for sheet in sheets:
        preview = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, nrows=scan_rows)
        for header_idx, row in preview.iterrows():
            values = {_norm_header(v) for v in row.tolist() if _norm_header(v) not in {"", "nan"}}
            if target in values:
                df = pd.read_excel(path, sheet_name=sheet, header=header_idx, dtype=str)
                parent_row = preview.iloc[header_idx - 1].tolist() if header_idx > 0 else None
                df.columns = _sanitize_headers(df.columns.tolist(), parent_row=parent_row)
                return df, sheet, header_idx

    raise KeyError(
        f"column '{key_hint}' not found in any sheet of '{path}' while scanning first {scan_rows} rows"
    )


def find_column(df: pd.DataFrame, desired: str):
    """Find a column case-insensitively."""
    target = desired.strip().lower()
    for col in df.columns:
        if str(col).strip().lower() == target:
            return col
    return None


def find_first_existing(df: pd.DataFrame, candidates: list[str]):
    """Return first column present from candidates."""
    for name in candidates:
        col = find_column(df, name)
        if col is not None:
            return col
    return None


def normalize_series(series: pd.Series) -> pd.Series:
    return series.map(normalize_text)


def comparison_pairs(gstr_df: pd.DataFrame, inward_df: pd.DataFrame):
    """Column map for mismatch detection: (label, gstr_col, inward_col)."""
    pairs = []

    gstin_g = find_first_existing(gstr_df, ["GSTIN", "GSTIN of supplier", "Supplier GSTIN"])
    gstin_i = find_first_existing(inward_df, ["GSTIN", "Supplier GSTIN"])
    if gstin_g and gstin_i:
        pairs.append(("GSTIN", gstin_g, gstin_i))

    supplier_g = find_first_existing(gstr_df, ["Supplier Name", "Trade/Legal name"])
    supplier_i = find_first_existing(inward_df, ["Supplier Name"])
    if supplier_g and supplier_i:
        pairs.append(("Supplier Name", supplier_g, supplier_i))

    inv_no_g = find_first_existing(gstr_df, ["Invoice Number", "Invoice number"])
    doc_no_i = find_first_existing(inward_df, ["Document Number"])
    if inv_no_g and doc_no_i:
        pairs.append(("Invoice Number", inv_no_g, doc_no_i))

    inv_date_g = find_first_existing(gstr_df, ["Invoice Date"])
    doc_date_i = find_first_existing(inward_df, ["Document Date"])
    if inv_date_g and doc_date_i:
        pairs.append(("Invoice Date", inv_date_g, doc_date_i))

    inv_val_g = find_first_existing(gstr_df, ["Invoice Value", "Invoice Value(₹)"])
    inv_val_i = find_first_existing(inward_df, ["Invoice Value", "Invoice Value (Rs.)"])
    if inv_val_g and inv_val_i:
        pairs.append(("Invoice Value", inv_val_g, inv_val_i))

    tax_val_g = find_first_existing(gstr_df, ["Taxable Value", "Taxable Value (₹)"])
    tax_val_i = find_first_existing(inward_df, ["Taxable Value", "Taxable Value (Rs.)"])
    if tax_val_g and tax_val_i:
        pairs.append(("Taxable Value", tax_val_g, tax_val_i))

    return pairs


def get_merged_column_name(col_name: str, left_cols: set[str], right_cols: set[str], side: str) -> str:
    """Resolve merged output column name considering suffixes."""
    if col_name in left_cols and col_name in right_cols:
        return f"{col_name}_GSTR" if side == "left" else f"{col_name}_Inward"
    return col_name


def mismatch_columns_for_row(row: pd.Series, pairs_merged: list[tuple[str, str, str]]) -> str:
    """Build mismatch summary for one matched row."""
    mismatches = []
    for label, g_col, i_col in pairs_merged:
        left_val = normalize_text(row.get(g_col, ""))
        right_val = normalize_text(row.get(i_col, ""))
        if left_val != right_val:
            mismatches.append(label)
    return "No Mismatch" if not mismatches else ", ".join(mismatches)


def write_results(matched: pd.DataFrame, only_gstr: pd.DataFrame, only_inward: pd.DataFrame):
    out_path = OUTPUT
    try:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            matched.to_excel(writer, sheet_name="Matched_Data", index=False)
            only_gstr.to_excel(writer, sheet_name="Only_in_GSTR2B", index=False)
            only_inward.to_excel(writer, sheet_name="Only_in_Inward", index=False)
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = f"{os.path.splitext(OUTPUT)[0]}_{ts}.xlsx"
        print(f"warning: '{OUTPUT}' is locked/open. Writing to '{out_path}' instead.")
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            matched.to_excel(writer, sheet_name="Matched_Data", index=False)
            only_gstr.to_excel(writer, sheet_name="Only_in_GSTR2B", index=False)
            only_inward.to_excel(writer, sheet_name="Only_in_Inward", index=False)
    return out_path


def main():
    path_gstr = locate_file(FILE_GSTR)
    path_inward = locate_file(FILE_INWARD)

    gstr_df, gstr_sheet, gstr_header_idx = read_table_with_key(
        path_gstr, KEY_GSTR_HINT, preferred_sheets=PREFERRED_GSTR_SHEETS
    )
    inward_df, inward_sheet, inward_header_idx = read_table_with_key(
        path_inward, KEY_INWARD_HINT, preferred_sheets=PREFERRED_INWARD_SHEETS
    )

    print(
        f"using GSTR sheet '{gstr_sheet}' header row {gstr_header_idx}; "
        f"Inward sheet '{inward_sheet}' header row {inward_header_idx}"
    )

    gstr_key_col = find_first_existing(gstr_df, ["Invoice Number", "Invoice number"])
    inward_key_col = find_first_existing(inward_df, ["Document Number"])
    if gstr_key_col is None:
        raise KeyError(f"Invoice Number column not found in GSTR file: {list(gstr_df.columns)}")
    if inward_key_col is None:
        raise KeyError(
            f"Document Number column not found in Inward file: {list(inward_df.columns)}"
        )

    # Keep original columns untouched; use helper keys for matching.
    gstr_df["_match_key"] = normalize_series(gstr_df[gstr_key_col])
    inward_df["_match_key"] = normalize_series(inward_df[inward_key_col])
    gstr_df["_rowid_gstr"] = range(len(gstr_df))
    inward_df["_rowid_inward"] = range(len(inward_df))

    gstr_nonblank = gstr_df[gstr_df["_match_key"] != ""].copy()
    inward_nonblank = inward_df[inward_df["_match_key"] != ""].copy()

    merged = gstr_nonblank.merge(
        inward_nonblank,
        on="_match_key",
        how="outer",
        indicator=True,
        suffixes=("_GSTR", "_Inward"),
    )

    matched = merged[merged["_merge"] == "both"].copy()
    only_gstr = merged[merged["_merge"] == "left_only"].copy()
    only_inward = merged[merged["_merge"] == "right_only"].copy()

    # Resolve merged column names for mismatch comparison.
    left_cols = set(gstr_df.columns)
    right_cols = set(inward_df.columns)
    pairs = comparison_pairs(gstr_df, inward_df)
    pairs_merged = []
    for label, g_col, i_col in pairs:
        g_name = get_merged_column_name(g_col, left_cols, right_cols, side="left")
        i_name = get_merged_column_name(i_col, left_cols, right_cols, side="right")
        if g_name in matched.columns and i_name in matched.columns:
            pairs_merged.append((label, g_name, i_name))

    if matched.empty:
        matched["Mismatch_Columns"] = pd.Series(dtype=str)
    else:
        matched["Mismatch_Columns"] = matched.apply(
            lambda row: mismatch_columns_for_row(row, pairs_merged), axis=1
        )

    # Remove helper columns and keep Mismatch_Columns at the end.
    helper_cols = ["_match_key", "_rowid_gstr", "_rowid_inward", "_merge"]
    matched.drop(columns=helper_cols, inplace=True, errors="ignore")
    only_gstr.drop(columns=helper_cols, inplace=True, errors="ignore")
    only_inward.drop(columns=helper_cols, inplace=True, errors="ignore")

    if "Mismatch_Columns" in matched.columns:
        non_mismatch_cols = [c for c in matched.columns if c != "Mismatch_Columns"]
        matched = matched[non_mismatch_cols + ["Mismatch_Columns"]]

    out_path = write_results(matched, only_gstr, only_inward)
    print(f"comparison complete; results written to '{out_path}'")


if __name__ == "__main__":
    main()
