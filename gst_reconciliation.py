#!/usr/bin/env python3
"""
GST reconciliation between GSTR-2B and Purchase Register workbooks.

Inputs:
    - GSTR-2B Template Version 22-23.xlsx (or a filename variant that starts with it)
    - Standard Inward Template_22-23.xlsx

Output:
    - GST_Reconciliation_Result.xlsx
"""

from __future__ import annotations

import glob
import os
import re
from dataclasses import dataclass
from datetime import datetime

import pandas as pd


FILE_GSTR = "GSTR-2B Template Version 22-23.xlsx"
FILE_PR = "Standard Inward Template_22-23.xlsx"
OUTPUT_FILE = "GST_Reconciliation_Result.xlsx"
TOLERANCE = 100.0

GSTR_KEY_HINT = "Invoice number"
PR_KEY_HINT = "Document Number"

PREFERRED_GSTR_SHEETS = ["B2B"]
PREFERRED_PR_SHEETS = ["Inward Supply (Registered-B2B)"]


@dataclass(frozen=True)
class ColumnMapping:
    gstn: str
    supplier_name: str
    invoice_number: str
    invoice_date: str
    taxable_value: str
    igst: str
    cgst: str
    sgst: str


def locate_file(pattern: str) -> str:
    if os.path.exists(pattern):
        return pattern

    stem = os.path.splitext(pattern)[0]
    matches = sorted(glob.glob(f"{stem}*.xlsx"))
    if matches:
        print(f"warning: using '{matches[0]}' for pattern '{pattern}'")
        return matches[0]

    raise FileNotFoundError(f"could not locate file matching '{pattern}' in '{os.getcwd()}'")


def normalize_header(value: object) -> str:
    text = "" if value is None else str(value).strip()
    text = text.replace("\n", " ")
    text = re.sub(r"\s+", " ", text)
    return text.lower()


def is_blank_header(value: object) -> bool:
    text = normalize_header(value)
    return text in {"", "nan"} or text.startswith("unnamed:")


def sanitize_headers(raw_cols: list[object], parent_row: list[object] | None = None) -> list[str]:
    cleaned: list[str] = []
    seen: dict[str, int] = {}

    for idx, col in enumerate(raw_cols):
        candidate = "" if col is None else str(col).strip()
        if is_blank_header(candidate):
            parent_value = ""
            if parent_row is not None and idx < len(parent_row) and not pd.isna(parent_row[idx]):
                parent_value = str(parent_row[idx]).strip()
            candidate = parent_value or f"Column_{idx + 1}"

        if candidate in seen:
            seen[candidate] += 1
            candidate = f"{candidate}_{seen[candidate]}"
        else:
            seen[candidate] = 1
        cleaned.append(candidate)

    return cleaned


def read_table_with_key(
    path: str,
    key_hint: str,
    preferred_sheets: list[str] | None = None,
    scan_rows: int = 50,
) -> tuple[pd.DataFrame, str, int]:
    workbook = pd.ExcelFile(path)
    sheets = list(workbook.sheet_names)

    if preferred_sheets:
        preferred = [sheet for sheet in preferred_sheets if sheet in sheets]
        others = [sheet for sheet in sheets if sheet not in preferred]
        sheets = preferred + others

    target = normalize_header(key_hint)

    for sheet in sheets:
        preview = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object, nrows=scan_rows)
        for header_row, row in preview.iterrows():
            values = {normalize_header(value) for value in row.tolist() if normalize_header(value) not in {"", "nan"}}
            if target in values:
                df = pd.read_excel(path, sheet_name=sheet, header=header_row, dtype=object)
                parent_row = preview.iloc[header_row - 1].tolist() if header_row > 0 else None
                df.columns = sanitize_headers(df.columns.tolist(), parent_row=parent_row)
                return df, sheet, header_row

    raise KeyError(f"could not find header '{key_hint}' in workbook '{path}'")


def find_first_matching_column(df: pd.DataFrame, candidates: list[str]) -> str:
    normalized_to_original = {normalize_header(col): col for col in df.columns}
    for candidate in candidates:
        matched = normalized_to_original.get(normalize_header(candidate))
        if matched is not None:
            return matched
    raise KeyError(f"none of the expected columns were found: {candidates}")


def clean_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    text = re.sub(r"^([+-]?\d+)\.0$", r"\1", text)
    text = re.sub(r"\s+", " ", text)
    return text.upper()


def clean_invoice_number(value: object) -> str:
    return re.sub(r"[^0-9]", "", clean_text(value))


def clean_numeric(series: pd.Series) -> pd.Series:
    text = series.astype(str).str.replace(",", "", regex=False).str.strip()
    text = text.replace({"": None, "nan": None, "None": None, "NaT": None})
    return pd.to_numeric(text, errors="coerce").fillna(0.0)


def clean_date(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce", dayfirst=False)


def month_period(series: pd.Series) -> pd.Series:
    return clean_date(series).dt.to_period("M").astype("string").fillna("")


def build_mapping_gstr(df: pd.DataFrame) -> ColumnMapping:
    return ColumnMapping(
        gstn=find_first_matching_column(df, ["GSTIN of supplier", "GSTIN", "Supplier GSTIN"]),
        supplier_name=find_first_matching_column(df, ["Trade/Legal name", "Supplier Name"]),
        invoice_number=find_first_matching_column(df, ["Invoice number", "Invoice Number"]),
        invoice_date=find_first_matching_column(df, ["Invoice Date"]),
        taxable_value=find_first_matching_column(df, ["Taxable Value (₹)", "Taxable Value"]),
        igst=find_first_matching_column(df, ["Integrated Tax(₹)", "IGST", "IGST (Rs.)"]),
        cgst=find_first_matching_column(df, ["Central Tax(₹)", "CGST", "CGST (Rs.)"]),
        sgst=find_first_matching_column(df, ["State/UT Tax(₹)", "SGST/UTGST (Rs.)", "SGST (Rs.)"]),
    )


def build_mapping_pr(df: pd.DataFrame) -> ColumnMapping:
    return ColumnMapping(
        gstn=find_first_matching_column(df, ["Supplier GSTIN", "GSTIN", "GSTIN of supplier"]),
        supplier_name=find_first_matching_column(df, ["Supplier Name", "Trade/Legal name"]),
        invoice_number=find_first_matching_column(df, ["Document Number", "Invoice Number"]),
        invoice_date=find_first_matching_column(df, ["Document Date", "Invoice Date"]),
        taxable_value=find_first_matching_column(df, ["Taxable Value (Rs.)", "Taxable Value"]),
        igst=find_first_matching_column(df, ["IGST (Rs.)", "Integrated Tax(₹)", "IGST"]),
        cgst=find_first_matching_column(df, ["CGST (Rs.)", "Central Tax(₹)", "CGST"]),
        sgst=find_first_matching_column(df, ["SGST/UTGST (Rs.)", "State/UT Tax(₹)", "SGST"]),
    )


def prepare_dataset(df: pd.DataFrame, mapping: ColumnMapping, prefix: str) -> pd.DataFrame:
    prepared = df.copy()
    prepared[f"{prefix}_row_id"] = range(len(prepared))
    prepared[f"{prefix}_gstn_key"] = prepared[mapping.gstn].map(clean_text)
    prepared[f"{prefix}_supplier_key"] = prepared[mapping.supplier_name].map(clean_text)
    prepared[f"{prefix}_invoice_key"] = prepared[mapping.invoice_number].map(clean_text)
    prepared[f"{prefix}_sorted_invoice_key"] = prepared[mapping.invoice_number].map(clean_invoice_number)
    prepared[f"{prefix}_invoice_date_key"] = clean_date(prepared[mapping.invoice_date])
    prepared[f"{prefix}_month_key"] = month_period(prepared[mapping.invoice_date])
    prepared[f"{prefix}_taxable_value_key"] = clean_numeric(prepared[mapping.taxable_value])
    prepared[f"{prefix}_igst_key"] = clean_numeric(prepared[mapping.igst])
    prepared[f"{prefix}_cgst_key"] = clean_numeric(prepared[mapping.cgst])
    prepared[f"{prefix}_sgst_key"] = clean_numeric(prepared[mapping.sgst])
    prepared[f"{prefix}_total_tax_key"] = (
        prepared[f"{prefix}_igst_key"]
        + prepared[f"{prefix}_cgst_key"]
        + prepared[f"{prefix}_sgst_key"]
    )
    return prepared


def build_candidates(
    govt_df: pd.DataFrame,
    pr_df: pd.DataFrame,
    join_pairs: list[tuple[str, str]],
    exact_pairs: list[tuple[str, str]] | None = None,
    tolerance_pairs: list[tuple[str, str]] | None = None,
) -> pd.DataFrame:
    exact_pairs = exact_pairs or []
    tolerance_pairs = tolerance_pairs or []

    left_on = [left for left, _ in join_pairs]
    right_on = [right for _, right in join_pairs]
    candidates = govt_df.merge(pr_df, how="inner", left_on=left_on, right_on=right_on, suffixes=("_Govt", "_PR"))

    if candidates.empty:
        return candidates

    for left_col, right_col in exact_pairs:
        candidates = candidates[candidates[left_col].eq(candidates[right_col])]

    if candidates.empty:
        return candidates

    diff_columns: list[str] = []
    for left_col, right_col in tolerance_pairs:
        diff_name = f"_diff_{left_col}_{right_col}"
        candidates[diff_name] = (candidates[left_col] - candidates[right_col]).abs()
        candidates = candidates[candidates[diff_name] <= TOLERANCE]
        diff_columns.append(diff_name)

    if candidates.empty:
        return candidates

    if diff_columns:
        candidates["_diff_score"] = candidates[diff_columns].sum(axis=1)
    else:
        candidates["_diff_score"] = 0.0

    candidates["_govt_row"] = candidates["Govt_row_id"]
    candidates["_pr_row"] = candidates["PR_row_id"]
    candidates = candidates.sort_values(["_diff_score", "_govt_row", "_pr_row"]).reset_index(drop=True)
    return candidates


def select_one_to_one_matches(candidates: pd.DataFrame) -> pd.DataFrame:
    if candidates.empty:
        return candidates.copy()

    used_govt: set[int] = set()
    used_pr: set[int] = set()
    selected_rows: list[int] = []

    for idx, row in candidates.iterrows():
        govt_id = int(row["_govt_row"])
        pr_id = int(row["_pr_row"])
        if govt_id in used_govt or pr_id in used_pr:
            continue
        used_govt.add(govt_id)
        used_pr.add(pr_id)
        selected_rows.append(idx)

    return candidates.loc[selected_rows].copy().reset_index(drop=True)


def matched_row_ids(matches: pd.DataFrame, side: str) -> set[int]:
    column = "_govt_row" if side == "govt" else "_pr_row"
    if column not in matches.columns or matches.empty:
        return set()
    return set(matches[column].astype(int).tolist())


def filter_unmatched(df: pd.DataFrame, matched_ids: set[int], row_id_col: str) -> pd.DataFrame:
    if not matched_ids:
        return df.copy()
    return df.loc[~df[row_id_col].isin(matched_ids)].copy()


def run_step(
    govt_df: pd.DataFrame,
    pr_df: pd.DataFrame,
    step_number: int,
    match_type: str,
    join_pairs: list[tuple[str, str]],
    exact_pairs: list[tuple[str, str]] | None = None,
    tolerance_pairs: list[tuple[str, str]] | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    candidates = build_candidates(
        govt_df=govt_df,
        pr_df=pr_df,
        join_pairs=join_pairs,
        exact_pairs=exact_pairs,
        tolerance_pairs=tolerance_pairs,
    )
    matches = select_one_to_one_matches(candidates)
    matches["Match_Type"] = match_type
    matches["Step_Number"] = step_number

    remaining_govt = filter_unmatched(govt_df, matched_row_ids(matches, "govt"), "Govt_row_id")
    remaining_pr = filter_unmatched(pr_df, matched_row_ids(matches, "pr"), "PR_row_id")
    return matches, remaining_govt, remaining_pr


def drop_helper_columns(df: pd.DataFrame) -> pd.DataFrame:
    helper_markers = [
        "Govt_row_id",
        "Govt_gstn_key",
        "Govt_supplier_key",
        "Govt_invoice_key",
        "Govt_sorted_invoice_key",
        "Govt_invoice_date_key",
        "Govt_month_key",
        "Govt_taxable_value_key",
        "Govt_igst_key",
        "Govt_cgst_key",
        "Govt_sgst_key",
        "Govt_total_tax_key",
        "PR_row_id",
        "PR_gstn_key",
        "PR_supplier_key",
        "PR_invoice_key",
        "PR_sorted_invoice_key",
        "PR_invoice_date_key",
        "PR_month_key",
        "PR_taxable_value_key",
        "PR_igst_key",
        "PR_cgst_key",
        "PR_sgst_key",
        "PR_total_tax_key",
        "_govt_row",
        "_pr_row",
        "_diff_score",
    ]
    diff_cols = [col for col in df.columns if col.startswith("_diff_")]
    return df.drop(columns=helper_markers + diff_cols, errors="ignore")


def final_unmatched_sheet(df: pd.DataFrame, source_prefix: str) -> pd.DataFrame:
    result = drop_helper_columns(df)
    original_cols = [col for col in result.columns if not col.startswith(f"{source_prefix}_")]
    helper_cols = [col for col in result.columns if col.startswith(f"{source_prefix}_")]
    if helper_cols:
        result = result[original_cols + helper_cols]
    return result


def write_output(
    matched_data: pd.DataFrame,
    probable_match: pd.DataFrame,
    likely_match: pd.DataFrame,
    not_in_opti: pd.DataFrame,
    not_in_govt: pd.DataFrame,
) -> str:
    output_path = OUTPUT_FILE
    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            matched_data.to_excel(writer, sheet_name="Matched_Data", index=False)
            probable_match.to_excel(writer, sheet_name="Probable_Match", index=False)
            likely_match.to_excel(writer, sheet_name="Likely_Match", index=False)
            not_in_opti.to_excel(writer, sheet_name="Not_in_Opti", index=False)
            not_in_govt.to_excel(writer, sheet_name="Not_in_Govt", index=False)
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = f"{os.path.splitext(OUTPUT_FILE)[0]}_{timestamp}.xlsx"
        print(f"warning: '{OUTPUT_FILE}' is open or locked; writing '{output_path}' instead")
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            matched_data.to_excel(writer, sheet_name="Matched_Data", index=False)
            probable_match.to_excel(writer, sheet_name="Probable_Match", index=False)
            likely_match.to_excel(writer, sheet_name="Likely_Match", index=False)
            not_in_opti.to_excel(writer, sheet_name="Not_in_Opti", index=False)
            not_in_govt.to_excel(writer, sheet_name="Not_in_Govt", index=False)
    return output_path


def main() -> None:
    govt_path = locate_file(FILE_GSTR)
    pr_path = locate_file(FILE_PR)

    govt_raw, govt_sheet, govt_header = read_table_with_key(
        govt_path,
        GSTR_KEY_HINT,
        preferred_sheets=PREFERRED_GSTR_SHEETS,
    )
    pr_raw, pr_sheet, pr_header = read_table_with_key(
        pr_path,
        PR_KEY_HINT,
        preferred_sheets=PREFERRED_PR_SHEETS,
    )

    govt_mapping = build_mapping_gstr(govt_raw)
    pr_mapping = build_mapping_pr(pr_raw)

    govt_df = prepare_dataset(govt_raw, govt_mapping, "Govt")
    pr_df = prepare_dataset(pr_raw, pr_mapping, "PR")

    print(
        f"using govt sheet '{govt_sheet}' header row {govt_header}; "
        f"PR sheet '{pr_sheet}' header row {pr_header}"
    )

    amount_pairs = [
        ("Govt_taxable_value_key", "PR_taxable_value_key"),
        ("Govt_igst_key", "PR_igst_key"),
        ("Govt_cgst_key", "PR_cgst_key"),
        ("Govt_sgst_key", "PR_sgst_key"),
    ]

    matched_buckets: list[pd.DataFrame] = []
    probable_buckets: list[pd.DataFrame] = []
    likely_buckets: list[pd.DataFrame] = []

    step_definitions = [
        (
            0,
            "Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_invoice_key", "PR_invoice_key"), ("Govt_month_key", "PR_month_key")],
            amount_pairs,
            None,
        ),
        (
            1,
            "Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_invoice_key", "PR_invoice_key"), ("Govt_month_key", "PR_month_key")],
            None,
            amount_pairs,
        ),
        (
            2,
            "Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_invoice_key", "PR_invoice_key")],
            amount_pairs,
            None,
        ),
        (
            3,
            "Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_invoice_key", "PR_invoice_key")],
            None,
            amount_pairs,
        ),
        (
            4,
            "Probable Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_sorted_invoice_key", "PR_sorted_invoice_key"), ("Govt_month_key", "PR_month_key")],
            amount_pairs,
            None,
        ),
        (
            5,
            "Probable Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_sorted_invoice_key", "PR_sorted_invoice_key"), ("Govt_month_key", "PR_month_key")],
            None,
            amount_pairs,
        ),
        (
            6,
            "Probable Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_sorted_invoice_key", "PR_sorted_invoice_key")],
            amount_pairs,
            None,
        ),
        (
            7,
            "Probable Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_sorted_invoice_key", "PR_sorted_invoice_key")],
            None,
            amount_pairs,
        ),
        (
            8,
            "Likely Match",
            [("Govt_gstn_key", "PR_gstn_key"), ("Govt_month_key", "PR_month_key")],
            amount_pairs,
            None,
        ),
    ]

    remaining_govt = govt_df.copy()
    remaining_pr = pr_df.copy()

    for step_number, match_type, join_pairs, exact_pairs, tolerance_pairs in step_definitions:
        matches, remaining_govt, remaining_pr = run_step(
            govt_df=remaining_govt,
            pr_df=remaining_pr,
            step_number=step_number,
            match_type=match_type,
            join_pairs=join_pairs,
            exact_pairs=exact_pairs,
            tolerance_pairs=tolerance_pairs,
        )

        if step_number <= 3:
            matched_buckets.append(matches)
        elif step_number <= 7:
            probable_buckets.append(matches)
        else:
            likely_buckets.append(matches)

        print(f"step {step_number}: matched {len(matches)} records")

    matched_data = drop_helper_columns(
        pd.concat(matched_buckets, ignore_index=True) if matched_buckets else pd.DataFrame()
    )
    probable_match = drop_helper_columns(
        pd.concat(probable_buckets, ignore_index=True) if probable_buckets else pd.DataFrame()
    )
    likely_match = drop_helper_columns(
        pd.concat(likely_buckets, ignore_index=True) if likely_buckets else pd.DataFrame()
    )

    not_in_opti = final_unmatched_sheet(remaining_govt, "Govt")
    not_in_govt = final_unmatched_sheet(remaining_pr, "PR")

    output_path = write_output(
        matched_data=matched_data,
        probable_match=probable_match,
        likely_match=likely_match,
        not_in_opti=not_in_opti,
        not_in_govt=not_in_govt,
    )

    print(f"reconciliation completed: '{output_path}'")


if __name__ == "__main__":
    main()
