"""
ETL & Data Consolidation Module for BSNL BRS & Cashflow Dashboard.
Extracts both the Cashflow format (A2:W2) and Ageing of Uncleared Cheques (A59:U59)
from all 18 BA sheets (CIRCLE OFFICE to MTNL) and consolidates them.
"""

from __future__ import annotations
import io
from typing import Dict, List, Tuple
import pandas as pd
import streamlit as st

BA_SHEETS: List[str] = [
    "CIRCLE OFFICE",
    "AHMEDNAGAR",
    "AMRAVATI",
    "AURANAGABAD",
    "CHANDRAPUR",
    "JALGAON",
    "KALYAN",
    "KOLHAPUR",
    "NAGPUR",
    "NANDED",
    "NASHIK",
    "GOA",
    "PUNE",
    "SATARA",
    "SOLAPUR",
    "WZBCCS PUNE",
    "TELECOM FACTORY",
    "MTNL",
]

# Canonical headers derived from PUNE A2:W2 (23 columns)
CASHFLOW_HEADERS: List[str] = [
    "Srl No",
    "Bank Name & Station / Code",
    "Account Number",
    "Opening Cash Balance",
    "Cash Collection",
    "Total Cash (Col 4+5)",
    "Cash Remitted to Bank",
    "Closing Cash Balance",
    "Opening Bank Credit Balance",
    "Opening Uncleared Cheques/DDs",
    "Cheques/DDs Received (Book)",
    "Cheques/DDs Remitted to Bank",
    "Total to be Cleared by Bank",
    "Amount Cleared by Bank",
    "Funds Available with Banks",
    "TT Sent to Circle Focal Point",
    "Bank Charges",
    "Cheques/DDs Dishonoured",
    "Excess Debited by Banks",
    "Excess Credit by Banks",
    "Closing Bank Credit Balance",
    "Closing Uncleared Cheques/DDs",
    "IFA Review Remarks",
]

# Canonical headers derived from PUNE A59:U59 (21 columns)
AGEING_HEADERS: List[str] = [
    "Sl No.",
    "Bank Name & Station / Code",
    "Account Number",
    "More Than 4 Months Old",
    "Jan 2024", "Feb 2024", "Mar 2024",
    "Apr 2026", "May 2026", "Jun 2026", "Jul 2026",
    "Aug 2024", "Sep 2024", "Oct 2024", "Nov 2024", "Dec 2024",
    "Jan 2025", "Feb 2025", "Mar 2025",
    "Total Current Year Outstandings",
    "Total Uncleared Cheques/DDs",
]


def _clean_text(val) -> str:
    if pd.isna(val):
        return ""
    return " ".join(str(val).replace("\n", " ").split()).strip()


def _find_section_row(df: pd.DataFrame, keyword: str, start_row: int = 0) -> int | None:
    """Locate a row index containing a section header keyword."""
    kw = keyword.lower()
    for idx in range(start_row, len(df)):
        row_text = " ".join(_clean_text(x) for x in df.iloc[idx, :5]).lower()
        if kw in row_text:
            return idx
    return None


def _extract_table(
    raw_df: pd.DataFrame,
    header_idx: int,
    headers: List[str],
    skip_code_row: bool = True,
    stop_keywords: Tuple[str, ...] = ("total", "grand total", "more than"),
) -> pd.DataFrame:
    """Extract a structured table starting below header_idx."""
    n_cols = len(headers)
    start = header_idx + (2 if skip_code_row else 1)
    rows = []

    for idx in range(start, len(raw_df)):
        row = raw_df.iloc[idx, :n_cols].tolist()
        if len(row) < n_cols:
            row.extend([None] * (n_cols - len(row)))

        first_col = _clean_text(row[0]).lower()
        second_col = _clean_text(row[1]).lower()

        if not first_col and not second_col:
            continue
        if any(kw in first_col or kw in second_col for kw in stop_keywords):
            # Stop at Ageing header if scanning Cashflow section
            if "more than" in " ".join(_clean_text(x).lower() for x in row[:5]):
                break
            if "total" in first_col or "total" in second_col:
                continue

        rows.append(row)

    out = pd.DataFrame(rows, columns=headers)

    # Convert numeric columns (columns 3 onwards except last remarks column for Cashflow)
    for col in headers[3:]:
        if col == "IFA Review Remarks":
            out[col] = out[col].fillna("").astype(str)
        else:
            out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0.0)

    out["Account Number"] = out["Account Number"].apply(
        lambda x: "" if pd.isna(x) else str(x).replace(".0", "").strip()
    )
    return out


def parse_ba_sheet(raw_df: pd.DataFrame, ba_name: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Parse both Cashflow and Ageing tables from a single BA worksheet."""
    cf_header_idx = _find_section_row(raw_df, "name and station of bank", start_row=0)
    if cf_header_idx is None:
        cf_header_idx = 1  # Default Excel row 2 (0-indexed 1)

    age_header_idx = _find_section_row(raw_df, "more than", start_row=cf_header_idx + 1)

    cf_slice = raw_df.iloc[:age_header_idx] if age_header_idx else raw_df
    cf_df = _extract_table(
        cf_slice,
        header_idx=cf_header_idx,
        headers=CASHFLOW_HEADERS,
        skip_code_row=True,
        stop_keywords=("total", "grand total", "more than"),
    )
    cf_df.insert(0, "BA", ba_name)

    if age_header_idx is not None:
        age_df = _extract_table(
            raw_df,
            header_idx=age_header_idx,
            headers=AGEING_HEADERS,
            skip_code_row=True,
            stop_keywords=("total", "grand total"),
        )
        age_df.insert(0, "BA", ba_name)
    else:
        age_df = pd.DataFrame(columns=["BA"] + AGEING_HEADERS)

    return cf_df, age_df


@st.cache_data(show_spinner="Loading & consolidating BA worksheets...")
def load_workbook_data(file_bytes: bytes) -> Dict[str, object]:
    """Read Excel workbook bytes and return consolidated + per-BA DataFrames."""
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    available_sheets = set(xls.sheet_names)

    ba_cashflow: Dict[str, pd.DataFrame] = {}
    ba_ageing: Dict[str, pd.DataFrame] = {}
    all_cf: List[pd.DataFrame] = []
    all_age: List[pd.DataFrame] = []

    for ba in BA_SHEETS:
        if ba in available_sheets:
            raw = pd.read_excel(xls, sheet_name=ba, header=None)
            cf_df, age_df = parse_ba_sheet(raw, ba)
            ba_cashflow[ba] = cf_df
            ba_ageing[ba] = age_df
            if not cf_df.empty:
                all_cf.append(cf_df)
            if not age_df.empty:
                all_age.append(age_df)

    consolidated_cf = pd.concat(all_cf, ignore_index=True) if all_cf else pd.DataFrame()
    consolidated_age = pd.concat(all_age, ignore_index=True) if all_age else pd.DataFrame()

    # Load BRS sheet if available
    brs_df = pd.DataFrame()
    if "BRS" in available_sheets:
        brs_df = pd.read_excel(xls, sheet_name="BRS", header=None).dropna(how="all")

    return {
        "sheet_names": xls.sheet_names,
        "ba_cashflow": ba_cashflow,
        "ba_ageing": ba_ageing,
        "consolidated_cf": consolidated_cf,
        "consolidated_age": consolidated_age,
        "brs_df": brs_df,
    }
