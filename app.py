"""
BSNL Bank Reconciliation Statement (BRS) & Cashflow Dashboard.
GitHub-ready Streamlit application consolidating 18 BA sheets (CIRCLE OFFICE to MTNL).
"""

import os
import pandas as pd
import plotly.express as px
import streamlit as st
from src.data_loader import BA_SHEETS, load_workbook_data

st.set_page_config(
    page_title="BRS & Cashflow Dashboard | BA Consolidation",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.title("🏦 BRS & Cashflow Dashboard — BA Consolidation")
st.caption(
    "Consolidated view of Cashflow (A2:W2 format) and Ageing of Uncleared Cheques (A59:U59 format) "
    "across CIRCLE OFFICE to MTNL."
)

# --- Sidebar: File Upload & Navigation ---
with st.sidebar:
    st.header("Data Source")
    uploaded = st.file_uploader(
        "Upload Monthly BRS & Cashflow Excel (.xlsx)",
        type=["xlsx", "xls"],
        help="Upload the latest monthly workbook containing BRS, CASHFLOW, and BA sheets (CIRCLE OFFICE to MTNL).",
    )
    default_path = "data/GOOGLESHEET BRS _ CASHFLOW 2026-27 NOVEMBER2026 19-12-2026 430PM.xlsx"

    file_bytes = None
    if uploaded is not None:
        file_bytes = uploaded.getvalue()
        st.success(f"Loaded: {uploaded.name}")
    elif os.path.exists(default_path):
        with open(default_path, "rb") as f:
            file_bytes = f.read()
        st.info("Using bundled default workbook.")
    else:
        st.warning("Upload your Excel workbook above to start the dashboard.")

if file_bytes is None:
    st.stop()

data = load_workbook_data(file_bytes)
consolidated_cf: pd.DataFrame = data["consolidated_cf"]
consolidated_age: pd.DataFrame = data["consolidated_age"]
ba_cashflow: dict = data["ba_cashflow"]
ba_ageing: dict = data["ba_ageing"]
brs_df: pd.DataFrame = data["brs_df"]


def render_kpis(cf_df: pd.DataFrame, age_df: pd.DataFrame):
    c1, c2, c3, c4 = st.columns(4)
    cash_coll = cf_df["Cash Collection"].sum() if not cf_df.empty else 0.0
    bank_bal = cf_df["Closing Bank Credit Balance"].sum() if not cf_df.empty else 0.0
    uncleared_cf = cf_df["Closing Uncleared Cheques/DDs"].sum() if not cf_df.empty else 0.0
    uncleared_age = age_df["Total Uncleared Cheques/DDs"].sum() if not age_df.empty else 0.0

    c1.metric("Cash Collection", f"₹ {cash_coll:,.0f}")
    c2.metric("Closing Bank Credit Bal", f"₹ {bank_bal:,.0f}")
    c3.metric("Uncleared Cheques (Cashflow)", f"₹ {uncleared_cf:,.0f}")
    c4.metric("Uncleared Cheques (Ageing)", f"₹ {uncleared_age:,.0f}")


def render_ba_view(title: str, cf_df: pd.DataFrame, age_df: pd.DataFrame):
    st.subheader(title)
    render_kpis(cf_df, age_df)

    st.markdown("#### 1. Cashflow Statement (Format A2:W2)")
    if not cf_df.empty:
        st.dataframe(cf_df, use_container_width=True, height=340)
        st.download_button(
            label=f"⬇️ Download {title} Cashflow (CSV)",
            data=cf_df.to_csv(index=False).encode("utf-8"),
            file_name=f"{title.lower().replace(' ', '_')}_cashflow.csv",
            mime="text/csv",
            key=f"dl_cf_{title}",
        )
    else:
        st.info("No Cashflow records found for this sheet.")

    st.markdown("#### 2. Ageing of Uncleared Cheques (Format A59:U59)")
    if not age_df.empty:
        st.dataframe(age_df, use_container_width=True, height=340)
        st.download_button(
            label=f"⬇️ Download {title} Ageing (CSV)",
            data=age_df.to_csv(index=False).encode("utf-8"),
            file_name=f"{title.lower().replace(' ', '_')}_ageing.csv",
            mime="text/csv",
            key=f"dl_age_{title}",
        )
    else:
        st.info("No Ageing records found for this sheet.")


# --- Main Tabs: Compiled Sheets + All 18 BA Sheets ---
tab_labels = ["📊 CASHFLOW (Consolidated)", "🧾 BRS"] + BA_SHEETS
tabs = st.tabs(tab_labels)

# Tab 0: Consolidated CASHFLOW (Both formats on the same page)
with tabs[0]:
    st.subheader("BA Consolidation — Cashflow & Ageing of Uncleared Cheques")
    render_kpis(consolidated_cf, consolidated_age)

    if not consolidated_cf.empty:
        ba_summary = (
            consolidated_cf.groupby("BA", as_index=False)[
                ["Cash Collection", "Closing Bank Credit Balance", "Closing Uncleared Cheques/DDs"]
            ]
            .sum()
            .sort_values("Cash Collection", ascending=False)
        )
        col_l, col_r = st.columns(2)
        with col_l:
            fig1 = px.bar(
                ba_summary,
                x="BA",
                y="Cash Collection",
                title="Cash Collection by BA",
                labels={"Cash Collection": "Amount (₹)"},
            )
            st.plotly_chart(fig1, use_container_width=True)
        with col_r:
            fig2 = px.bar(
                ba_summary,
                x="BA",
                y="Closing Uncleared Cheques/DDs",
                title="Closing Uncleared Cheques/DDs by BA",
                labels={"Closing Uncleared Cheques/DDs": "Amount (₹)"},
            )
            st.plotly_chart(fig2, use_container_width=True)

        st.markdown("#### 1. Consolidated Cashflow Table (All 18 BAs — A2:W2 Format)")
        st.dataframe(consolidated_cf, use_container_width=True, height=380)
        st.download_button(
            "⬇️ Download Consolidated Cashflow (CSV)",
            data=consolidated_cf.to_csv(index=False).encode("utf-8"),
            file_name="consolidated_cashflow_all_bas.csv",
            mime="text/csv",
        )

    st.markdown("#### 2. Consolidated Ageing of Uncleared Cheques (All 18 BAs — A59:U59 Format)")
    if not consolidated_age.empty:
        st.dataframe(consolidated_age, use_container_width=True, height=380)
        st.download_button(
            "⬇️ Download Consolidated Ageing (CSV)",
            data=consolidated_age.to_csv(index=False).encode("utf-8"),
            file_name="consolidated_ageing_all_bas.csv",
            mime="text/csv",
        )

# Tab 1: BRS Sheet
with tabs[1]:
    st.subheader("BRS — Bank Reconciliation Statement")
    if not brs_df.empty:
        st.dataframe(brs_df, use_container_width=True, height=560)
    else:
        st.info("BRS sheet was not found in the uploaded workbook.")

# Tabs 2..19: Individual BA Sheets (CIRCLE OFFICE to MTNL)
for i, ba_name in enumerate(BA_SHEETS):
    with tabs[i + 2]:
        render_ba_view(
            ba_name,
            ba_cashflow.get(ba_name, pd.DataFrame()),
            ba_ageing.get(ba_name, pd.DataFrame()),
        )
