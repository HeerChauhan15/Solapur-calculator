import streamlit as st
import pandas as pd
import numpy as np
import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Aviva Client Premium Calculator",
    page_icon="💰",
    layout="wide"
)

st.title("💰 Aviva Client Premium Calculator")
st.markdown("Select plan details below")

# Single Life only
FILE_MAP = {
    ("Level",    "Home Loan"):     "home level.xlsx",
    ("Level",    "LAP"):           "lap level.xlsx",
    ("Level",    "Personal Loan"): "pl level.xlsx",
    ("Reducing", "Home Loan"):     "home loan reducing.xlsx",
    ("Reducing", "LAP"):           "lap - reducing.xlsx",
    ("Reducing", "Personal Loan"): "pl reducing.xlsx",
}

# ============================================
# LIMITS — single source of truth
# Rates in the backend files are per ₹1,00,000
# ============================================
LIMITS = {
    "Home Loan":     {"sa": (50000, 6000000), "tenure": (2, 25)},
    "LAP":           {"sa": (50000, 4000000), "tenure": (2, 10)},
    "Personal Loan": {"sa": (25000, 3000000), "tenure": (2, 5)},
}
AGE_MIN, AGE_MAX = 18, 65


def show_limits(loan_type, cover_type):
    """Shows the 'Limits for current selection' box."""
    sa_lo, sa_hi = LIMITS[loan_type]["sa"]
    t_lo, t_hi = LIMITS[loan_type]["tenure"]
    st.markdown(
        f"**Limits for current selection**\n"
        f"- Loan Type: **{loan_type}** · Cover: **{cover_type}**\n"
        f"- Sum Assured: ₹{sa_lo:,} – ₹{sa_hi:,}\n"
        f"- Tenure: {t_lo} – {t_hi} yrs\n"
        f"- Age: {AGE_MIN} – {AGE_MAX}"
    )


# GST is fixed and always applied on top of the base rate.
GST_RATE_FIXED = 18.0

# ============================================
# GST FORMULA (applied to every rate before premium is computed):
#   Final Rate = Base Rate x (1 + GST% / 100)
# ============================================
def apply_gst(base_rate, gst_pct=GST_RATE_FIXED):
    return base_rate * (1 + (gst_pct / 100.0))


def premium_breakup(base_rate, sum_assured, gst_pct=GST_RATE_FIXED):
    """Returns (premium excl GST, GST amount, premium incl GST)."""
    excl_gst = base_rate * (sum_assured / 100000)
    gst_amt = excl_gst * (gst_pct / 100.0)
    incl_gst = excl_gst + gst_amt
    return round(excl_gst, 2), round(gst_amt, 2), round(incl_gst, 2)


def load_rate_table(cover_type, loan_type):
    fname = FILE_MAP[(cover_type, loan_type)]
    if not os.path.exists(fname):
        raise FileNotFoundError(
            f"File not found: '{fname}' — Please make sure this file is in the GitHub repo."
        )

    raw = pd.read_excel(fname, sheet_name="Sheet1", header=None)

    header_row = None
    for i, row in raw.iterrows():
        for val in row.values:
            if isinstance(val, str) and "AGE" in val.upper():
                header_row = i
                break
        if header_row is not None:
            break

    if header_row is None:
        raise ValueError("Could not find AGE/TERM header row in the file.")

    df = pd.read_excel(fname, sheet_name="Sheet1", header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    age_col = df.columns[0]
    df = df.dropna(subset=[age_col])
    df[age_col] = pd.to_numeric(df[age_col], errors='coerce')
    df = df.dropna(subset=[age_col])
    df[age_col] = df[age_col].astype(int)
    df = df.set_index(age_col)

    tenure_map = {}
    for col in df.columns:
        try:
            tenure_map[int(float(col))] = col
        except Exception:
            pass

    return df, tenure_map


def get_rate(df, tenure_map, age, tenure):
    if age not in df.index:
        raise ValueError(f"Age {age} not found in rate table.")
    if tenure not in tenure_map:
        raise ValueError(f"Tenure {tenure} yrs not found in rate table.")
    return float(df.loc[age, tenure_map[tenure]])


def find_column(df, target):
    """Exact (case/space-insensitive) match."""
    target_norm = target.strip().lower().replace(" ", "")
    for col in df.columns:
        col_norm = str(col).strip().lower().replace(" ", "")
        if col_norm == target_norm:
            return col
    return None


def find_sum_assured_columns(df):
    """
    Detects the Sum Assured/Sum Insured column AND the Loan Outstanding column
    (if both are present). Per-row logic then uses Sum Assured when that row
    has a value, and falls back to Loan Outstanding for that row only when
    Sum Assured is blank/missing.
    """
    sa_col = None
    lo_col = None
    for col in df.columns:
        norm = re.sub(r'[\s_\-/]+', '', str(col).lower())
        if sa_col is None and ('sumassured' in norm or 'suminsured' in norm):
            sa_col = col
        if lo_col is None and ('loanoutstanding' in norm or 'outstandingamount' in norm or 'outstandingloan' in norm
                or norm == 'outstanding' or 'loanos' in norm or norm == 'os'):
            lo_col = col
    return sa_col, lo_col


# ============================================
# DROPDOWNS
# ============================================

col1, col2 = st.columns(2)
with col1:
    loan_type = st.selectbox("Select Loan Type", ["Home Loan", "LAP", "Personal Loan"])
with col2:
    cover_type = st.selectbox("Select Type of Cover", ["Level", "Reducing"])

# Limits for the current selection
sa_min, sa_max = LIMITS[loan_type]["sa"]
min_tenure, max_tenure = LIMITS[loan_type]["tenure"]
min_t, max_t = min_tenure, max_tenure

st.divider()

# ============================================
# MANUAL SECTION
# ============================================

st.subheader("🔢 Manual Rate Lookup")

show_limits(loan_type, cover_type)

col3, col4 = st.columns(2)
with col3:
    age = st.number_input("Enter Age", min_value=AGE_MIN, max_value=AGE_MAX, value=30, step=1)
with col4:
    tenure = st.number_input(
        "Enter Tenure",
        min_value=min_tenure,
        max_value=max_tenure,
        value=min_tenure,
        step=1
    )
    st.caption("📅 Tenure is in Years")

sum_assured_manual = st.number_input(
    "Select Sum Assured (₹)",
    min_value=sa_min,
    max_value=sa_max,
    value=sa_min,
    step=1,
    help=f"Enter the exact Sum Assured for this member (₹{sa_min:,} – ₹{sa_max:,}).",
    key="sa_manual"
)

if st.button("Get Rate", type="primary"):
    try:
        df_rates, tenure_map = load_rate_table(cover_type, loan_type)
        base_rate = get_rate(df_rates, tenure_map, age, tenure)
        excl_gst, gst_amt, incl_gst = premium_breakup(base_rate, sum_assured_manual)
        st.success(
            f"✅ {loan_type} | {cover_type} Cover | Age {age} | Tenure {tenure} yrs | "
            f"Sum Assured ₹{sum_assured_manual:,} | GST {GST_RATE_FIXED}%"
        )
        m1, m2, m3 = st.columns(3)
        m1.metric("Premium (Excl. GST)", f"₹ {excl_gst:,.2f}")
        m2.metric(f"GST @ {GST_RATE_FIXED:g}%", f"₹ {gst_amt:,.2f}")
        m3.metric("Premium (Incl. GST)", f"₹ {incl_gst:,.2f}")
    except Exception as e:
        st.error(f"Error: {e}")

st.divider()

# ============================================
# EXCEL UPLOAD SECTION
# ============================================

st.subheader("📂 Upload Member Data for Bulk Rate Lookup")

st.markdown(
    "**Excel needs:**\n"
    "- **Name**\n"
    "- **Age**\n"
    "- **Sum Assured** (or **Loan Outstanding** if blank)\n"
    "- **Tenure** (in years)"
)
show_limits(loan_type, cover_type)

st.warning("⚠️ Please make sure you have selected **Loan Type** and **Type of Cover** above before uploading your Excel file.")

uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

if uploaded_file is not None:
    try:
        df = pd.read_excel(uploaded_file)
        df.columns = [str(c).strip() for c in df.columns]

        st.subheader("Uploaded Data Preview")
        st.dataframe(df.head())

        df_rates, tenure_map = load_rate_table(cover_type, loan_type)

        name_col = find_column(df, "Name")
        age_col = find_column(df, "Age")
        tenure_col = find_column(df, "Tenure")
        sa_col, lo_col = find_sum_assured_columns(df)

        if not name_col or not age_col or not tenure_col:
            raise ValueError(
                "Excel must contain mandatory columns: Name, Age, and Tenure."
            )
        if not sa_col and not lo_col:
            raise ValueError("Excel must contain a Sum Assured column (e.g. 'Sum Assured', 'Sum Insured') or, failing that, a 'Loan Outstanding' column.")

        df[age_col] = pd.to_numeric(df[age_col], errors='coerce')
        df[tenure_col] = pd.to_numeric(df[tenure_col], errors='coerce')
        if sa_col:
            df[sa_col] = pd.to_numeric(df[sa_col], errors='coerce')
        if lo_col:
            df[lo_col] = pd.to_numeric(df[lo_col], errors='coerce')

        if df[tenure_col].dropna().median() > 30:
            st.info("ℹ️ Tenure values look like months — auto-converting to years.")
            df[tenure_col] = (df[tenure_col] / 12).round(0).astype('Int64')
        else:
            df[tenure_col] = df[tenure_col].round(0).astype('Int64')

        df[age_col] = df[age_col].round(0).astype('Int64')

        prem_excl_list = []
        gst_list = []
        premiums = []          # incl. GST
        statuses = []
        sa_used_list = []
        for idx, row in df.iterrows():
            try:
                r_age = int(row[age_col]) if pd.notna(row[age_col]) else None
                r_tenure = int(row[tenure_col]) if pd.notna(row[tenure_col]) else None

                # Per-row: use Sum Assured if this row has it; otherwise fall back
                # to Loan Outstanding for this row.
                r_sa = None
                if sa_col and pd.notna(row[sa_col]):
                    r_sa = float(row[sa_col])
                elif lo_col and pd.notna(row[lo_col]):
                    r_sa = float(row[lo_col])

                if r_sa is None:
                    raise ValueError("Sum Assured / Loan Outstanding value missing")

                if r_age is None or r_age < AGE_MIN or r_age > AGE_MAX:
                    raise ValueError(f"Age must be between {AGE_MIN} and {AGE_MAX}")
                if r_tenure is None or r_tenure < min_t or r_tenure > max_t:
                    raise ValueError(f"Tenure must be between {min_t} and {max_t} yrs")
                if r_sa < sa_min or r_sa > sa_max:
                    raise ValueError(f"Sum Assured must be between ₹{sa_min:,} and ₹{sa_max:,}")

                r_base = get_rate(df_rates, tenure_map, r_age, r_tenure)
                p_excl, p_gst, p_incl = premium_breakup(r_base, r_sa)
                prem_excl_list.append(p_excl)
                gst_list.append(p_gst)
                premiums.append(p_incl)
                statuses.append("✅")
                sa_used_list.append(r_sa)
            except Exception as e:
                prem_excl_list.append(None)
                gst_list.append(None)
                premiums.append(None)
                statuses.append(f"❌ {e}")
                sa_used_list.append(None)

        df["Sum Assured Used"] = sa_used_list
        df["Premium (Excl. GST)"] = prem_excl_list
        df[f"GST @ {GST_RATE_FIXED:g}%"] = gst_list
        df["Premium (Incl. GST)"] = premiums
        df["Status"] = statuses

        display_sa_col = sa_col if sa_col else lo_col
        core_cols = [name_col, age_col, tenure_col, display_sa_col, "Sum Assured Used",
                     "Premium (Excl. GST)", f"GST @ {GST_RATE_FIXED:g}%", "Premium (Incl. GST)"]
        extra_cols = [c for c in df.columns if c not in core_cols]
        df = df[core_cols + extra_cols]

        total_excl = pd.to_numeric(pd.Series(prem_excl_list), errors='coerce').sum()
        total_gst = pd.to_numeric(pd.Series(gst_list), errors='coerce').sum()
        total_premium = pd.to_numeric(pd.Series(premiums), errors='coerce').sum()

        t1, t2, t3 = st.columns(3)
        t1.metric("Total (Excl. GST)", f"₹ {total_excl:,.2f}")
        t2.metric(f"Total GST @ {GST_RATE_FIXED:g}%", f"₹ {total_gst:,.2f}")
        t3.metric("💰 Grand Total (Incl. GST)", f"₹ {total_premium:,.2f}")

        st.subheader("Rate Lookup Output")
        st.dataframe(df, use_container_width=True)

        total_row = {c: "" for c in df.columns}
        total_row[name_col] = "TOTAL PREMIUM"
        total_row["Premium (Excl. GST)"] = round(total_excl, 2)
        total_row[f"GST @ {GST_RATE_FIXED:g}%"] = round(total_gst, 2)
        total_row["Premium (Incl. GST)"] = round(total_premium, 2)
        df_out = pd.concat([df, pd.DataFrame([total_row])], ignore_index=True)

        output_file = "Rate_Output.xlsx"
        df_out.to_excel(output_file, index=False)

        with open(output_file, "rb") as file:
            st.download_button(
                label="⬇ Download Output Excel",
                data=file,
                file_name=output_file,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"Error: {e}")
