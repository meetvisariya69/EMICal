import streamlit as st
import pandas as pd
import numpy as np
import math
import matplotlib.pyplot as plt
from io import BytesIO
import base64

st.set_page_config(page_title="Advanced EMI Calculator", layout="wide", initial_sidebar_state="expanded")

# ---------- Helper functions ----------
def fmt_currency(x):
    """Format number as INR currency-ish string (no locale dependency)."""
    try:
        return f"₹{x:,.2f}"
    except Exception:
        return str(x)

def calculate_emi_single(principal, annual_rate, tenure_months, extra_monthly=0.0):
    """
    Returns:
      emi (float): base EMI without extra
      schedule (pd.DataFrame): amortization schedule with columns:
          ['Month', 'Payment', 'Principal Paid', 'Interest Paid', 'Extra Payment', 'Remaining Balance']
      total_interest (float)
      total_payment (float)
      months_taken (int)
    """
    if tenure_months <= 0:
        raise ValueError("Tenure must be > 0 months")

    monthly_rate = annual_rate / (12 * 100)
    if monthly_rate == 0:
        base_emi = principal / tenure_months
    else:
        base_emi = principal * monthly_rate * ( (1 + monthly_rate) ** tenure_months ) / ( (1 + monthly_rate) ** tenure_months - 1 )

    # Build amortization schedule optionally with extra payments
    balance = principal
    month = 0
    rows = []
    total_interest = 0.0
    # Safety cap for infinite loops
    max_iter = int(tenure_months * 5) + 1000

    while balance > 0.001 and month < max_iter:
        month += 1
        interest = balance * monthly_rate
        principal_component = base_emi - interest
        # If principal_component is negative (extremely high interest), handle
        if principal_component < 0:
            principal_component = 0.0

        extra = float(extra_monthly)
        payment = base_emi + extra

        # If last payment would overpay principal, adjust
        if principal_component + extra > balance:
            # Last payment
            principal_paid = balance
            interest_paid = interest
            payment = principal_paid + interest_paid
            extra = principal_paid - principal_component if principal_component < principal_paid else 0.0
            balance = 0.0
        else:
            principal_paid = principal_component + extra
            interest_paid = interest
            balance = balance - principal_paid

        total_interest += interest_paid

        rows.append({
            "Month": month,
            "Payment": round(payment, 2),
            "Principal Paid": round(principal_paid, 2),
            "Interest Paid": round(interest_paid, 2),
            "Extra Payment": round(extra, 2),
            "Remaining Balance": round(max(balance, 0.0), 2)
        })

        # Safety break if something's off
        if month > 10000:
            break

    df = pd.DataFrame(rows)
    total_payment = df["Payment"].sum()
    months_taken = int(df["Month"].max()) if not df.empty else 0

    return round(base_emi, 2), df, round(total_interest, 2), round(total_payment, 2), months_taken

@st.cache_data
def compare_loans_calc(principal, loanA, loanB):
    """
    loanA/B are dicts: {'annual_rate': float, 'tenure_years': int, 'extra_monthly': float}
    returns results for both loans
    """
    tenureA_months = int(loanA['tenure_years'] * 12)
    tenureB_months = int(loanB['tenure_years'] * 12)

    emiA, schedA, interestA, totalA, monthsA = calculate_emi_single(principal, loanA['annual_rate'], tenureA_months, loanA.get('extra_monthly',0.0))
    emiB, schedB, interestB, totalB, monthsB = calculate_emi_single(principal, loanB['annual_rate'], tenureB_months, loanB.get('extra_monthly',0.0))

    return {
        "A": {"emi": emiA, "schedule": schedA, "total_interest": interestA, "total_payment": totalA, "months": monthsA},
        "B": {"emi": emiB, "schedule": schedB, "total_interest": interestB, "total_payment": totalB, "months": monthsB}
    }

def to_excel_bytes(df: pd.DataFrame, sheet_name="Amortization"):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]
        # Optionally set column widths
        for idx, col in enumerate(df.columns):
            # simple width calc
            max_len = max(df[col].astype(str).map(len).max(), len(col)) + 2
            worksheet.set_column(idx, idx, max_len)
    output.seek(0)
    return output.read()

def get_table_download_link(df: pd.DataFrame, filename="amortization.csv"):
    csv = df.to_csv(index=False).encode('utf-8')
    b64 = base64.b64encode(csv).decode()
    href = f'<a href="data:file/csv;base64,{b64}" download="{filename}">📥 Download CSV</a>'
    return href

# ---------- Sidebar: Inputs & Presets ----------
st.sidebar.header("Loan Inputs & Settings")

preset = st.sidebar.selectbox("Choose preset", ["Custom", "Home Loan", "Car Loan", "Personal Loan", "Education Loan"])
principal = st.sidebar.number_input("Loan Amount (principal) ₹", min_value=1.0, value=500000.0, step=1000.0)

if preset == "Home Loan":
    default_rate = 8.5
    default_tenure = 20
elif preset == "Car Loan":
    default_rate = 9.0
    default_tenure = 5
elif preset == "Personal Loan":
    default_rate = 14.5
    default_tenure = 3
elif preset == "Education Loan":
    default_rate = 10.0
    default_tenure = 7
else:
    default_rate = 9.5
    default_tenure = 5

st.sidebar.subheader("Loan A (Primary)")
col1a, col1b = st.sidebar.columns([2,1])
with col1a:
    annual_rate_A = st.number_input("Interest Rate (% p.a.) — A", min_value=0.0, value=float(default_rate), step=0.1, key="rateA")
with col1b:
    tenure_years_A = st.number_input("Tenure (years) — A", min_value=1, value=int(default_tenure), step=1, key="tenA")
extra_monthly_A = st.sidebar.number_input("Extra Monthly Payment — A (₹)", min_value=0.0, value=0.0, step=100.0, key="extraA")

st.sidebar.subheader("Loan B (Compare)")
col2a, col2b = st.sidebar.columns([2,1])
with col2a:
    annual_rate_B = st.number_input("Interest Rate (% p.a.) — B", min_value=0.0, value=float(default_rate)+1.0, step=0.1, key="rateB")
with col2b:
    tenure_years_B = st.number_input("Tenure (years) — B", min_value=1, value=int(default_tenure), step=1, key="tenB")
extra_monthly_B = st.sidebar.number_input("Extra Monthly Payment — B (₹)", min_value=0.0, value=0.0, step=100.0, key="extraB")

st.sidebar.write("---")
st.sidebar.markdown("Tips:\n- Use **Extra Monthly Payment** to see accelerated payoff.\n- Compare different interest rates and tenures to make refinance decisions.")
st.sidebar.write("---")
if st.sidebar.button("Reset to defaults"):
    st.experimental_rerun()

# ---------- Main UI ----------
st.title("💎 Advanced EMI & Loan Comparison Tool")
st.markdown(
    "Calculate EMIs, view a full amortization schedule, compare two loan offers, add extra monthly payments, "
    "visualize balances and download schedules."
)

# Validation
if principal <= 0:
    st.error("Enter a valid loan amount (> 0).")
    st.stop()

loanA = {'annual_rate': float(annual_rate_A), 'tenure_years': int(tenure_years_A), 'extra_monthly': float(extra_monthly_A)}
loanB = {'annual_rate': float(annual_rate_B), 'tenure_years': int(tenure_years_B), 'extra_monthly': float(extra_monthly_B)}

# Compute comparison
with st.spinner("Computing amortization schedules..."):
    results = compare_loans_calc(principal, loanA, loanB)

resA = results["A"]
resB = results["B"]

# Top summary cards
colA, colB, colC, colD = st.columns(4)
colA.metric("Loan Amount", fmt_currency(principal))
colB.metric("EMI — A", fmt_currency(resA['emi']))
colC.metric("EMI — B", fmt_currency(resB['emi']))
colD.metric("Faster Payoff", f"{'A' if resA['months'] < resB['months'] else ('B' if resB['months'] < resA['months'] else 'Tie')}")

st.markdown("### Summary")
summary_df = pd.DataFrame([
    ["Loan A", fmt_currency(resA['emi']), f"{resA['months']} months", fmt_currency(resA['total_interest']), fmt_currency(resA['total_payment'])],
    ["Loan B", fmt_currency(resB['emi']), f"{resB['months']} months", fmt_currency(resB['total_interest']), fmt_currency(resB['total_payment'])]
], columns=["Loan", "Monthly EMI", "Months to repay", "Total Interest", "Total Payment"])
st.table(summary_df)

# Visuals: Pie and Balance-over-time
st.markdown("### Visuals")
vis_col1, vis_col2 = st.columns([1,2])

with vis_col1:
    # Pie for Loan A
    fig1, ax1 = plt.subplots(figsize=(4,3))
    ax1.pie([principal, resA['total_interest']], labels=["Principal", "Interest"], autopct="%1.1f%%", startangle=90)
    ax1.set_title("Loan A: Principal vs Interest")
    ax1.axis('equal')
    st.pyplot(fig1, use_container_width=True)

    # Pie for Loan B
    fig1b, ax1b = plt.subplots(figsize=(4,3))
    ax1b.pie([principal, resB['total_interest']], labels=["Principal", "Interest"], autopct="%1.1f%%", startangle=90)
    ax1b.set_title("Loan B: Principal vs Interest")
    ax1b.axis('equal')
    st.pyplot(fig1b, use_container_width=True)

with vis_col2:
    # Balance over time combined chart
    plt.figure(figsize=(8,4))
    dfA = resA['schedule'].copy()
    dfB = resB['schedule'].copy()

    # Extend shorter dataframes with final balance 0 for consistent X axis if needed
    max_months = max(resA['months'], resB['months'])
    # Plot Remaining Balance vs Month
    plt.plot(dfA["Month"], dfA["Remaining Balance"], label=f"Loan A ({resA['months']} mo) -- EMI {fmt_currency(resA['emi'])}", linewidth=2)
    plt.plot(dfB["Month"], dfB["Remaining Balance"], label=f"Loan B ({resB['months']} mo) -- EMI {fmt_currency(resB['emi'])}", linewidth=2, linestyle="--")
    plt.title("Remaining Balance Over Time")
    plt.xlabel("Month")
    plt.ylabel("Remaining Balance (₹)")
    plt.grid(True)
    plt.legend()
    st.pyplot(plt.gcf(), use_container_width=True)
    plt.clf()

# Detailed amortization schedule tabs and downloads
st.markdown("### Amortization Schedules")
tab1, tab2 = st.tabs(["Loan A Schedule", "Loan B Schedule"])

with tab1:
    st.write(f"**Loan A** — EMI: {fmt_currency(resA['emi'])} | Months: {resA['months']} | Total Interest: {fmt_currency(resA['total_interest'])}")
    st.dataframe(resA['schedule'], use_container_width=True)
    # Downloads
    st.markdown(get_table_download_link(resA['schedule'], filename="amortization_loanA.csv"), unsafe_allow_html=True)
    excel_bytes = to_excel_bytes(resA['schedule'], sheet_name="LoanA_Amortization")
    st.download_button("📥 Download Excel (Loan A)", data=excel_bytes, file_name="amortization_loanA.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

with tab2:
    st.write(f"**Loan B** — EMI: {fmt_currency(resB['emi'])} | Months: {resB['months']} | Total Interest: {fmt_currency(resB['total_interest'])}")
    st.dataframe(resB['schedule'], use_container_width=True)
    st.markdown(get_table_download_link(resB['schedule'], filename="amortization_loanB.csv"), unsafe_allow_html=True)
    excel_bytes_b = to_excel_bytes(resB['schedule'], sheet_name="LoanB_Amortization")
    st.download_button("📥 Download Excel (Loan B)", data=excel_bytes_b, file_name="amortization_loanB.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# Extra: Show savings if choose one over the other
st.markdown("### Comparison Insights")
savings_interest = resB['total_interest'] - resA['total_interest']
savings_months = resB['months'] - resA['months']
if savings_interest > 0:
    st.success(f"Choosing Loan A over Loan B saves {fmt_currency(savings_interest)} in total interest and pays off {abs(savings_months)} month(s) sooner.")
elif savings_interest < 0:
    st.warning(f"Loan B saves {fmt_currency(abs(savings_interest))} in total interest compared to Loan A and pays off {abs(savings_months)} month(s) sooner.")
else:
    st.info("Both loans cost the same in total interest.")

st.markdown("---")
st.caption("Made with ❤️ — drop this `app.py` in a GitHub repo and deploy on Streamlit Cloud or run locally with `streamlit run app.py`.")
