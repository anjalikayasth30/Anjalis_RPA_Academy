import streamlit as st
import pandas as pd
import os
from rule_engine import load_rules, run_audits, build_pdf, normalise_columns

st.set_page_config(
    page_title="Anjali's RPA Academy | Transaction Audit",
    page_icon="logo.png" if os.path.exists("logo.png") else "📊",
    layout="wide"
)

ADMIN_ID = "7779085688"
ADMIN_PASSWORD = "Anjali@123"

st.markdown("""
<style>
.stApp { background: #f6f8fb; }
.brand {font-size:30px;font-weight:800;color:#12355b}
.sub {color:#667085;margin-bottom:16px}
div[data-testid="stMetric"] {background:white;border-radius:12px;padding:14px;border:1px solid #e5e7eb}
</style>
""", unsafe_allow_html=True)

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False

def login():
    c1, c2, c3 = st.columns([1, 1.2, 1])
    with c2:
        if os.path.exists("logo.png"):
            st.image("logo.png", use_container_width=True)
        else:
            st.markdown("<div class='brand'>Anjali's RPA Academy</div>", unsafe_allow_html=True)
        st.markdown("<div class='sub' style='text-align:center;'>Professional Transaction Audit Dashboard</div>", unsafe_allow_html=True)
        with st.form("login_form"):
            uid = st.text_input("Admin Login ID")
            pwd = st.text_input("Password", type="password")
            ok = st.form_submit_button("Login", use_container_width=True)
        if ok:
            if uid == ADMIN_ID and pwd == ADMIN_PASSWORD:
                st.session_state.logged_in = True
                st.rerun()
            else:
                st.error("Invalid Login ID or Password")

if not st.session_state.logged_in:
    login()
    st.stop()

# Sidebar branding
if os.path.exists("logo.png"):
    st.sidebar.image("logo.png", use_container_width=True)
else:
    st.sidebar.markdown("## Anjali's RPA Academy")

if st.sidebar.button("Logout"):
    st.session_state.logged_in = False
    st.rerun()

rules = load_rules()

header_col1, header_col2 = st.columns([1.2, 5])
with header_col1:
    if os.path.exists("logo.png"):
        st.image("logo.png", use_container_width=True)
with header_col2:
    st.markdown("<div class='brand'>Transaction Audit Dashboard</div>", unsafe_allow_html=True)
    st.caption("CA-ready • P2P Audit • Excel Exception Report • PDF Management Summary")

uploaded = st.file_uploader("Upload transaction Excel file", type=["xlsx","xls","csv"])
if not uploaded:
    st.info("Upload the transaction file to begin.")
    st.stop()

if uploaded.name.lower().endswith(".csv"):
    raw_df = pd.read_csv(uploaded)
else:
    xls = pd.ExcelFile(uploaded)
    sheet = st.selectbox("Select transaction sheet", xls.sheet_names)
    raw_df = pd.read_excel(uploaded, sheet_name=sheet)

df = normalise_columns(raw_df)
st.success(f"Loaded {len(df):,} rows and {len(df.columns):,} columns")
with st.expander("Preview uploaded data"):
    st.dataframe(df.head(20), use_container_width=True)

st.subheader("1. Select Audit Rules")
st.caption("Select individual rules, complete stages, or all rules.")
stages = ["All"] + sorted(rules["Cycle Stage"].dropna().astype(str).unique().tolist())
stage_filter = st.multiselect("Audit Stages", stages, default=["All"])
visible = rules if "All" in stage_filter else rules[rules["Cycle Stage"].astype(str).isin(stage_filter)]

select_all = st.checkbox("Select all visible audit rules")
options = visible["Rule ID"].astype(str).tolist()
default_rules = options if select_all else []
selected = st.multiselect(
    "Rules",
    options=options,
    default=default_rules,
    format_func=lambda rid: f"{rid} | {visible.loc[visible['Rule ID'].astype(str)==rid, 'Rule Name'].iloc[0]}"
)

if selected:
    st.dataframe(
        visible[visible["Rule ID"].astype(str).isin(selected)][
            ["Rule ID","Rule Name","Cycle Stage","Severity","Exact Excel Columns","Configurable Threshold / Parameter"]
        ],
        use_container_width=True, hide_index=True
    )

st.subheader("2. Run Audit")
if st.button("Run Selected Audits", type="primary", use_container_width=True, disabled=not selected):
    selected_rules = rules[rules["Rule ID"].astype(str).isin(selected)].copy()
    with st.spinner("Running audit rules..."):
        exceptions, summary, coverage = run_audits(df, selected_rules)

    st.session_state["exceptions"] = exceptions
    st.session_state["summary"] = summary
    st.session_state["coverage"] = coverage

if "exceptions" in st.session_state:
    exceptions = st.session_state["exceptions"]
    summary = st.session_state["summary"]
    coverage = st.session_state["coverage"]

    st.subheader("3. Audit Results")
    a,b,c,d = st.columns(4)
    a.metric("Transactions Tested", f"{len(df):,}")
    b.metric("Rules Selected", f"{len(selected):,}")
    c.metric("Exceptions", f"{len(exceptions):,}")
    d.metric("Rules Executed", int((coverage["Status"]=="Executed").sum()))

    st.dataframe(summary, use_container_width=True, hide_index=True)
    with st.expander("Rule execution / column coverage"):
        st.dataframe(coverage, use_container_width=True, hide_index=True)

    st.subheader("Exception Transactions")
    st.dataframe(exceptions, use_container_width=True, hide_index=True, height=500)

    from io import BytesIO
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        exceptions.to_excel(writer, sheet_name="Transaction_Audit", index=False)
        summary.to_excel(writer, sheet_name="Rule_Summary", index=False)
        coverage.to_excel(writer, sheet_name="Rule_Coverage", index=False)
    st.download_button(
        "Download Excel Report — transaction_audit.xlsx",
        out.getvalue(),
        file_name="transaction_audit.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    pdf = build_pdf(summary, coverage, len(df), len(exceptions))
    st.download_button(
        "Download PDF Report — transaction_audit.pdf",
        pdf,
        file_name="transaction_audit.pdf",
        mime="application/pdf"
    )
