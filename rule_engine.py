import re
from io import BytesIO
import pandas as pd
import numpy as np

def normalise_columns(df):
    out = df.copy()
    out.columns = [str(c).strip() for c in out.columns]
    return out

def load_rules():
    return pd.read_excel("P2P_Audit_Rules_Master_100_Rules.xlsx", sheet_name="Audit_Rules_Master")

def _blank(s):
    return s.isna() | s.astype(str).str.strip().eq("")

def _date(s):
    return pd.to_datetime(s, errors="coerce")

def _amount(s):
    return pd.to_numeric(s, errors="coerce")

def _threshold(text, default=7):
    nums = re.findall(r"(?<!\d)(\d{1,9})(?!\d)", str(text))
    return int(nums[0]) if nums else default

def _required(rule):
    x = str(rule.get("Exact Excel Columns",""))
    return [c.strip() for c in x.split(",") if c.strip()]

def _evaluate(df, rule):
    rid = str(rule["Rule ID"])
    name = str(rule["Rule Name"]).lower()
    cols = set(df.columns)

    if "duplicate supplier by gstin" in name and {"GSTIN","Supplier_Number"} <= cols:
        bad = df["GSTIN"].notna() & df.groupby("GSTIN")["Supplier_Number"].transform("nunique").gt(1)
        return bad, "Same GSTIN linked to multiple supplier numbers"
    if "duplicate supplier by pan" in name and {"PAN","Supplier_Number"} <= cols:
        bad = df["PAN"].notna() & df.groupby("PAN")["Supplier_Number"].transform("nunique").gt(1)
        return bad, "Same PAN linked to multiple supplier numbers"
    if "shared bank account suffix" in name and {"Bank_Name","Account_Last4","Supplier_Number"} <= cols:
        key = df["Bank_Name"].astype(str)+"|"+df["Account_Last4"].astype(str)
        bad = key.map(df.assign(_k=key).groupby("_k")["Supplier_Number"].nunique()).gt(1)
        return bad, "Bank name and masked account suffix shared by multiple suppliers"
    if "missing gstin/pan" in name and {"GSTIN","PAN"} <= cols:
        bad = _blank(df["GSTIN"]) | _blank(df["PAN"])
        return bad, "GSTIN or PAN is blank"
    if "inactive" in name and "status" in name:
        for c in ["Supplier_Status","Status","Approval_Status"]:
            if c in cols:
                bad = df[c].astype(str).str.strip().str.lower().ne("active")
                return bad, f"{c} is not Active"
    if "approval bypass" in name and {"Approval_Status","Approved_Date"} <= cols:
        bad = df["Approval_Status"].astype(str).str.lower().ne("approved") | _blank(df["Approved_Date"])
        return bad, "Approval status/date indicates approval bypass"
    if "before requisition date" in name and {"PO_Creation_Date","Requisition_Date"} <= cols:
        bad = _date(df["PO_Creation_Date"]) < _date(df["Requisition_Date"])
        return bad, "PO creation date is before requisition date"
    if "before bank effective date" in name and {"Payment_Date","Effective_Date"} <= cols:
        bad = _date(df["Payment_Date"]) < _date(df["Effective_Date"])
        return bad, "Payment date is before bank effective date"
    if "shortly before payment" in name:
        date_col = next((c for c in ["Last_Change_Date","Supplier_Update_Date","Bank_Change_Date"] if c in cols), None)
        if date_col and "Payment_Date" in cols:
            days = (_date(df["Payment_Date"])-_date(df[date_col])).dt.days
            t = _threshold(rule.get("Configurable Threshold / Parameter","7 days"))
            bad = days.between(0,t)
            return bad, f"{date_col} occurred within {t} days before payment"
    if "rapidly used" in name and "Supplier_Creation_Date" in cols:
        use_col = next((c for c in ["PO_Creation_Date","Invoice_Date","Payment_Date"] if c in cols), None)
        if use_col:
            t = _threshold(rule.get("Configurable Threshold / Parameter","7 days"))
            days = (_date(df[use_col])-_date(df["Supplier_Creation_Date"])).dt.days
            return days.between(0,t), f"Supplier used within {t} days of creation"
    if "round-value" in name and "Requisition_Amount" in cols:
        t = _threshold(rule.get("Configurable Threshold / Parameter","100000"))
        amt = _amount(df["Requisition_Amount"])
        return amt.notna() & amt.mod(t).eq(0), f"Requisition amount is an exact multiple of {t}"
    if "duplicate" in name:
        candidate = next((c for c in ["Invoice_Number","Invoice_ID","Payment_ID","PO_Number","Requisition_Number"] if c in cols), None)
        if candidate:
            bad = df[candidate].notna() & df.duplicated(candidate, keep=False)
            return bad, f"Duplicate {candidate}"
    if "blank" in name or "missing" in name:
        req = [c for c in _required(rule) if c in cols]
        if req:
            bad = pd.concat([_blank(df[c]) for c in req], axis=1).any(axis=1)
            return bad, "Required audit field contains blank value"

    return None, None

def run_audits(df, rules):
    exceptions = []
    summary_rows = []
    coverage_rows = []

    for _, rule in rules.iterrows():
        required = _required(rule)
        missing = [c for c in required if c not in df.columns]
        if missing:
            coverage_rows.append({
                "Rule ID": rule["Rule ID"], "Rule Name": rule["Rule Name"],
                "Status": "Skipped - Missing Columns", "Missing Columns": ", ".join(missing)
            })
            summary_rows.append({"Rule ID":rule["Rule ID"],"Rule Name":rule["Rule Name"],"Severity":rule["Severity"],"Exceptions":0,"Status":"Skipped"})
            continue

        mask, remark = _evaluate(df, rule)
        if mask is None:
            coverage_rows.append({
                "Rule ID":rule["Rule ID"],"Rule Name":rule["Rule Name"],
                "Status":"Needs Rule Mapping", "Missing Columns":""
            })
            summary_rows.append({"Rule ID":rule["Rule ID"],"Rule Name":rule["Rule Name"],"Severity":rule["Severity"],"Exceptions":0,"Status":"Needs Rule Mapping"})
            continue

        mask = pd.Series(mask, index=df.index).fillna(False).astype(bool)
        hit = df.loc[mask].copy()
        if len(hit):
            hit.insert(0, "Audit_Rule_ID", rule["Rule ID"])
            hit.insert(1, "Audit_Rule_Name", rule["Rule Name"])
            hit.insert(2, "Severity", rule["Severity"])
            hit.insert(3, "Audit_Remark", remark)
            exceptions.append(hit)

        coverage_rows.append({"Rule ID":rule["Rule ID"],"Rule Name":rule["Rule Name"],"Status":"Executed","Missing Columns":""})
        summary_rows.append({"Rule ID":rule["Rule ID"],"Rule Name":rule["Rule Name"],"Severity":rule["Severity"],"Exceptions":int(mask.sum()),"Status":"Executed"})

    exc = pd.concat(exceptions, ignore_index=True) if exceptions else pd.DataFrame(columns=["Audit_Rule_ID","Audit_Rule_Name","Severity","Audit_Remark"]+list(df.columns))
    return exc, pd.DataFrame(summary_rows), pd.DataFrame(coverage_rows)

def build_pdf(summary, coverage, transactions, exceptions):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    b = BytesIO()
    doc = SimpleDocTemplate(b, pagesize=A4)
    styles = getSampleStyleSheet()
    story = [Paragraph("Anjali's RPA", styles["Title"]),
             Paragraph("Transaction Audit Report", styles["Heading2"]),
             Paragraph(f"Transactions Tested: {transactions:,} | Total Exceptions: {exceptions:,}", styles["Normal"]),
             Spacer(1,12)]
    data = [["Rule ID","Rule Name","Severity","Exceptions","Status"]] + summary[["Rule ID","Rule Name","Severity","Exceptions","Status"]].astype(str).values.tolist()
    t = Table(data, repeatRows=1, colWidths=[55,210,60,60,75])
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.lightgrey),("GRID",(0,0),(-1,-1),0.25,colors.grey),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),7)
    ]))
    story.append(t)
    doc.build(story)
    return b.getvalue()
