# wdinvoice.py
import io
from pathlib import Path
from typing import Optional, Dict

import numpy as np
import pandas as pd
import streamlit as st

# word export
from docx import Document
from docx.shared import Pt

# Try to import reportlab for PDF generation; handle if missing
HAS_REPORTLAB = True
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
except Exception:
    HAS_REPORTLAB = False


# -----------------------
# Helpers
# -----------------------
def coerce_numeric(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.astype(str).str.replace(r"[^0-9.\-]", "", regex=True), errors="coerce").fillna(0.0)


def detect_sheet_with_basic(xls: pd.ExcelFile) -> str:
    for sheet in xls.sheet_names:
        df = xls.parse(sheet, nrows=5)
        cols = [str(c).lower() for c in df.columns]
        if any("basic" in c for c in cols):
            return sheet
    return xls.sheet_names[0]


def map_columns_by_headers(df: pd.DataFrame) -> Dict[str, Optional[str]]:
    """
    Map expected semantic keys to actual column names found in df.
    Preference rule: if both an '(hrs)' and '(RM)' column exist for the same pattern,
    prefer the '(RM)' column.
    """
    key_patterns = {
        "Basic Salary": ["basic salary", "basic"],
        "Overtime 1.5 (RM)": ["overtime 1.5", "ot 1.5", "ot 1.5hrs", "ot 1.5 (rm)"],
        "RD Overtime 1.25 (RM)": ["rd overtime 1.25", "rd ot 1.25", "rd ot 1.25hrs", "rd ot 1.25 (rm)"],
        "RD Overtime 2.0 (RM)": ["rd overtime 2.0", "rd ot 2.0", "rd ot 2", "rd ot 2.0 (rm)"],
        "PH Overtime 2.0 (RM)": ["ph overtime 2.0", "ph ot 2.0", "ph ot 2.0 (rm)"],
        "PH Overtime 3.0 (RM)": ["ph overtime 3.0", "ph ot 3.0", "ph ot 3.0 (rm)"],
        "Night Shift (RM)": ["night shift", "night (rm)", "night shift (rm)"],
        "Performance Bonus": ["performance bonus", "bonus"],
        "Transport Alow": ["transport alow", "transport allowance", "transport"],
        "Balance Annual Leave": ["balance annual leave", "balance al", "balance al leave"],
        "Backpay Overtime R/D 1.25 (RM)": [
            "backpay overtime r/d 1.25", "backpay r/d 1.25", "backpay overtime rd 1.25",
            "backpay rd 1.25", "backpay overtime r/d 1.25 (rm)", "backpay overtime r/d 1.25 (hrs)",
            "backpay overtime r/d 1.25 (hrs)", "backpay overtime rd 1.25 (hrs)"
        ],
        "Backpay Overtime R/D 2.0 (RM)": [
            "backpay overtime r/d 2.0", "backpay r/d 2.0", "backpay overtime rd 2.0",
            "backpay rd 2.0", "backpay overtime r/d 2.0 (rm)", "backpay overtime r/d 2.0 (hrs)"
        ],
        "Backpay Overtime PH2.0 (RM)": [
            "backpay overtime ph2.0", "backpay ph2.0", "backpay overtime ph 2.0",
            "backpay overtime ph2.0 (rm)", "backpay overtime ph2.0 (hrs)"
        ],
        "Backpay Overtime PH3.0 (RM)": [
            "backpay overtime ph3.0", "backpay ph3.0", "backpay overtime ph 3.0",
            "backpay overtime ph3.0 (rm)", "backpay overtime ph3.0 (hrs)"
        ],
        "Backpay Night Shift": ["backpay night", "backpay night shift"],
        "Backpay Transport": ["backpay transport"],
        "ABS BEFORE PH": ["abs before ph", "abs_before_ph", "abs before"],
        "Unpaid Leave": ["unpaid leave"],
        "Short Notice": ["short notice"],
        "EPF": ["epf"],
        "Socso": ["socso", "socs0"],
        "EIS": ["eis"],
        # Optional columns
        "Medical Reimbursement": ["medical", "medical reimburse", "medical reimbursement"],
        "Employee No": ["employee no", "employee no.", "emp no", "no"],
        "Name": ["name"]
    }

    lc_cols = {c: c.lower() for c in df.columns}

    def find_best_match(pattern_list):
        candidates = []
        for p in pattern_list:
            for orig_col, lc in lc_cols.items():
                if p in lc:
                    candidates.append(orig_col)
        # unique preserve order
        seen = set()
        candidates = [x for x in candidates if not (x in seen or seen.add(x))]
        if not candidates:
            return None
        # prefer RM-column
        for c in candidates:
            if "rm" in lc_cols[c] or "(rm)" in lc_cols[c]:
                return c
        return candidates[0]

    found = {}
    for key, patterns in key_patterns.items():
        found[key] = find_best_match(patterns)
    return found


def compute_gross_pay(df: pd.DataFrame, mapping: dict) -> pd.Series:
    adds = [
        "Basic Salary", "Overtime 1.5 (RM)", "RD Overtime 1.25 (RM)", "RD Overtime 2.0 (RM)",
        "PH Overtime 2.0 (RM)", "PH Overtime 3.0 (RM)", "Night Shift (RM)", "Performance Bonus",
        "Transport Alow", "Balance Annual Leave", "Backpay Overtime R/D 1.25 (RM)",
        "Backpay Overtime R/D 2.0 (RM)", "Backpay Overtime PH2.0 (RM)", "Backpay Overtime PH3.0 (RM)",
        "Backpay Night Shift", "Backpay Transport"
    ]
    subs = ["ABS BEFORE PH", "Unpaid Leave", "Short Notice"]

    total = pd.Series(np.zeros(len(df)), index=df.index, dtype=float)
    for col_key in adds:
        col = mapping.get(col_key)
        if col is not None:
            total = total + coerce_numeric(df[col])
    for col_key in subs:
        col = mapping.get(col_key)
        if col is not None:
            total = total - coerce_numeric(df[col])
    return total


def compute_hrdf(base_series: pd.Series, rate_percent: float = 1.0) -> pd.Series:
    return (base_series.round(2) * (rate_percent / 100.0)).round(2)


def make_invoice_excel(df: pd.DataFrame, per_emp: pd.DataFrame, company_invoice_df: pd.DataFrame, company_totals_ser: pd.Series) -> bytes:
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name="Raw_With_Calcs", index=False)
        per_emp.to_excel(writer, sheet_name="Per_Employee", index=False)
        company_invoice_df.to_excel(writer, sheet_name="Company_Invoice", index=False)
        company_totals_ser.to_frame().T.to_excel(writer, sheet_name="Company_Totals", index=False)

        workbook = writer.book
        fmt_currency = workbook.add_format({"num_format": "#,##0.00"})
        ws = writer.sheets["Company_Invoice"]
        # find col index of "Amount (RM)" if exists
        if "Amount (RM)" in company_invoice_df.columns:
            amt_idx = company_invoice_df.columns.get_loc("Amount (RM)")
            ws.set_column(amt_idx, amt_idx, 18, fmt_currency)
        # set column widths
        ws.set_column(0, 0, 6)   # No
        ws.set_column(1, 1, 50)  # Description
        ws.set_column(2, 3, 12)  # Qty, Unit
    out.seek(0)
    return out.read()


def make_invoice_word(company_invoice_df: pd.DataFrame, company_totals_ser: pd.Series, company_name: str = "Western digital") -> bytes:
    doc = Document()
    doc.styles['Normal'].font.name = 'Arial'
    doc.styles['Normal'].font.size = Pt(10)
    doc.add_heading(f"Invoice - {company_name}", level=1)
    doc.add_paragraph(f"Date: {pd.Timestamp('now').strftime('%Y-%m-%d')}")
    doc.add_paragraph("")
    doc.add_heading("Invoice Lines", level=2)
    # Company invoice table
    table = doc.add_table(rows=1, cols=len(company_invoice_df.columns))
    hdr = table.rows[0].cells
    for i, c in enumerate(company_invoice_df.columns):
        hdr[i].text = str(c)
    for _, r in company_invoice_df.iterrows():
        row_cells = table.add_row().cells
        for i, c in enumerate(company_invoice_df.columns):
            v = r[c]
            if isinstance(v, (int, float, np.number)):
                row_cells[i].text = f"{v:,.2f}"
            else:
                row_cells[i].text = str(v)
    doc.add_paragraph("")
    doc.add_heading("Company Totals", level=2)
    for k, v in company_totals_ser.items():
        if isinstance(v, (int, float, np.number)):
            doc.add_paragraph(f"{k}: RM {v:,.2f}")
        else:
            doc.add_paragraph(f"{k}: {v}")
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.read()


def make_invoice_pdf(company_invoice_df: pd.DataFrame, company_totals_ser: pd.Series, company_name: str = "Western digital") -> bytes:
    """
    Robust PDF invoice generator (reportlab) — fixed TableStyle coordinate tuples.
    """
    if not HAS_REPORTLAB:
        raise RuntimeError("reportlab not installed")

    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm

    bio = io.BytesIO()
    try:
        doc = SimpleDocTemplate(bio, pagesize=A4,
                                leftMargin=18*mm, rightMargin=18*mm,
                                topMargin=12*mm, bottomMargin=12*mm)

        styles = getSampleStyleSheet()
        style_title = ParagraphStyle("TitleCenter", parent=styles["Heading1"], alignment=1, fontSize=20, spaceAfter=6)
        style_normal = styles["Normal"]
        style_bold = ParagraphStyle("Bold", parent=styles["Normal"], fontName="Helvetica-Bold")
        style_small = ParagraphStyle("Small", parent=styles["Normal"], fontSize=9)
        style_amt_words = ParagraphStyle("AmtWords", parent=styles["Normal"], fontSize=10, leading=12)

        elems = []

        # Title
        elems.append(Paragraph(f"Invoice - {company_name}", style_title))
        elems.append(Spacer(1, 6))

        # Top block
        left_text = [
            "<b>WD Media (Malaysia) Sdn Bhd</b>",
            "Bayan Lepas Free Industrial Zone, Phase 3",
            "11900 Bayan Lepas, Pulau Pinang, Malaysia",
        ]
        left_para = Paragraph("<br/>".join(left_text), style_small)

        right_items = []
        right_items.append(f"<b>SUMMARY NO:</b> {company_totals_ser.get('SUMMARY NO', 'OSD25098-08')}")
        right_items.append(f"<b>DATE:</b> {pd.Timestamp('now').strftime('%Y-%m-%d')}")
        right_items.append("<b>TERMS:</b> 90 Days")
        right_items.append(f"<b>PO NUMBER:</b> {company_totals_ser.get('PO NUMBER', 'MY5125-P071193')}")
        right_para = Paragraph("<br/>".join(right_items), style_small)

        top_table = Table([[left_para, right_para]], colWidths=[110*mm, 60*mm])
        top_table.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "TOP"),
            ("LEFTPADDING", (0,0), (-1,-1), 0),
            ("RIGHTPADDING", (0,0), (-1,-1), 0),
        ]))
        elems.append(top_table)
        elems.append(Spacer(1,12))

        # Metrics table
        metric_rows = [["Metric", "Value"]]
        metric_order = [
            "Company", "Total Gross Pay", "Total Employer Statutory",
            "Medical Reimbursement", "Insurance Total", "Management Fee 15%",
            "Background Screening", "Grand Total", "SST Base (Med + Ins + Mgmt Fee)",
            "SST 8%", "Subtotal (Excluding SST)", "Total (Including SST)", "Amount in words"
        ]
        for key in metric_order:
            if key in company_totals_ser.index:
                v = company_totals_ser[key]
                if isinstance(v, (int, float, np.number)):
                    metric_rows.append([key, f"RM {v:,.2f}"])
                else:
                    metric_rows.append([key, str(v)])
        for k, v in company_totals_ser.items():
            if k not in metric_order:
                metric_rows.append([k, f"{v}"])

        metric_table_data = []
        for r in metric_rows:
            row = []
            for cell in r:
                text = str(cell) if cell is not None else ""
                row.append(Paragraph(text, style_small))
            metric_table_data.append(row)

        metric_table = Table(metric_table_data, colWidths=[85*mm, 65*mm])
        metric_table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#666666")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("ALIGN", (1,1), (1,-1), "RIGHT"),
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 6),
            ("RIGHTPADDING", (0,0), (-1,-1), 6),
        ]))
        elems.append(metric_table)
        elems.append(Spacer(1,12))

        # Amount in words
        amt_words = company_totals_ser.get("Amount in words") or company_totals_ser.get("Amount in Words") or ""
        if amt_words:
            elems.append(Paragraph("<b>Amount in Words:</b>", style_bold))
            elems.append(Paragraph(str(amt_words), style_amt_words))
            elems.append(Spacer(1,12))

        # Invoice lines
        lines_df = company_invoice_df.reset_index(drop=True)
        lines_cols = lines_df.columns.tolist()
        header = [Paragraph(str(c), style_bold) for c in lines_cols]
        data = [header]
        for _, row in lines_df.iterrows():
            row_cells = []
            for c in  lines_cols:
                v = row[c]
                if pd.isna(v):
                    text = ""
                elif isinstance(v, (int, float, np.number)):
                    text = f"{v:,.2f}" if isinstance(v, float) or c.lower().find("amount") >= 0 else str(v)
                else:
                    text = str(v)
                row_cells.append(Paragraph(text, style_small))
            data.append(row_cells)

        # column widths
        ncols = len(lines_cols)
        if ncols >= 5:
            colw = [18*mm, 90*mm, 20*mm, 25*mm, 30*mm] + [20*mm] * max(0, ncols-5)
        else:
            total_width = 180 * mm
            colw = [total_width / ncols] * ncols

        invoice_lines_table = Table(data, colWidths=colw, repeatRows=1)
        invoice_lines_table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#d9d9d9")),
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("ALIGN", (-1,1), (-1,-1), "RIGHT"),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 6),
            ("RIGHTPADDING", (0,0), (-1,-1), 6),
            ("FONTNAME", (0,0), (-1,-1), "Helvetica")
        ]))
        elems.append(invoice_lines_table)

        elems.append(Spacer(1,18))
        elems.append(Paragraph("Prepared by: ____________________", style_small))
        elems.append(Spacer(1,6))
        elems.append(Paragraph("Approved by: ____________________", style_small))

        doc.build(elems)
        bio.seek(0)
        return bio.read()

    except Exception as e:
        raise RuntimeError(f"PDF generation failed: {type(e).__name__}: {e}")


# -----------------------
# Streamlit UI
# -----------------------
st.set_page_config(page_title="WD Payroll Invoice Generator", layout="wide")
st.title("🧾 WD Payroll Invoice Generator")

uploaded = st.file_uploader("Upload attendance / payroll Excel", type=["xlsx", "xls"])
if uploaded is None:
    st.info("Upload an Excel file with your payroll table (header row must include Basic Salary and other columns).")
    st.stop()

xls = pd.ExcelFile(uploaded)
sheet_default = detect_sheet_with_basic(xls)

sheet = st.selectbox("Choose sheet", xls.sheet_names, index=xls.sheet_names.index(sheet_default))
raw_df = xls.parse(sheet)
raw_df.columns = [str(c).strip() for c in raw_df.columns]
raw_df = raw_df.dropna(how="all")

st.subheader("Preview of uploaded sheet (first 20 rows)")
st.dataframe(raw_df.head(20))

# Detect columns
mapping = map_columns_by_headers(raw_df)

# Compact mapping UI inside expander with dropdowns
st.subheader("Detected columns mapping (adjust if necessary)")

col_choices = ["None"] + list(raw_df.columns)


def prefer_rm_sibling(df, mapped_name):
    if not mapped_name or mapped_name == "None":
        return mapped_name
    lc = mapped_name.lower()
    if "hr" in lc or "hrs" in lc:
        base = mapped_name.lower().replace("(hrs)", "").replace("hrs", "").replace("(hr)", "").replace("hr", "").replace("(", "").replace(")", "").strip()
        for c in df.columns:
            lc2 = c.lower()
            if base in lc2 and ("rm" in lc2 or "(rm)" in lc2):
                return c
    return mapped_name


with st.expander("Edit detected mappings (open to change)"):
    final_mapping = {}
    # keep deterministic order
    for key in sorted(mapping.keys()):
        detected = mapping.get(key) or "None"
        if detected not in col_choices:
            detected = "None"
        sel = st.selectbox(f"Column for '{key}'", options=col_choices, index=col_choices.index(detected))
        sel_pref = prefer_rm_sibling(raw_df, sel)
        final_mapping[key] = sel_pref if sel_pref != "None" else None

mapping = final_mapping.copy()

# Manual invoice header inputs (user-keyed values)
st.subheader("Invoice header (manual)")
summary_no = st.text_input("SUMMARY NO", value="OSD25098-08")
invoice_date = st.date_input("Date", value=pd.Timestamp("now").date())
terms = st.text_input("TERMS", value="90 Days")
po_number = st.text_input("PO NUMBER", value="MY5125-P071193")
attention = st.text_input("Attention (e.g. HR Department)", value="HR Department")
company_address_block = st.text_area("Company / Billing address (left block)", height=80,
    value="""WD Media (Malaysia) Sdn Bhd
Bayan Lepas Free Industrial Zone, Phase 3
11900 Bayan Lepas, Pulau Pinang, Malaysia""")

# Compute payroll columns
with st.spinner("Computing payroll..."):
    # Ensure numeric columns exist in raw_df
    for v in mapping.values():
        if v and v not in raw_df.columns:
            # skip - mapping value not in df
            pass

    gross = compute_gross_pay(raw_df, mapping)
    raw_df["Gross Pay"] = gross

    # HRDF base
    basic_col = mapping.get("Basic Salary")
    unpaid_col = mapping.get("Unpaid Leave")
    abs_col = mapping.get("ABS BEFORE PH")
    bal_al_col = mapping.get("Balance Annual Leave")

    base_hrdf = pd.Series(np.zeros(len(raw_df)))
    if basic_col:
        base_hrdf = (coerce_numeric(raw_df[basic_col]) - coerce_numeric(raw_df[unpaid_col]) - coerce_numeric(raw_df[abs_col]) + coerce_numeric(raw_df[bal_al_col])).round(2)

    # HRDF rate choice (1% or 15% as discussed)
    hrdf_choice = st.selectbox("HRDF rate to apply", options=[1.0, 15.0], index=0, format_func=lambda x: f"{x}%")
    raw_df["HRDF"] = compute_hrdf(base_hrdf, hrdf_choice)

    # Statutory contributions
    epf_col = mapping.get("EPF")
    socso_col = mapping.get("Socso")
    eis_col = mapping.get("EIS")
    epf = coerce_numeric(raw_df[epf_col]) if epf_col else pd.Series(np.zeros(len(raw_df)))
    socso = coerce_numeric(raw_df[socso_col]) if socso_col else pd.Series(np.zeros(len(raw_df)))
    eis = coerce_numeric(raw_df[eis_col]) if eis_col else pd.Series(np.zeros(len(raw_df)))

    raw_df["Total Employer Statutory"] = (epf + socso + eis + raw_df["HRDF"]).round(2)
    raw_df["Service Fee 15%"] = (raw_df["Gross Pay"] * 0.15).round(2)

# Build per-employee summary
summary_cols = []
# prefer named basic column if present
if mapping.get("Basic Salary"):
    summary_cols.append(mapping.get("Basic Salary"))
else:
    summary_cols.append("Basic Salary")
# ensure we use our computed names for display in per_emp
raw_df = raw_df.rename(columns={mapping.get("Basic Salary"): "Basic Salary"}) if mapping.get("Basic Salary") in raw_df.columns else raw_df
# ensure Gross Pay exists
if "Gross Pay" not in raw_df.columns:
    raw_df["Gross Pay"] = gross

if "Employee No" in raw_df.columns:
    per_emp = raw_df.groupby("Employee No").agg({
        "Basic Salary": "first",
        "Gross Pay": "sum",
        "HRDF": "sum",
        "Total Employer Statutory": "sum",
        "Service Fee 15%": "sum"
    }).reset_index()
else:
    # fallback to name or row-level
    if "Name" in raw_df.columns:
        per_emp = raw_df.groupby("Name").agg({
            "Basic Salary": "first",
            "Gross Pay": "sum",
            "HRDF": "sum",
            "Total Employer Statutory": "sum",
            "Service Fee 15%": "sum"
        }).reset_index()
    else:
        per_emp = raw_df[["Basic Salary", "Gross Pay", "HRDF", "Total Employer Statutory", "Service Fee 15%"]].copy()

# Round per_emp numeric columns
for c in per_emp.select_dtypes(include=["number"]).columns:
    per_emp[c] = per_emp[c].round(2)

st.subheader("Payroll Summary (per employee)")
st.dataframe(per_emp.head(50))

# -----------------------
# Invoice builder (paste after per_emp is computed and displayed)
# -----------------------

# Totals from per-employee summary
total_gross_pay = per_emp["Gross Pay"].sum().round(2)
total_statutory = per_emp["Total Employer Statutory"].sum().round(2)

# Medical reimbursement auto-detect
med_col_candidates = [c for c in raw_df.columns if 'medical' in str(c).lower()]
if med_col_candidates:
    med_col = med_col_candidates[0]
    med_total_auto = coerce_numeric(raw_df[med_col]).sum().round(2)
else:
    med_col = None
    med_total_auto = 0.0

st.subheader("Invoice extras (automatic + manual overrides)")
if med_col:
    st.write(f"Detected Medical Reimbursement column: **{med_col}** → total = RM {med_total_auto:,.2f}")
use_med_auto = st.checkbox("Use detected Medical Reimbursement total", value=bool(med_col))
if use_med_auto and med_col:
    med_reimbursement = med_total_auto
else:
    med_reimbursement = st.number_input("Manual: Medical Reimbursement total (RM)", value=0.00, step=1.0, format="%.2f")

# Insurance = number_of_employees * 50 (fixed unit)
if "Employee No" in per_emp.columns:
    emp_count = int(per_emp['Employee No'].nunique())
elif "Name" in per_emp.columns:
    emp_count = int(per_emp['Name'].nunique())
else:
    emp_count = int(len(per_emp))

st.write(f"Detected employees (for insurance calculation): **{emp_count}**")
insurance_unit_fixed = 50.0
insurance_unit = st.number_input("Insurance unit price (RM) — fixed default 50", value=insurance_unit_fixed, step=1.0, format="%.2f")
insurance_total = round(emp_count * insurance_unit, 2)

# Background screening: manual qty; unit default
st.markdown("**Background screening** (manual qty)")
bg_qty = st.number_input("Background screening - Qty (pax)", min_value=0, value=0, step=1)
bg_unit_default = 10.0
bg_unit = st.number_input("Background screening - Unit price (RM)", value=bg_unit_default, step=1.0, format="%.2f")
bg_total = round(bg_qty * bg_unit, 2)

# Management fee = 15% of total gross pay
management_fee = round(total_gross_pay * 0.15, 2)

# Grand total (excluding SST)
grand_total = round(total_gross_pay + total_statutory + med_reimbursement + insurance_total + management_fee + bg_total, 2)

# Build invoice rows
invoice_rows = [
    {"No": 1, "Description": "Gross Pay", "Qty": 1, "Unit": "", "Amount (RM)": total_gross_pay},
    {"No": 2, "Description": "Employer Statutory", "Qty": 1, "Unit": "", "Amount (RM)": total_statutory},
    {"No": 3, "Description": "Medical Reimbursement (Exclude Management Fee)", "Qty": 1, "Unit": "", "Amount (RM)": round(med_reimbursement, 2)},
    {"No": 4, "Description": "Insurance (Exclude Management Fee)", "Qty": emp_count, "Unit": f"{insurance_unit:.2f}", "Amount (RM)": insurance_total},
    {"No": 5, "Description": "Management Fee 15%", "Qty": 1, "Unit": "", "Amount (RM)": management_fee},
    {"No": 6, "Description": "Background Screening", "Qty": int(bg_qty), "Unit": f"{bg_unit:.2f}", "Amount (RM)": bg_total},
]
company_invoice_df = pd.DataFrame(invoice_rows)
company_invoice_df["Amount (RM)"] = company_invoice_df["Amount (RM)"].astype(float).round(2)

totals_display = pd.DataFrame([{
    "No": "",
    "Description": "Grand Total (All items)",
    "Qty": "",
    "Unit": "",
    "Amount (RM)": grand_total
}])

st.subheader("Invoice Preview")
st.dataframe(pd.concat([company_invoice_df, totals_display], ignore_index=True).reset_index(drop=True))

# Manual header values already captured above (summary_no, invoice_date, terms, po_number, attention, company_address_block)

# --- SST and Amount-in-Words (correct formula version) ---
# SST base is Med + Insurance + Management Fee
sst_base = med_reimbursement + insurance_total + management_fee
sst_amount = round(sst_base * 0.08, 2)  # 8%
subtotal_ex_sst = round(total_gross_pay + total_statutory + med_reimbursement + insurance_total + management_fee + bg_total, 2)
total_including_sst = round(subtotal_ex_sst + sst_amount, 2)

st.subheader("Invoice Totals with SST (8%)")
st.write(f"**SST Base (Med + Insurance + Mgmt Fee):** RM {sst_base:,.2f}")
st.write(f"**SST 8%:** RM {sst_amount:,.2f}")
st.write(f"**Subtotal (Excluding SST):** RM {subtotal_ex_sst:,.2f}")
st.write(f"**Total (Including SST):** RM {total_including_sst:,.2f}")

# Amount in words conversion
def _int_to_words(n: int) -> str:
    to19 = ('Zero','One','Two','Three','Four','Five','Six','Seven','Eight','Nine',
            'Ten','Eleven','Twelve','Thirteen','Fourteen','Fifteen','Sixteen',
            'Seventeen','Eighteen','Nineteen')
    tens = ('', '', 'Twenty','Thirty','Forty','Fifty','Sixty','Seventy','Eighty','Ninety')
    def words(num):
        if num < 20:
            return to19[num]
        if num < 100:
            return tens[num//10] + ('' if num%10==0 else ' ' + to19[num%10])
        if num < 1000:
            return to19[num//100] + ' Hundred' + ('' if num%100==0 else ' ' + words(num%100))
        for p, w in [(10**9, 'Billion'), (10**6, 'Million'), (10**3, 'Thousand')]:
            if num >= p:
                q, r = divmod(num, p)
                return words(q) + ' ' + w + ('' if r==0 else ' ' + words(r))
        return ''
    return words(n)


def amount_to_words_rm(amount: float) -> str:
    amt = round(amount + 1e-9, 2)
    ringgit = int(amt)
    cents = int(round((amt - ringgit) * 100))
    ringgit_words = _int_to_words(ringgit)
    cents_words = _int_to_words(cents)
    return f"Ringgit Malaysia: {ringgit_words} And Cents {cents_words} Only"


amount_words = amount_to_words_rm(total_including_sst)

st.subheader("Amount in Words")
st.text(amount_words)

# Prepare company totals as a pd.Series (include manual header values)
company_name = st.text_input("Company name", value="Western digital")
company_totals = {
    "Company": company_name,
    "SUMMARY NO": summary_no,
    "DATE": invoice_date.strftime("%Y-%m-%d"),
    "TERMS": terms,
    "PO NUMBER": po_number,
    "Attention": attention,
    "Address Block": company_address_block,
    "Total Gross Pay": total_gross_pay,
    "Total Employer Statutory": total_statutory,
    "Medical Reimbursement": round(med_reimbursement, 2),
    "Insurance Total": insurance_total,
    "Management Fee 15%": management_fee,
    "Background Screening": bg_total,
    "Grand Total": grand_total,
    "SST Base (Med + Ins + Mgmt Fee)": float(sst_base),
    "SST 8%": float(sst_amount),
    "Subtotal (Excluding SST)": float(subtotal_ex_sst),
    "Total (Including SST)": float(total_including_sst),
    "Amount in words": amount_words.replace('\n', ' ')
}
company_totals_series = pd.Series(company_totals)

# Exports
excel_bytes = make_invoice_excel(raw_df, per_emp, company_invoice_df, company_totals_series)
st.download_button("Download Invoice Excel", data=excel_bytes, file_name="WD_Company_Invoice.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# Word
try:
    word_bytes = make_invoice_word(company_invoice_df, company_totals_series, company_name=company_name)
    st.download_button("Download Word invoice", data=word_bytes, file_name="wd_invoice.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
except Exception as e:
    st.info("Word export unavailable or failed: " + str(e))

# PDF
if HAS_REPORTLAB:
    try:
        pdf_bytes = make_invoice_pdf(company_invoice_df, company_totals_series, company_name=company_name)
        st.download_button("Download PDF invoice", data=pdf_bytes, file_name="wd_invoice.pdf", mime="application/pdf")
    except Exception as e:
        st.info("PDF export failed: " + str(e))
else:
    st.info("PDF export disabled: reportlab not installed. Install with `pip install reportlab` to enable PDF export.")

st.success("Done — download invoice or upload another file.")
