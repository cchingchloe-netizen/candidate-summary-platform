import streamlit as st
import pandas as pd
import pdfplumber
import re
from io import BytesIO
from datetime import datetime
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Candidate Summary Platform",
    layout="wide",
    page_icon="📋",
    initial_sidebar_state="expanded"
)

# ==================== Session State ====================
if "candidates" not in st.session_state:
    st.session_state.candidates = []
if "next_id" not in st.session_state:
    st.session_state.next_id = 1
if "job_title" not in st.session_state:
    st.session_state.job_title = "CEO Office Assistant"
if "desired_profile" not in st.session_state:
    st.session_state.desired_profile = (
        "Direct C-suite / executive support experience preferred. "
        "Bilingual or trilingual (Cantonese strongly preferred). "
        "HK-based or IANG visa holder. "
        "Strong schedule, meeting and travel coordination skills. High discretion."
    )
if "job_description" not in st.session_state:
    st.session_state.job_description = ""

# ==================== Sidebar: Job Setup ====================
with st.sidebar:
    st.header("🎯 Job Setup")
    st.session_state.job_title = st.text_input(
        "Position Title",
        value=st.session_state.job_title
    )
    st.session_state.desired_profile = st.text_area(
        "Desired Profile / Screening Criteria",
        value=st.session_state.desired_profile,
        height=140,
        help="Key requirements used when screening CVs"
    )
    st.session_state.job_description = st.text_area(
        "Full Job Description (optional)",
        value=st.session_state.job_description,
        height=180
    )
    st.divider()
    st.caption("Changes here are used for reference when reviewing candidates.")

# ==================== Main Title ====================
st.title("📋 Candidate Summary Platform")
st.caption("Upload CVs → Screen → Record shortlisted candidates → Update interview details & remarks → Download Excel")

# ==================== CV Upload ====================
st.subheader("1. Upload & Screen CVs")

uploaded_files = st.file_uploader(
    "Upload CV PDFs (multiple allowed)",
    type=["pdf"],
    accept_multiple_files=True
)

def extract_text(file) -> str:
    text = ""
    try:
        with pdfplumber.open(file) as pdf:
            for page in pdf.pages[:5]:  # first 5 pages usually enough
                t = page.extract_text()
                if t:
                    text += t + "\n"
    except Exception:
        pass
    return text

def extract_fields(text: str, filename: str) -> dict:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    name = lines[0] if lines else filename.replace(".pdf", "").replace("_", " ")
    name = re.sub(r"^(resume|cv|curriculum vitae)[:\s\-]*", "", name, flags=re.I).strip()

    # Contact
    phones = re.findall(r"(\+?\d[\d\s\-()]{8,18}\d)", text)
    emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", text)
    contact_parts = []
    if phones:
        contact_parts.append(phones[0].strip())
    if emails:
        contact_parts.append(emails[0])
    contact = "\n".join(contact_parts) if contact_parts else "—"

    # Education block (simple)
    edu_lines = []
    capture = False
    for ln in lines:
        low = ln.lower()
        if any(k in low for k in ["education", "教育", "academic", "university", "college"]):
            capture = True
        if capture:
            edu_lines.append(ln)
            if len(edu_lines) >= 8:
                break
        if capture and any(k in low for k in ["experience", "internship", "work", "工作", "實習"]):
            break
    education = "\n".join(edu_lines[:6]) if edu_lines else "—"

    # Experience summary
    exp_lines = []
    capture = False
    for ln in lines:
        low = ln.lower()
        if any(k in low for k in ["experience", "internship", "employment", "工作经历", "实习经历", "professional"]):
            capture = True
            continue
        if capture:
            if any(k in low for k in ["education", "skill", "language", "award", "教育", "技能"]):
                break
            if len(ln) > 15:
                exp_lines.append(ln)
            if len(exp_lines) >= 10:
                break
    experience = "\n".join(exp_lines[:8]) if exp_lines else "—"

    return {
        "Name": name,
        "University": education.split("\n")[0] if education != "—" else "—",
        "Academic Level": "",
        "Major / Programme": "",
        "Contact Details": contact,
        "Available Time / Notice": "",
        "Brief Working Experience": experience[:600],
        "Interview Status": "Pending Screening",
        "Interview Date": "",
        "Interview Time": "",
        "Interviewers": "",
        "Venue": "",
        "Remarks": "",
        "2nd Interview": "",
        "Source File": filename,
        "Added On": datetime.now().strftime("%Y-%m-%d %H:%M")
    }

if uploaded_files and st.button("➕ Add shortlisted candidates to table", type="primary"):
    added = 0
    for f in uploaded_files:
        text = extract_text(f)
        if not text.strip():
            st.warning(f"Could not read text from {f.name}")
            continue
        # simple duplicate check by filename
        if any(c.get("Source File") == f.name for c in st.session_state.candidates):
            st.info(f"Already added: {f.name}")
            continue
        fields = extract_fields(text, f.name)
        fields["#"] = st.session_state.next_id
        st.session_state.next_id += 1
        st.session_state.candidates.append(fields)
        added += 1
    if added:
        st.success(f"Added {added} candidate(s). Review and edit the table below.")
    st.rerun()

# ==================== Editable Table ====================
st.subheader("2. Candidate Summary Table")

if st.session_state.candidates:
    df = pd.DataFrame(st.session_state.candidates)

    # Preferred column order matching original Excel
    col_order = [
        "#", "Name", "University", "Academic Level", "Major / Programme",
        "Contact Details", "Available Time / Notice", "Brief Working Experience",
        "Interview Status", "Interview Date", "Interview Time", "Interviewers",
        "Venue", "Remarks", "2nd Interview", "Source File", "Added On"
    ]
    col_order = [c for c in col_order if c in df.columns]
    df = df[col_order]

    edited = st.data_editor(
        df,
        use_container_width=True,
        num_rows="dynamic",
        hide_index=True,
        column_config={
            "Brief Working Experience": st.column_config.TextColumn(width="large"),
            "Remarks": st.column_config.TextColumn(width="large"),
            "University": st.column_config.TextColumn(width="medium"),
            "Contact Details": st.column_config.TextColumn(width="medium"),
            "Interview Status": st.column_config.SelectboxColumn(
                options=["Pending Screening", "Shortlisted", "Scheduled", "Interviewed", "Rejected", "Offer", "Withdrawn"]
            ),
            "2nd Interview": st.column_config.SelectboxColumn(
                options=["", "Pending", "Yes", "No"]
            ),
        },
        key="editor"
    )

    # Sync edits back
    st.session_state.candidates = edited.to_dict("records")

    # Download Excel
    def to_excel(df_in: pd.DataFrame) -> bytes:
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_in.to_excel(writer, index=False, sheet_name="Candidate Summary")
            wb = writer.book
            ws = writer.sheets["Candidate Summary"]

            # Header style
            header_fill = PatternFill("solid", fgColor="1F4E79")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # Column widths
            widths = {
                "A": 6, "B": 22, "C": 38, "D": 20, "E": 28,
                "F": 26, "G": 22, "H": 55, "I": 16, "J": 18,
                "K": 16, "L": 18, "M": 16, "N": 45, "O": 14,
                "P": 22, "Q": 18
            }
            for col, w in widths.items():
                if col in [get_column_letter(i) for i in range(1, ws.max_column + 1)]:
                    ws.column_dimensions[col].width = w

            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

            # Job info sheet
            info = wb.create_sheet("Job Requirements")
            info["A1"] = "Position Title"
            info["B1"] = st.session_state.job_title
            info["A2"] = "Desired Profile"
            info["B2"] = st.session_state.desired_profile
            info["A3"] = "Job Description"
            info["B3"] = st.session_state.job_description
            info.column_dimensions["A"].width = 22
            info.column_dimensions["B"].width = 90
            for r in info.iter_rows(min_row=1, max_row=3):
                for c in r:
                    c.alignment = Alignment(wrap_text=True, vertical="top")

        output.seek(0)
        return output.getvalue()

    excel_bytes = to_excel(edited)
    st.download_button(
        label="⬇️ Download Excel Summary",
        data=excel_bytes,
        file_name=f"{st.session_state.job_title.replace(' ', '_')}_Candidate_Summary_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("🗑️ Clear all candidates"):
            st.session_state.candidates = []
            st.session_state.next_id = 1
            st.rerun()
    with col2:
        st.caption(f"Total candidates: {len(st.session_state.candidates)}")

else:
    st.info("No candidates yet. Upload CVs above to start building the summary table.")

st.divider()
st.caption(
    "Workflow: 1) Set Job criteria in sidebar → 2) Upload CVs → 3) Edit table (status, timeslot, venue, remarks) → "
    "4) Download Excel to share with HR or keep records."
)
