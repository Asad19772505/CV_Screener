import io
import os
import re
import sys
import math
import tempfile
from datetime import datetime
from typing import List, Dict, Any

import pandas as pd
import streamlit as st

# -------- Optional PDF + OCR stack --------
# text-based PDFs: pdfplumber
# scanned PDFs: pdf2image + pytesseract (requires system Tesseract + Poppler)
try:
    import pdfplumber
    PDFPLUMBER_OK = True
except Exception:
    PDFPLUMBER_OK = False

try:
    from pdf2image import convert_from_bytes
    import pytesseract
    OCR_OK = True
except Exception:
    OCR_OK = False

# DOCX text extraction
try:
    import docx2txt
    DOCX_OK = True
except Exception:
    DOCX_OK = False

# PDF export (pure-Python)
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet


# ---------------------------
# Streamlit page config
# ---------------------------
st.set_page_config(
    page_title="CV Screening App",
    layout="wide",
    page_icon="🧾"
)

st.title("🧾 CV Screening App")
st.caption("Upload PDF/Word CVs → Extract Name, DOB, Qualification, Experience, Address, Emails, Employment History → Download table (Excel/PDF).")

with st.expander("ℹ️ How it works / Tips", expanded=False):
    st.markdown(
        """
- **PDFs**: Text-based PDFs are parsed directly; scanned PDFs can be OCR'ed (enable in sidebar).
- **Word**: Upload **.docx** (legacy `.doc` not supported).  
- **Heuristics**: Field extraction uses regex + rules. For messy CVs, results may need light cleanup.
- **Arabic/English OCR**: If you install Tesseract with language packs, you can set OCR languages in the sidebar (e.g., `eng+ara`).
- **System deps for OCR**: Tesseract & Poppler must be installed on the host for OCR to work.
        """
    )


# ---------------------------
# Sidebar options
# ---------------------------
st.sidebar.header("Settings")
enable_ocr = st.sidebar.checkbox("Enable OCR fallback for scanned PDFs", value=False)
ocr_langs = st.sidebar.text_input("Tesseract OCR languages", value="eng", help="Example: eng+ara")
min_text_len_for_ocr = st.sidebar.slider("OCR if extracted text shorter than (chars)", 50, 2000, 300, 50)
max_employers = st.sidebar.slider("Max employers to capture", 1, 15, 8, 1)


# ---------------------------
# Helpers: text extraction
# ---------------------------
def read_pdf_text(file_bytes: bytes) -> str:
    text = ""
    if PDFPLUMBER_OK:
        try:
            with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
                for page in pdf.pages:
                    t = page.extract_text() or ""
                    text += t + "\n"
        except Exception:
            pass
    return text.strip()


def ocr_pdf_bytes(file_bytes: bytes, languages: str = "eng") -> str:
    """OCR a scanned PDF using pdf2image + pytesseract."""
    if not OCR_OK:
        return ""
    try:
        images = convert_from_bytes(file_bytes, dpi=300)
    except Exception:
        return ""
    text_chunks = []
    for img in images:
        try:
            text_chunks.append(pytesseract.image_to_string(img, lang=languages))
        except Exception:
            text_chunks.append("")
    return "\n".join(text_chunks).strip()


def extract_text_from_pdf(file_bytes: bytes) -> str:
    # 1) try text-based extraction
    text = read_pdf_text(file_bytes)
    # 2) optionally fallback to OCR if tiny or empty
    if enable_ocr and (not text or len(text) < min_text_len_for_ocr):
        ocr_text = ocr_pdf_bytes(file_bytes, languages=ocr_langs)
        if ocr_text and len(ocr_text) > len(text):
            return ocr_text
    return text


def extract_text_from_docx(uploaded_file) -> str:
    if not DOCX_OK:
        return ""
    # docx2txt expects a file path. Write to a temp file.
    data = uploaded_file.read()
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp.write(data)
        tmp_path = tmp.name
    try:
        text = docx2txt.process(tmp_path) or ""
        return text.strip()
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass


# ---------------------------
# Helpers: field extraction (regex + rules)
# ---------------------------
SECTION_HEADERS = {
    "resume", "curriculum vitae", "cv", "profile", "summary", "professional summary",
    "career objective", "contact", "contacts", "skills", "education", "experience",
    "work experience", "employment", "projects", "certifications", "languages", "hobbies"
}

QUALI_KEYWORDS = [
    # degrees / certifications (expand as needed)
    "mba", "bba", "b.com", "m.com",
    "bsc", "msc", "bs", "ms",
    "be", "me", "btech", "mtech",
    "phd", "diploma", "associate",
    "cfa", "cma", "cpa", "acca", "ca", "pmp",
    "engineering", "accounting", "finance", "economics", "computer science", "information systems",
    "marketing", "human resources", "management", "statistics", "mathematics"
]

MONTHS = ("jan", "feb", "mar", "apr", "may", "jun",
          "jul", "aug", "sep", "oct", "nov", "dec")

EMAIL_REGEX = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
DOB_LABEL_REGEX = re.compile(r"(date\s*of\s*birth|dob|birth\s*date)", re.IGNORECASE)
DATE_REGEXES = [
    # e.g., 12/03/1990, 12-03-1990, 1990-03-12
    re.compile(r"\b(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})\b"),
    re.compile(r"\b(\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})\b"),
    # e.g., 12 Mar 1990 / March 12, 1990
    re.compile(rf"\b(\d{{1,2}}\s+(?:{'|'.join(MONTHS)})[a-z]*\s+\d{{2,4}})\b", re.IGNORECASE),
    re.compile(rf"\b((?:{'|'.join(MONTHS)})[a-z]*\s+\d{{1,2}},?\s+\d{{2,4}})\b", re.IGNORECASE),
]

RANGE_REGEXES = [
    # 2018-2021 / 2018–2021 / 2018 — 2021
    re.compile(r"\b(19|20)\d{2}\s*[–\-—]\s*(19|20)\d{2}\b"),
    # Jan 2016 - Mar 2020
    re.compile(rf"\b(?:{'|'.join(MONTHS)})[a-z]*\s+(19|20)\d{{2}}\s*[–\-—]\s*(?:{'|'.join(MONTHS)})[a-z]*\s+(19|20)\d{{2}}\b", re.IGNORECASE),
]

YEARS_OF_EXP_REGEX = re.compile(r"\b(\d{1,2}\+?)\s*(?:years|yrs|year)\b", re.IGNORECASE)


def clean_lines(text: str) -> List[str]:
    lines = [ln.strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return lines


def likely_name_from_block(text: str) -> str:
    """Heuristic: use first few lines, ignore obvious headers; pick a 2–5 word title-cased line."""
    lines = clean_lines(text)
    top = lines[:12]
    # look for explicit "Name:" label first
    for ln in top:
        if ln.lower().startswith("name"):
            val = ln.split(":", 1)[-1].strip()
            if 2 <= len(val.split()) <= 5:
                return val

    def is_name_candidate(ln: str) -> bool:
        s = re.sub(r"[^A-Za-z\s\-']", " ", ln).strip()
        if not s or s.lower() in SECTION_HEADERS:
            return False
        parts = s.split()
        if not (2 <= len(parts) <= 5):
            return False
        # must be mostly titlecased words
        tc = sum(1 for w in parts if w[:1].isupper())
        return tc / len(parts) >= 0.6

    for ln in top:
        if is_name_candidate(ln):
            return re.sub(r"\s+", " ", ln).strip()
    return ""


def extract_emails(text: str) -> List[str]:
    return sorted(set(re.findall(EMAIL_REGEX, text)))


def extract_dob(text: str) -> str:
    # Prefer dates near DOB labels
    lowered = text.lower()
    for m in re.finditer(DOB_LABEL_REGEX, lowered):
        start = max(0, m.start() - 80)
        end = min(len(text), m.end() + 80)
        window = text[start:end]
        for rx in DATE_REGEXES:
            m2 = rx.search(window)
            if m2:
                return m2.group(1)

    # Else, return the earliest plausible date in the doc (very heuristic)
    candidates = []
    for rx in DATE_REGEXES:
        candidates += [m.group(1) for m in rx.finditer(text)]
    if not candidates:
        return ""
    # pick the oldest-looking (sort by year ascending)
    def year_from_date(s: str) -> int:
        y = re.findall(r"(19|20)\d{2}", s)
        return int(y[0]) if y else 9999
    candidates.sort(key=year_from_date)
    return candidates[0] if candidates else ""


def extract_address(text: str) -> str:
    # Look for "Address:" blocks or lines with PO Box / city-like tokens
    lines = clean_lines(text)
    for i, ln in enumerate(lines):
        if ln.lower().startswith("address"):
            after = ln.split(":", 1)[-1].strip()
            if after:
                return after
            # else take next line if present
            if i + 1 < len(lines):
                return lines[i + 1]
    # Generic heuristic: line containing common address tokens
    ADDRESS_TOKENS = ["street", "st.", "road", "rd.", "avenue", "ave", "city", "state", "district",
                      "riyadh", "jeddah", "ksa", "saudi", "po box", "p.o", "zip", "postal"]
    for ln in lines:
        low = ln.lower()
        if any(tok in low for tok in ADDRESS_TOKENS) and len(ln) > 10:
            return ln
    return ""


def extract_qualifications(text: str) -> str:
    low = text.lower()
    quals = []
    for kw in QUALI_KEYWORDS:
        if re.search(rf"\b{re.escape(kw)}\b", low):
            quals.append(kw.upper())
    # Also capture “Bachelor of …”, “Master of …”
    degs = re.findall(r"(Bachelor|Master|Masters|Bachelors|PhD|Diploma)\s+of\s+[A-Za-z &\-]+", text, re.IGNORECASE)
    quals += [d.title() for d in degs]
    quals = sorted(set(quals))
    return ", ".join(quals)


def extract_years_of_experience(text: str) -> str:
    # 1) Explicit mentions
    exps = [m.group(1) for m in YEARS_OF_EXP_REGEX.finditer(text)]
    if exps:
        # keep the max (e.g., "10+ years")
        return max(exps, key=lambda s: int(re.findall(r"\d+", s)[0]))

    # 2) Infer from date ranges (very rough)
    years = []
    current_year = datetime.now().year
    for rx in RANGE_REGEXES:
        for m in rx.finditer(text):
            ys = re.findall(r"(19|20)\d{2}", m.group(0))
            if len(ys) >= 2:
                a, b = int(ys[0][:4] + ys[0][2:]) if len(ys[0]) == 2 else int(ys[0]), int(ys[1])
                a = int(ys[0])
                b = int(ys[1])
                if 1900 <= a <= 2100 and 1900 <= b <= 2100 and b >= a:
                    years.append(b - a + 1)
    if years:
        est = sum(years)  # naive sum of stints
        return f"{est} years"
    # 3) Last resort: earliest year to latest year seen
    ys_all = [int(y) for y in re.findall(r"\b(19|20)\d{2}\b", text)]
    if ys_all:
        return f"{max(ys_all) - min(ys_all) + 1} years"
    return ""


def extract_employment_history(text: str, max_items: int = 8) -> List[str]:
    """Heuristic: scan 'Experience' section lines; collect title-case lines around date ranges and after 'Company:'."""
    lines = clean_lines(text)
    # narrow to experience section if present
    try:
        start_idx = next(i for i, ln in enumerate(lines) if "experience" in ln.lower() or "employment" in ln.lower())
        section = lines[start_idx:start_idx + 120]  # take a window
    except StopIteration:
        section = lines[:200]

    # company label lines
    companies = []
    for ln in section:
        if ln.lower().startswith(("company", "employer", "organization")) and ":" in ln:
            comp = ln.split(":", 1)[-1].strip()
            if 2 <= len(comp) <= 80:
                companies.append(comp)

    # lines near date ranges
    for i, ln in enumerate(section):
        if any(rx.search(ln) for rx in RANGE_REGEXES):
            # take this line and previous line as candidates
            candidates = []
            candidates.append(ln)
            if i > 0:
                candidates.append(section[i - 1])
            for c in candidates:
                # keep title-like strings (few words, many TitleCase tokens)
                s = re.sub(r"[^A-Za-z0-9&\-\s\.]", " ", c).strip()
                parts = s.split()
                if 1 < len(parts) <= 8:
                    tc = sum(1 for w in parts if w[:1].isupper())
                    if tc / max(1, len(parts)) > 0.5 and len(s) > 3:
                        companies.append(s)

    # de-dup with order preserved
    seen = set()
    uniq = []
    for c in companies:
        k = c.lower()
        if k not in seen:
            seen.add(k)
            uniq.append(c)
        if len(uniq) >= max_items:
            break
    return uniq


def extract_fields(text: str, max_employers: int = 8) -> Dict[str, Any]:
    return {
        "Name": likely_name_from_block(text),
        "Date of Birth": extract_dob(text),
        "Qualification": extract_qualifications(text),
        "Experience": extract_years_of_experience(text),
        "Address": extract_address(text),
        "Email IDs": "; ".join(extract_emails(text)),
        "Employment History": " | ".join(extract_employment_history(text, max_items=max_employers)),
    }


# ---------------------------
# Export helpers
# ---------------------------
def dataframe_to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="CV Extract")
        ws = writer.sheets["CV Extract"]
        # basic autofit
        for col_cells in ws.columns:
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = min(max(12, max_len + 2), 60)
    buf.seek(0)
    return buf.getvalue()


def dataframe_to_pdf_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    # Landscape A4 feels right for many columns
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=20, rightMargin=20, topMargin=20, bottomMargin=20)
    styles = getSampleStyleSheet()

    data = [list(df.columns)] + df.astype(str).values.tolist()
    # Limit cell length to keep PDF tidy
    max_cell_chars = 120
    data = [[(c[:max_cell_chars] + "…") if isinstance(c, str) and len(c) > max_cell_chars else c for c in row] for row in data]

    tbl = Table(data, repeatRows=1)
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F0F0F0")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FAFAFA")]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))

    elements = [Paragraph("CV Screening — Extracted Table", styles["Title"]), Spacer(1, 8), tbl]
    doc.build(elements)
    buf.seek(0)
    return buf.getvalue()


# ---------------------------
# App main
# ---------------------------
uploaded = st.file_uploader(
    "Upload CV files (.pdf, .docx). You can select multiple.",
    type=["pdf", "docx"],
    accept_multiple_files=True
)

if uploaded:
    rows = []
    progress = st.progress(0.0, text="Processing…")
    for i, uf in enumerate(uploaded, start=1):
        try:
            file_bytes = uf.read()
            ext = os.path.splitext(uf.name)[1].lower()

            if ext == ".pdf":
                text = extract_text_from_pdf(file_bytes)
            elif ext == ".docx":
                text = extract_text_from_docx(uf)
            else:
                text = ""

            fields = extract_fields(text or "", max_employers=max_employers)
            fields["Source File"] = uf.name
            rows.append(fields)
        except Exception as e:
            rows.append({
                "Name": "",
                "Date of Birth": "",
                "Qualification": "",
                "Experience": "",
                "Address": "",
                "Email IDs": "",
                "Employment History": "",
                "Source File": f"{uf.name} (ERROR: {e})"
            })
        progress.progress(i / len(uploaded), text=f"Processed {i}/{len(uploaded)}")

    df = pd.DataFrame(rows, columns=[
        "Source File", "Name", "Date of Birth", "Qualification", "Experience",
        "Address", "Email IDs", "Employment History"
    ])

    st.subheader("Extracted Table")
    st.dataframe(df, use_container_width=True)

    col1, col2 = st.columns(2)
    with col1:
        xlsx = dataframe_to_excel_bytes(df)
        st.download_button(
            "⬇️ Download Excel",
            data=xlsx,
            file_name="cv_extract.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    with col2:
        pdf_bytes = dataframe_to_pdf_bytes(df)
        st.download_button(
            "⬇️ Download PDF",
            data=pdf_bytes,
            file_name="cv_extract.pdf",
            mime="application/pdf",
            use_container_width=True
        )

else:
    st.info("Upload one or more `.pdf` or `.docx` CV files to begin.")
