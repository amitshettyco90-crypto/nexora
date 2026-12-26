import base64
import io
from pathlib import Path
import re
import zipfile
from collections import defaultdict
from datetime import datetime
from xml.sax.saxutils import escape

from docx import Document
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageOps
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
import streamlit as st

try:
    import pytesseract
except Exception:
    pytesseract = None

try:
    import pypdfium2 as pdfium
except Exception:
    pdfium = None

MODES = ("XLS", "DOC", "PDF")
BG_FILENAME = "4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg"
MONTHS = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
    "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}


def _norm_date(y: int, m: int, d: int):
    if y < 100:
        y += 2000
    try:
        dt = datetime(y, m, d)
        return dt if 2015 <= dt.year <= 2035 else None
    except ValueError:
        return None


def _parse_date(text: str):
    if not text:
        return None
    for m in re.finditer(r"\b(\d{1,2})\s+([A-Za-z]{3,9}),?\s+(20\d{2})\b", text):
        mo = MONTHS.get(m.group(2).lower())
        if mo:
            dt = _norm_date(int(m.group(3)), mo, int(m.group(1)))
            if dt:
                return dt
    for m in re.finditer(r"\b(20\d{2})[-_](\d{1,2})[-_](\d{1,2})\b", text):
        dt = _norm_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if dt:
            return dt
    for m in re.finditer(r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b", text):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        dt = _norm_date(y, mo, d) or _norm_date(y, d, mo)
        if dt:
            return dt
    return None


def _detect_upi_date(img: Image.Image, fallback: str):
    if pytesseract is not None:
        try:
            gray = ImageOps.grayscale(img)
            if max(gray.size) < 1200:
                gray = gray.resize(
                    (int(gray.width * 1.5), int(gray.height * 1.5)),
                    Image.Resampling.LANCZOS,
                )
            dt = _parse_date(pytesseract.image_to_string(gray, config="--psm 6"))
            if dt:
                return dt, "OCR"
        except Exception:
            pass
    dt = _parse_date(fallback)
    return (dt, "Filename") if dt else (None, "Unverified")


def _extract_images_and_notes(files):
    extracted, notes = [], []
    for f in files or []:
        name = getattr(f, "name", "upload")
        raw = f.getvalue()
        low = name.lower()
        if low.endswith((".png", ".jpg", ".jpeg", ".webp")):
            try:
                im = Image.open(io.BytesIO(raw))
                im.load()
                extracted.append((name, im.convert("RGB")))
            except Exception:
                notes.append(f"Could not read image: {name}")
        elif low.endswith(".pdf"):
            if pdfium is None:
                notes.append(f"PDF renderer unavailable for {name}")
                continue
            try:
                doc = pdfium.PdfDocument(raw)
                for i in range(len(doc)):
                    pil = doc[i].render(scale=1.5).to_pil().convert("RGB")
                    extracted.append((f"{name} [p{i + 1}]", pil))
            except Exception:
                notes.append(f"Could not render PDF: {name}")
        elif low.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for info in sorted(zf.infolist(), key=lambda x: x.filename.lower()):
                        if info.is_dir():
                            continue
                        inner = info.filename.split("/")[-1]
                        if inner.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
                            im = Image.open(io.BytesIO(zf.read(info.filename)))
                            im.load()
                            extracted.append((f"{name}/{inner}", im.convert("RGB")))
            except Exception:
                notes.append(f"Could not open ZIP: {name}")
        elif low.endswith((".txt", ".md", ".csv")):
            txt = raw.decode("utf-8", errors="replace").strip()
            if txt:
                notes.append(f"{name}: {txt[:500]}")
    return extracted, notes


def build_upi_xlsx(files, max_w: int = 180, max_h: int = 320):
    extracted, notes = _extract_images_and_notes(files)
    grouped = defaultdict(list)
    for label, img in extracted:
        dt, method = _detect_upi_date(img, label)
        grouped[dt].append((label, img, method))

    dated = sorted([k for k in grouped if k is not None])
    ordered = dated + ([None] if grouped.get(None) else [])
    max_cols = max([len(grouped[k]) for k in ordered], default=1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UPI Transactions"
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.cell(1, 1, "#").border = border
    b = ws.cell(1, 2, "Date")
    b.fill, b.font, b.border = hdr_fill, hdr_font, border
    b.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, max_cols + 1):
        cell = ws.cell(1, 2 + c, f"Screenshot {c}")
        cell.fill, cell.font, cell.border = hdr_fill, hdr_font, border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 16
    for c in range(3, 3 + max_cols):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = max(28, round(max_w / 6.8) + 4)

    embedded = 0
    row_h = round(max_h * 0.78) + 18
    for idx, key in enumerate(ordered):
        r = idx + 2
        ws.row_dimensions[r].height = row_h
        ws.cell(r, 1, idx + 1).border = border
        dc = ws.cell(r, 2, key.strftime("%d/%m/%Y") if key else "Unverified")
        dc.font, dc.border = Font(name="Calibri", size=11, bold=True), border
        dc.alignment = Alignment(horizontal="center", vertical="center")
        for s_i, (_, pil_img, _) in enumerate(grouped[key]):
            col = 3 + s_i
            ws.cell(r, col).border = border
            thumb = pil_img.copy()
            thumb.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            thumb.save(buf, format="PNG", optimize=True)
            xl_img = XLImage(io.BytesIO(buf.getvalue()))
            xl_img.width, xl_img.height = thumb.width, thumb.height
            ws.add_image(xl_img, f"{openpyxl.utils.get_column_letter(col)}{r}")
            embedded += 1

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), {
        "total": len(extracted),
        "embedded": embedded,
        "dates": len(dated),
        "unverified": len(grouped.get(None, [])),
        "notes": notes,
    }


def build_doc_bytes(prompt: str, files) -> bytes:
    _, notes = _extract_images_and_notes(files)
    doc = Document()
    doc.add_heading("NEXORA Project Brief", level=0)
    doc.add_paragraph(prompt.strip() or "Mobile DOC export")
    for n in notes:
        doc.add_paragraph(n)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_pdf_bytes(prompt: str, files) -> bytes:
    _, notes = _extract_images_and_notes(files)
    buf = io.BytesIO()
    pdf = SimpleDocTemplate(
        buf, pagesize=A4, leftMargin=44, rightMargin=44, topMargin=44, bottomMargin=44
    )
    styles = getSampleStyleSheet()
    story = [
        Paragraph("NEXORA Mobile Brief", styles["Title"]),
        Spacer(1, 12),
        Paragraph(escape(prompt.strip() or "Mobile PDF export"), styles["BodyText"]),
        Spacer(1, 10),
    ]
    for n in notes:
        story.append(Paragraph(escape(n), styles["BodyText"]))
        story.append(Spacer(1, 6))
    pdf.build(story)
    return buf.getvalue()


def talkative_tick(mode: str, prompt: str, files_count: int, info: dict | None = None) -> str:
    if mode == "XLS" and info:
        unv = info["unverified"]
        tail = f" {unv} went to Unverified." if unv else " Every date matched."
        return f"Done — packed {info['embedded']} screenshots across {info['dates']} dates.{tail}"
    if mode == "PDF":
        return f"Built PDF brief for “{prompt[:48]}” ({files_count} attachment{'s' if files_count != 1 else ''})."
    return f"Built DOC draft for “{prompt[:48]}” ({files_count} attachment{'s' if files_count != 1 else ''})."


def _bg_css(filename: str = BG_FILENAME) -> str:
    path = Path(__file__).resolve().parent / filename
    if not path.exists():
        return ""
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"""
    <style>
    .stApp {{
        background:
            linear-gradient(180deg, rgba(9, 13, 22, 0.78) 0%, rgba(9, 13, 22, 0.90) 100%),
            url("data:image/jpeg;base64,{b64}") center / cover no-repeat scroll !important;
    }}
    </style>
    """


st.set_page_config(
    page_title="NEXORA",
    page_icon="✦",
    layout="centered",
    initial_sidebar_state="collapsed",
)

if "mobile_mode" not in st.session_state:
    st.session_state["mobile_mode"] = "XLS"
if "mobile_chats" not in st.session_state:
    st.session_state["mobile_chats"] = {m: [] for m in MODES}
if "attach_open" not in st.session_state:
    st.session_state["attach_open"] = False
if "settings_notice" not in st.session_state:
    st.session_state["settings_notice"] = False

mode = st.session_state["mobile_mode"]
messages = st.session_state["mobile_chats"][mode]

st.markdown(_bg_css(), unsafe_allow_html=True)

st.markdown(
    """
    <style>
    .block-container {
        max-width: 460px !important;
        padding: 0.7rem 0.9rem 5.5rem 0.9rem !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
    }
    .nex-hdr {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding: 0.35rem 0.1rem 0.75rem 0.1rem;
        border-bottom: 1px solid rgba(255, 255, 255, 0.12);
        margin-bottom: 0.65rem;
    }
    .nex-brand {
        display: flex;
        align-items: center;
        gap: 0.55rem;
        font-weight: 700;
        letter-spacing: 0.18em;
        color: #F8FAFC;
        font-size: 1.05rem;
    }
    .nex-pill {
        letter-spacing: 0.06em;
        font-size: 0.72rem;
        padding: 0.18rem 0.6rem;
        border-radius: 999px;
        background: #A8C7FA;
        color: #0B1120;
        font-weight: 700;
    }
    .nex-bubble-u {
        background: #1D4ED8;
        color: #FFFFFF;
        border-radius: 16px;
        padding: 0.7rem 0.9rem;
        margin: 0.45rem 0;
        font-size: 0.96rem;
    }
    .nex-bubble-b {
        background: #161B26;
        border: 1px solid rgba(255, 255, 255, 0.16);
        color: #F8FAFC;
        border-radius: 16px;
        padding: 0.75rem 0.9rem;
        margin: 0.45rem 0;
    }
    .nex-tick {
        font-size: 0.85rem;
        color: #CBD5E1;
        margin-bottom: 0.3rem;
    }
    /* High-contrast buttons & chat input */
    .stButton > button, .stDownloadButton > button {
        background: #1E2433 !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.22) !important;
        border-radius: 12px !important;
        font-weight: 600 !important;
    }
    div[data-testid="stChatInput"] {
        background: #181C26 !important;
        border: 1px solid rgba(255, 255, 255, 0.24) !important;
        border-radius: 24px !important;
    }
    div[data-testid="stChatInput"] textarea {
        color: #F8FAFC !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### NEXORA")
    choice = st.radio("Chat thread", MODES, index=MODES.index(mode))
    if choice != mode:
        st.session_state["mobile_mode"] = choice
        st.rerun()
    st.divider()
    if st.button("Clear current chat", use_container_width=True):
        st.session_state["mobile_chats"][mode] = []
        st.rerun()
    if st.button("Settings", use_container_width=True):
        st.session_state["settings_notice"] = not st.session_state["settings_notice"]
    if st.session_state["settings_notice"]:
        st.caption("Settings placeholder — nothing wired yet.")

# Single-row header (no Streamlit columns wrapping)
st.markdown(
    f'<div class="nex-hdr">'
    f'<div class="nex-brand"><span>NEXORA</span><span class="nex-pill">{mode}</span></div>'
    f'<span style="color:#CBD5E1;font-size:0.8rem;">Sidebar ☰</span>'
    f'</div>',
    unsafe_allow_html=True,
)

if st.session_state["settings_notice"]:
    st.info("Settings placeholder — nothing wired yet.")

if not messages:
    st.markdown(
        f'<div class="nex-bubble-b"><div class="nex-tick">{escape(mode)} mode ready</div>'
        f'Attach files below if needed, then type your prompt in the bottom bar.</div>',
        unsafe_allow_html=True,
    )
else:
    for i, m in enumerate(messages):
        if m["role"] == "user":
            st.markdown(f'<div class="nex-bubble-u">{escape(m["text"])}</div>', unsafe_allow_html=True)
        else:
            st.markdown(
                f'<div class="nex-bubble-b"><div class="nex-tick">{escape(m["tick"])}</div>'
                f'<strong>{escape(m["filename"])}</strong></div>',
                unsafe_allow_html=True,
            )
            if m.get("bytes"):
                st.download_button(
                    f"Download {m['filename']}",
                    data=m["bytes"],
                    file_name=m["filename"],
                    mime=m["mime"],
                    key=f"dl_{mode}_{i}",
                    use_container_width=True,
                )

# Compact attach toggle (keeps the screen clean until tapped)
if st.button("+ Attach files" if not st.session_state["attach_open"] else "Hide attachments", use_container_width=True):
    st.session_state["attach_open"] = not st.session_state["attach_open"]
    st.rerun()

uploaded_files = None
if st.session_state["attach_open"]:
    uploaded_files = st.file_uploader(
        "Attach files",
        type=["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"],
        accept_multiple_files=True,
        key=f"uploader_{mode}",
    )

prompt = st.chat_input(f"Ask NEXORA ({mode})...")

if prompt is not None:
    text = prompt.strip() or f"{mode} request"
    files = uploaded_files or []
    files_count = len(files)
    st.session_state["mobile_chats"][mode].append({"role": "user", "text": text})

    if mode == "XLS":
        xlsx_bytes, info = build_upi_xlsx(files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("XLS", text, files_count, info),
            "filename": "upi_transactions.xlsx",
            "bytes": xlsx_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
    elif mode == "DOC":
        doc_bytes = build_doc_bytes(text, files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("DOC", text, files_count),
            "filename": "nexora_brief.docx",
            "bytes": doc_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        })
    else:
        pdf_bytes = build_pdf_bytes(text, files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("PDF", text, files_count),
            "filename": "nexora_brief.pdf",
            "bytes": pdf_bytes,
            "mime": "application/pdf",
        })

    st.rerun()
