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
import streamlit.components.v1 as components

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
            linear-gradient(180deg, rgba(6, 11, 22, 0.72) 0%, rgba(6, 11, 22, 0.88) 100%),
            url("data:image/jpeg;base64,{b64}") center / cover no-repeat scroll !important;
    }}
    </style>
    """


def inject_mobile_composer_js():
    components.html(
        """
        <script>
        (function() {
            const doc = window.parent ? window.parent.document : document;
            const MIN_H = 44, MAX_H = 132;

            function resize(ta) {
                ta.style.height = MIN_H + "px";
                const h = Math.min(MAX_H, Math.max(MIN_H, ta.scrollHeight));
                ta.style.height = h + "px";
                ta.style.overflowY = ta.scrollHeight > MAX_H ? "auto" : "hidden";
            }

            function bind() {
                const form = doc.querySelector('div[data-testid="stForm"]');
                if (!form) return;
                const ta = form.querySelector('textarea');
                if (ta && !ta.dataset.mBound) {
                    ta.dataset.mBound = "1";
                    resize(ta);
                    ta.addEventListener("input", () => resize(ta));
                }
            }

            window.parent.__nexoraPickFiles = function() {
                const input = doc.querySelector('div[data-testid="stFileUploader"] input[type="file"]');
                if (input) input.click();
            };

            bind();
            new MutationObserver(bind).observe(doc.body, { childList: true, subtree: true });
        })();
        </script>
        """,
        height=0,
    )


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
if "plus_open" not in st.session_state:
    st.session_state["plus_open"] = False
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
        padding: 0.65rem 0.85rem 9.5rem 0.85rem !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
    }
    .nex-m-top {
        display: flex;
        align-items: center;
        justify-content: center;
        gap: 0.5rem;
    }
    .nex-m-title {
        font-size: 1.05rem;
        font-weight: 700;
        letter-spacing: 0.18em;
        color: #F8FAFC;
    }
    .nex-m-pill {
        font-size: 0.72rem;
        padding: 0.18rem 0.55rem;
        border-radius: 999px;
        background: rgba(56, 189, 248, 0.16);
        border: 1px solid rgba(56, 189, 248, 0.45);
        color: #BAE6FD;
    }
    .nex-m-msg-u {
        background: rgba(30, 58, 138, 0.55);
        border: 1px solid rgba(147, 197, 253, 0.28);
        border-radius: 18px;
        padding: 0.72rem 0.9rem;
        margin: 0.5rem 0;
        color: #F8FAFC;
    }
    .nex-m-msg-b {
        background: rgba(15, 23, 42, 0.84);
        border: 1px solid rgba(148, 163, 184, 0.24);
        border-radius: 18px;
        padding: 0.72rem 0.9rem;
        margin: 0.5rem 0;
        color: #F8FAFC;
    }
    .nex-m-tick {
        font-size: 0.82rem;
        color: #CBD5E1;
        margin-bottom: 0.35rem;
    }
    div[data-testid="stFileUploader"] {
        position: fixed;
        left: -9999px;
        width: 1px;
        height: 1px;
        overflow: hidden;
    }

    /* Keep top bar & plus menu horizontal on narrow mobile screens */
    @media (max-width: 640px) {
        .nex-top-wrap [data-testid="stHorizontalBlock"],
        .nex-plus-wrap [data-testid="stHorizontalBlock"] {
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            align-items: center !important;
            gap: 0.4rem !important;
        }
        .nex-top-wrap [data-testid="column"]:nth-child(1),
        .nex-top-wrap [data-testid="column"]:nth-child(3) {
            flex: 0 0 44px !important;
            width: 44px !important;
            min-width: 44px !important;
        }
        .nex-top-wrap [data-testid="column"]:nth-child(2) {
            flex: 1 1 auto !important;
            min-width: 0 !important;
        }
        .nex-plus-wrap [data-testid="column"] {
            flex: 1 1 50% !important;
            min-width: 0 !important;
        }
    }

    /* Gemini-style bottom composer card */
    div[data-testid="stForm"] {
        position: fixed !important;
        left: 50% !important;
        transform: translateX(-50%) !important;
        bottom: 0.7rem !important;
        width: min(444px, calc(100vw - 1.1rem)) !important;
        z-index: 999 !important;
        border: 1px solid rgba(148, 163, 184, 0.32) !important;
        border-radius: 26px !important;
        padding: 0.45rem 0.6rem 0.4rem 0.6rem !important;
        background: rgba(24, 27, 34, 0.96) !important;
        box-shadow: 0 12px 32px rgba(0, 0, 0, 0.55) !important;
    }
    div[data-testid="stForm"] [data-testid="InputInstructions"] {
        display: none !important;
    }
    div[data-testid="stForm"] [data-testid="stVerticalBlock"] {
        gap: 0.25rem !important;
    }
    div[data-testid="stForm"] textarea {
        resize: none !important;
        border: none !important;
        background: transparent !important;
        box-shadow: none !important;
        color: #F8FAFC !important;
        font-size: 1rem !important;
        padding: 0.25rem 0.35rem !important;
    }
    div[data-testid="stForm"] [data-testid="stHorizontalBlock"] {
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        justify-content: space-between !important;
    }
    div[data-testid="stForm"] [data-testid="column"]:nth-child(1) {
        flex: 0 0 42px !important;
        width: 42px !important;
        min-width: 42px !important;
    }
    div[data-testid="stForm"] [data-testid="column"]:nth-child(2) {
        flex: 0 0 44px !important;
        width: 44px !important;
        min-width: 44px !important;
        margin-left: auto !important;
    }
    div[data-testid="stForm"] button {
        border-radius: 999px !important;
        height: 40px !important;
        width: 40px !important;
        padding: 0 !important;
        font-size: 1.2rem !important;
        line-height: 1 !important;
    }
    div[data-testid="stForm"] [data-testid="column"]:nth-child(2) button {
        background: #A8C7FA !important;
        color: #0B1120 !important;
        border: none !important;
        font-weight: 700 !important;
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
        st.session_state["plus_open"] = False
        st.rerun()

    st.divider()
    if st.button("Settings", use_container_width=True):
        st.session_state["settings_notice"] = not st.session_state["settings_notice"]
    if st.session_state["settings_notice"]:
        st.caption("Settings placeholder — no actions wired yet.")

st.markdown('<div class="nex-top-wrap">', unsafe_allow_html=True)
c_menu, c_title, c_set = st.columns([1.2, 7.6, 1.2], vertical_alignment="center")
with c_menu:
    if st.button("☰", key="m_sidebar_btn", help="Switch chat"):
        st.info("Tap the top-left sidebar arrow to switch XLS, DOC, or PDF.")
with c_title:
    st.markdown(
        f'<div class="nex-m-top"><span class="nex-m-title">NEXORA</span><span class="nex-m-pill">{mode}</span></div>',
        unsafe_allow_html=True,
    )
with c_set:
    if st.button("⚙", key="m_settings_btn", help="Settings"):
        st.session_state["settings_notice"] = not st.session_state["settings_notice"]
st.markdown("</div>", unsafe_allow_html=True)

if st.session_state["settings_notice"]:
    st.caption("Settings placeholder — nothing wired here yet.")

if not messages:
    st.caption(f"{mode} chat ready. Tap + to attach files or clear.")
else:
    for i, m in enumerate(messages):
        if m["role"] == "user":
            st.markdown(f'<div class="nex-m-msg-u">{escape(m["text"])}</div>', unsafe_allow_html=True)
        else:
            st.markdown(
                f'<div class="nex-m-msg-b"><div class="nex-m-tick">{escape(m["tick"])}</div>'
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

uploaded_files = st.file_uploader(
    "Attach files",
    type=["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"],
    accept_multiple_files=True,
    label_visibility="collapsed",
)

inject_mobile_composer_js()

if st.session_state["plus_open"]:
    st.markdown('<div class="nex-plus-wrap">', unsafe_allow_html=True)
    m1, m2 = st.columns(2)
    with m1:
        components.html(
            """
            <button onclick="window.parent.__nexoraPickFiles && window.parent.__nexoraPickFiles()"
                style="width:100%;padding:9px 10px;border-radius:14px;border:1px solid rgba(148,163,184,0.35);
                       background:#181b22;color:#f8fafc;font-size:13px;cursor:pointer;">
                Attach files
            </button>
            """,
            height=44,
        )
    with m2:
        if st.button("Clear chat", key="m_clear_chat", use_container_width=True):
            st.session_state["mobile_chats"][mode] = []
            st.session_state["plus_open"] = False
            st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

with st.form("mobile_composer", clear_on_submit=True):
    prompt = st.text_area(
        "Prompt",
        placeholder=f"Ask NEXORA ({mode})...",
        height=44,
        label_visibility="collapsed",
    )
    col_plus, col_send = st.columns(2, vertical_alignment="center")
    with col_plus:
        plus_clicked = st.form_submit_button("+")
    with col_send:
        send_clicked = st.form_submit_button("↑")

if plus_clicked and not (prompt or "").strip():
    st.session_state["plus_open"] = not st.session_state["plus_open"]
    st.rerun()

if send_clicked:
    text = (prompt or "").strip() or f"{mode} request"
    files_count = len(uploaded_files or [])
    st.session_state["mobile_chats"][mode].append({"role": "user", "text": text})

    if mode == "XLS":
        xlsx_bytes, info = build_upi_xlsx(uploaded_files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("XLS", text, files_count, info),
            "filename": "upi_transactions.xlsx",
            "bytes": xlsx_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
    elif mode == "DOC":
        doc_bytes = build_doc_bytes(text, uploaded_files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("DOC", text, files_count),
            "filename": "nexora_brief.docx",
            "bytes": doc_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        })
    else:
        pdf_bytes = build_pdf_bytes(text, uploaded_files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("PDF", text, files_count),
            "filename": "nexora_brief.pdf",
            "bytes": pdf_bytes,
            "mime": "application/pdf",
        })

    st.session_state["plus_open"] = False
    st.rerun()
