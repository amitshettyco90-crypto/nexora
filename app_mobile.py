import base64
import html
import io
import json
from pathlib import Path
import re
import urllib.parse
import urllib.request
import zipfile
from collections import defaultdict
from datetime import datetime
from xml.sax.saxutils import escape

from docx import Document
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
import streamlit as st

try:
    import pytesseract
except Exception:
    pytesseract = None

try:
    import pypdfium2 as pdfium
except Exception:
    pdfium = None

try:
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
except Exception:
    plt = None

MODES = ("XLS", "DOC", "PDF")
BG_FILENAME = "4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg"
MONTHS = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
    "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}

_SEARCH_CACHE: dict[str, list[dict[str, str]]] = {}

_ECON_SECTIONS = [
    ("Executive Overview & Structural Shift", [
        "Macroeconomic assessments track how output mix, productivity, and institutions evolve over time.",
        "Pairing headline indicators with structural constraints prevents over-reading short-term swings.",
    ]),
    ("Output, Growth Drivers & Sector Mix", [
        "Household consumption, public capital expenditure, and traded services each carry distinct multipliers.",
        "Comparing nominal and real series clarifies price effects versus volume expansion.",
    ]),
    ("Monetary Policy, Inflation & Credit", [
        "Central bank policy rates, liquidity operations, and credit transmission shape borrowing costs.",
        "Separating food/fuel volatility from core inflation helps evaluate persistence.",
    ]),
    ("Fiscal Policy, Taxation & Debt", [
        "Tax buoyancy, expenditure quality, and deficit financing define medium-term fiscal space.",
        "Capital outlays build future capacity, whereas rigid commitments constrain adjustment.",
    ]),
    ("Trade, Tariffs & External Balance", [
        "Merchandise balances, services exports, remittances, and capital flows jointly govern FX pressure.",
        "Tariff shifts and supply-chain rerouting alter sourcing costs across manufacturing tiers.",
    ]),
    ("Infrastructure, Logistics & Productivity", [
        "Transport corridors, power reliability, and digital rails lower transaction friction.",
        "Execution speed and maintenance funding determine whether assets deliver sustained returns.",
    ]),
]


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


def _clean_text(s: str) -> str:
    txt = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    return re.sub(r"\s+", " ", txt).strip()


def _fetch_json(url: str, timeout: float = 4.0):
    req = urllib.request.Request(url, headers={"User-Agent": "NEXORA/1.0 (mobile-brief)"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _fetch_topic_extracts(topic: str, limit: int = 4) -> list[dict[str, str]]:
    key = f"v2::{topic.strip().lower()}::{limit}"
    if key in _SEARCH_CACHE:
        return _SEARCH_CACHE[key]

    hits: list[dict[str, str]] = []
    q = urllib.parse.quote(topic.strip())
    try:
        data = _fetch_json(
            f"https://en.wikipedia.org/w/api.php?action=query&list=search&srsearch={q}&format=json&srlimit={limit}"
        )
        for item in data.get("query", {}).get("search", [])[:limit]:
            title = _clean_text(item.get("title", ""))
            snippet = _clean_text(item.get("snippet", ""))
            if not title:
                continue
            summary = snippet
            try:
                sdata = _fetch_json(
                    f"https://en.wikipedia.org/w/api.php?action=query&prop=extracts&exintro=1&explaintext=1&titles={urllib.parse.quote(title)}&format=json"
                )
                pages = sdata.get("query", {}).get("pages", {})
                for p in pages.values():
                    ext = _clean_text(p.get("extract", ""))
                    if ext:
                        summary = ext[:700]
                        break
            except Exception:
                pass
            hits.append({
                "source": "Wikipedia",
                "title": title,
                "summary": summary or "Reference entry.",
                "url": f"https://en.wikipedia.org/wiki/{urllib.parse.quote(title.replace(' ', '_'))}",
            })
    except Exception:
        pass

    _SEARCH_CACHE[key] = hits
    return hits


def _make_chart_png(title: str, labels: list[str], values: list[float], ylabel: str) -> bytes | None:
    if plt is None or not labels:
        return None
    fig, ax = plt.subplots(figsize=(6.4, 2.7), dpi=160)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#F8FAFC")

    bars = ax.barh(labels[::-1], values[::-1], color="#1E3A8A", height=0.58)
    ax.set_title(title, fontsize=10.5, fontweight="bold", color="#0F172A", loc="left", pad=8)
    ax.set_xlabel(ylabel, fontsize=8.5, color="#334155")
    ax.tick_params(axis="both", labelsize=8, colors="#1E293B")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="x", linestyle="--", alpha=0.4, color="#94A3B8")

    max_v = max(values) if values else 1.0
    for bar, v in zip(bars, values[::-1]):
        ax.text(
            bar.get_width() + max_v * 0.02,
            bar.get_y() + bar.get_height() / 2,
            f"{v:.0f}",
            va="center",
            ha="left",
            fontsize=8,
            color="#0F172A",
        )

    plt.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="PNG", dpi=160)
    plt.close(fig)
    return buf.getvalue()


def _parse_doc_request(prompt: str, default_pages: int = 4, max_pages: int = 40):
    text = (prompt or "").strip()
    m_topic = re.search(r"""topic\s*["']([^"']+)["']""", text, re.IGNORECASE)
    if m_topic:
        topic = m_topic.group(1).strip()
    else:
        cleaned = re.sub(r"\b\d+\s*pages?\b", "", text, flags=re.IGNORECASE)
        cleaned = re.sub(
            r"^(make|create|generate|build)\s+(me\s+)?(a|an)?\s*(pdf|doc|docx|word)?\s*(of|for|on)?\s*",
            "",
            cleaned,
            flags=re.IGNORECASE,
        )
        topic = cleaned.strip(" \"'.,") or "General Brief"

    m_pages = re.search(r"\b(\d{1,3})\s*pages?\b", text, re.IGNORECASE)
    pages = max(1, min(max_pages, int(m_pages.group(1)))) if m_pages else default_pages
    return topic, pages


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


def build_doc_bytes(prompt: str, files) -> tuple[bytes, int]:
    _, notes = _extract_images_and_notes(files)
    topic, target_pages = _parse_doc_request(prompt, default_pages=3, max_pages=40)
    topic = _clean_text(topic)
    hits = _fetch_topic_extracts(topic, limit=4)

    doc = Document()
    doc.add_heading(f"NEXORA Brief: {topic}", level=0)
    doc.add_paragraph(f"Prompt: {_clean_text(prompt) or topic}")
    doc.add_paragraph(f"Sections: {target_pages} | Sources: {len(hits)}")

    for n in notes:
        doc.add_paragraph(_clean_text(n))

    for p in range(1, target_pages + 1):
        sec_title, bullets = _ECON_SECTIONS[(p - 1) % len(_ECON_SECTIONS)]
        doc.add_heading(f"{p}. {sec_title}", level=1)
        for b in bullets:
            doc.add_paragraph(b)
        if hits:
            hit = hits[(p - 1) % len(hits)]
            doc.add_paragraph(f"[{hit['source']} — {hit['title']}] {hit['summary']}")
        if p % 6 == 0 and p < target_pages:
            doc.add_page_break()

    if hits:
        doc.add_page_break()
        doc.add_heading("Sources & References", level=1)
        for idx, h in enumerate(hits, 1):
            doc.add_paragraph(f"{idx}. {h['title']} ({h['source']}) — {h['url']}")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue(), len(hits)


def build_pdf_bytes(prompt: str, files) -> tuple[bytes, int]:
    _, notes = _extract_images_and_notes(files)
    topic, target_pages = _parse_doc_request(prompt, default_pages=4, max_pages=40)
    topic = _clean_text(topic)
    hits = _fetch_topic_extracts(topic, limit=4)

    buf = io.BytesIO()
    pdf = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=40,
        rightMargin=40,
        topMargin=54,
        bottomMargin=44,
        title=f"NEXORA — {topic}",
    )

    styles = getSampleStyleSheet()
    title_style = styles["Title"].clone("NexTitle")
    title_style.textColor = colors.HexColor("#0F172A")
    title_style.fontSize = 20
    title_style.leading = 25

    h2_style = styles["Heading2"].clone("NexH2")
    h2_style.textColor = colors.HexColor("#1E3A8A")
    h2_style.fontSize = 12.5
    h2_style.spaceBefore = 10
    h2_style.spaceAfter = 4

    body_style = styles["BodyText"].clone("NexBody")
    body_style.textColor = colors.HexColor("#1E293B")
    body_style.fontSize = 9.8
    body_style.leading = 14.5

    meta_style = styles["Italic"].clone("NexMeta")
    meta_style.textColor = colors.HexColor("#475569")
    meta_style.fontSize = 9

    def _header_footer(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
        canvas.setLineWidth(0.6)
        canvas.line(40, h - 38, w - 40, h - 38)
        canvas.setFont("Helvetica-Bold", 8.5)
        canvas.setFillColor(colors.HexColor("#0F172A"))
        canvas.drawString(40, h - 30, "NEXORA REPORT")
        canvas.setFont("Helvetica", 8.5)
        canvas.setFillColor(colors.HexColor("#475569"))
        canvas.drawRightString(w - 40, h - 30, topic[:55])

        canvas.line(40, 32, w - 40, 32)
        canvas.drawString(40, 20, "Generated locally by NEXORA")
        canvas.drawRightString(w - 40, 20, f"Page {doc.page}")
        canvas.restoreState()

    story = [
        Paragraph(escape(topic), title_style),
        Paragraph(
            escape(
                f"Prompt: {_clean_text(prompt) or topic}  •  Sections: {target_pages}  •  Sources: {len(hits)}"
            ),
            meta_style,
        ),
        Spacer(1, 10),
    ]

    kpi_data = [
        ["Sections Planned", "Indexed Sources", "Attachments"],
        [str(target_pages), str(len(hits)), str(len(notes))],
    ]
    kpi_tbl = Table(kpi_data, colWidths=[1.75 * inch, 1.75 * inch, 1.75 * inch])
    kpi_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F1F5F9")),
        ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#0F172A")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
        ("PADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(kpi_tbl)
    story.append(Spacer(1, 12))

    if hits:
        chart_labels = [h["title"][:26] for h in hits]
        chart_vals = [float(max(40, len(h["summary"]))) for h in hits]
        png1 = _make_chart_png("Reference Depth (Characters Indexed)", chart_labels, chart_vals, "Characters")
        if png1:
            story.append(RLImage(io.BytesIO(png1), width=6.4 * inch, height=2.7 * inch))
            story.append(Spacer(1, 10))

    sec_labels = [s[0].split("&")[0].strip()[:26] for s in _ECON_SECTIONS[:5]]
    sec_vals = [25, 22, 20, 18, 15]
    png2 = _make_chart_png("Framework Weighting (Illustrative)", sec_labels, sec_vals, "Relative Weight (%)")
    if png2:
        story.append(RLImage(io.BytesIO(png2), width=6.4 * inch, height=2.7 * inch))
        story.append(Spacer(1, 10))

    if notes:
        story.append(Paragraph("Attached File Notes", h2_style))
        for n in notes[:6]:
            story.append(Paragraph(escape(f"• {_clean_text(n)}"), body_style))
        story.append(Spacer(1, 8))

    for p in range(1, target_pages + 1):
        sec_title, bullets = _ECON_SECTIONS[(p - 1) % len(_ECON_SECTIONS)]
        block = [
            Paragraph(escape(f"{p}. {sec_title}"), h2_style),
            Paragraph(escape(bullets[0]), body_style),
            Spacer(1, 4),
            Paragraph(escape(bullets[1]), body_style),
        ]
        if hits:
            hit = hits[(p - 1) % len(hits)]
            block.append(Spacer(1, 4))
            block.append(Paragraph(escape(f"[{hit['source']} — {hit['title']}] {hit['summary']}"), body_style))
        story.append(KeepTogether(block))
        story.append(Spacer(1, 8))
        if p % 6 == 0 and p < target_pages:
            story.append(PageBreak())

    if hits:
        story.append(PageBreak())
        story.append(Paragraph("Sources & References", h2_style))
        src_rows = [["#", "Source", "Title", "URL"]]
        for idx, h in enumerate(hits, 1):
            src_rows.append([str(idx), h["source"], h["title"][:34], h["url"]])
        src_tbl = Table(
            src_rows,
            colWidths=[0.35 * inch, 0.95 * inch, 2.0 * inch, 3.1 * inch],
            repeatRows=1,
        )
        src_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("PADDING", (0, 0), (-1, -1), 5),
        ]))
        story.append(src_tbl)

    pdf.build(story, onFirstPage=_header_footer, onLaterPages=_header_footer)
    return buf.getvalue(), len(hits)


def talkative_tick(
    mode: str,
    files_count: int,
    info: dict | None = None,
    prompt: str = "",
    hits_count: int = 0,
) -> str:
    if mode == "XLS" and info:
        if info["embedded"] == 0:
            return "No screenshots attached — tap the paperclip in the typing bar to add UPI images."
        unv = info["unverified"]
        tail = f" {unv} went to Unverified." if unv else " Every date matched."
        return f"Packed {info['embedded']} screenshots across {info['dates']} dates.{tail}"
    topic, pages = _parse_doc_request(prompt, default_pages=3, max_pages=40)
    kind = "PDF" if mode == "PDF" else "DOC"
    src_note = f"{hits_count} search hit{'s' if hits_count != 1 else ''}" if hits_count else "fallback notes"
    return f"{kind} ready — {pages} pages on “{topic}” ({src_note}, {files_count} file{'s' if files_count != 1 else ''})."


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
    .nex-hello {
        color: #E2E8F0;
        font-size: 1.05rem;
        font-weight: 600;
        padding: 0.25rem 0.15rem 0.65rem 0.15rem;
    }
    .nex-bubble-u {
        background: #1D4ED8;
        color: #FFFFFF;
        border-radius: 16px;
        padding: 0.65rem 0.9rem;
        margin: 0.45rem 0;
        font-size: 0.95rem;
    }
    .nex-bubble-b {
        background: #161B26;
        border: 1px solid rgba(255, 255, 255, 0.16);
        color: #F8FAFC;
        border-radius: 16px;
        padding: 0.7rem 0.9rem;
        margin: 0.45rem 0;
    }
    .nex-tick {
        font-size: 0.85rem;
        color: #CBD5E1;
    }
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

st.markdown(
    f'<div class="nex-hdr">'
    f'<div class="nex-brand"><span>NEXORA</span><span class="nex-pill">{mode}</span></div>'
    f'<span style="color:#CBD5E1;font-size:0.8rem;">Sidebar ☰</span>'
    f'</div>',
    unsafe_allow_html=True,
)

st.markdown('<div class="nex-hello">Hello User</div>', unsafe_allow_html=True)

if st.session_state["settings_notice"]:
    st.info("Settings placeholder — nothing wired yet.")

if not messages:
    st.caption(f"{mode} mode ready. Use the paperclip in the bar below to attach files.")
else:
    for i, m in enumerate(messages):
        if m["role"] == "user":
            st.markdown(f'<div class="nex-bubble-u">{escape(m["text"])}</div>', unsafe_allow_html=True)
        else:
            st.markdown(
                f'<div class="nex-bubble-b"><div class="nex-tick">{escape(m["tick"])}</div></div>',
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

try:
    submitted = st.chat_input(
        f"Ask NEXORA ({mode})...",
        accept_file="multiple",
        file_type=["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"],
        key=f"chat_in_{mode}",
    )
    prompt_text = submitted.text if submitted is not None else None
    files = list(submitted.files) if submitted is not None else []
except TypeError:
    prompt_text = st.chat_input(f"Ask NEXORA ({mode})...", key=f"chat_in_{mode}")
    files = []

if prompt_text is not None or files:
    files_count = len(files)
    default_label = "UPI XLS" if mode == "XLS" else f"{mode} request"
    text = (prompt_text or "").strip() or default_label
    st.session_state["mobile_chats"][mode].append({"role": "user", "text": text})

    if mode == "XLS":
        xlsx_bytes, info = build_upi_xlsx(files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("XLS", files_count, info, prompt=text),
            "filename": "upi_transactions.xlsx",
            "bytes": xlsx_bytes if info["embedded"] else None,
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
    elif mode == "DOC":
        doc_bytes, hits_count = build_doc_bytes(text, files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("DOC", files_count, prompt=text, hits_count=hits_count),
            "filename": "nexora_brief.docx",
            "bytes": doc_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        })
    else:
        pdf_bytes, hits_count = build_pdf_bytes(text, files)
        st.session_state["mobile_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("PDF", files_count, prompt=text, hits_count=hits_count),
            "filename": "nexora_brief.pdf",
            "bytes": pdf_bytes,
            "mime": "application/pdf",
        })

    st.rerun()
