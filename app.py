import base64
from collections import defaultdict
from datetime import datetime
import html
import io
import json
from pathlib import Path
import re
import unicodedata
import urllib.parse
import urllib.request
from xml.sax.saxutils import escape
import zipfile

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
    HRFlowable,
    Image as RLImage,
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

_SECTIONS = [
    (
        "Executive Overview",
        "How the subject is structured, what drives its baseline trajectory, and where analysts start.",
        "Focus on structural fundamentals before reacting to short-term headlines.",
    ),
    (
        "Growth Drivers & Composition",
        "Demand pillars, sectoral contribution, and how capital formation interacts with output.",
        "Separate volume expansion from price or valuation effects.",
    ),
    (
        "Policy, Prices & Credit",
        "Rate transmission, liquidity conditions, taxation, and how incentives reach households and firms.",
        "Track core persistence separately from seasonal or supply shocks.",
    ),
    (
        "External Trade & Resilience",
        "Cross-border flows, currency buffers, supply-chain exposure, and shock absorption.",
        "Diversification matters most during global tightening or tariff shifts.",
    ),
    (
        "Infrastructure & Execution",
        "Physical bottlenecks, digital rails, institutional capacity, and implementation timelines.",
        "Policy intent only compounds when last-mile execution stays consistent.",
    ),
    (
        "Risks & Watchpoints",
        "Key vulnerabilities, tail scenarios, and practical metrics to monitor next.",
        "Anchor every takeaway to a clear timeframe and source definition.",
    ),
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
        try:
            raw = f.getvalue()
        except Exception as exc:
            notes.append(f"Read error ({name}): {type(exc).__name__}: {exc}")
            continue
        low = name.lower()
        if low.endswith((".png", ".jpg", ".jpeg", ".webp")):
            try:
                im = Image.open(io.BytesIO(raw))
                im.load()
                extracted.append((name, im.convert("RGB")))
            except Exception as exc:
                notes.append(f"Image error ({name}): {type(exc).__name__}: {exc}")
        elif low.endswith(".pdf"):
            if pdfium is None:
                notes.append(f"PDF renderer unavailable for {name}")
                continue
            doc = None
            try:
                doc = pdfium.PdfDocument(raw)
                page_count = len(doc)
                if page_count == 0:
                    notes.append(f"PDF has 0 pages: {name}")
                    continue
                for i in range(page_count):
                    page = None
                    bitmap = None
                    try:
                        page = doc[i]
                        bitmap = page.render(scale=1.5)
                        pil = bitmap.to_pil().convert("RGB")
                        extracted.append((f"{name} [p{i + 1}]", pil))
                    except Exception as exc:
                        notes.append(f"PDF page {i + 1} error ({name}): {type(exc).__name__}: {exc}")
                    finally:
                        if bitmap is not None:
                            try:
                                bitmap.close()
                            except Exception:
                                pass
                        if page is not None:
                            try:
                                page.close()
                            except Exception:
                                pass
            except Exception as exc:
                notes.append(f"PDF error ({name}): {type(exc).__name__}: {exc}")
            finally:
                if doc is not None:
                    try:
                        doc.close()
                    except Exception:
                        pass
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
            except Exception as exc:
                notes.append(f"ZIP error ({name}): {type(exc).__name__}: {exc}")
        elif low.endswith((".txt", ".md", ".csv")):
            txt = raw.decode("utf-8", errors="replace").strip()
            if txt:
                notes.append(f"{name}: {txt[:500]}")
    return extracted, notes


def _clean_pdf_text(s: str) -> str:
    txt = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    txt = re.sub(r"\[[^\]]*[IPAəɪʊɔɛæθðʃʒŋɾ][^\]]*\]", "", txt)
    txt = unicodedata.normalize("NFKD", txt)
    txt = txt.encode("latin-1", "ignore").decode("latin-1")
    txt = txt.replace("—", "-").replace("–", "-").replace("•", "-")
    return re.sub(r"\s+", " ", txt).strip()


def _title_topic(raw: str) -> str:
    words = []
    minor = {"of", "and", "in", "on", "for", "to", "the", "a", "an"}
    for i, w in enumerate(raw.split()):
        low = w.lower()
        if i > 0 and low in minor:
            words.append(low)
        elif low == "india":
            words.append("India")
        elif low == "indias":
            words.append("India's")
        else:
            words.append(w.capitalize())
    return " ".join(words) or "Topic Brief"


def _parse_doc_request(prompt: str, default_sections: int = 6, max_sections: int = 24):
    text = re.sub(r"\s+", " ", (prompt or "").strip())
    m_topic = re.search(r"""topic\s*["']([^"']+)["']""", text, re.IGNORECASE)
    if m_topic:
        topic_raw = m_topic.group(1).strip()
    else:
        cleaned = re.sub(r"\b\d+\s*(?:pages?|sections?)\b", "", text, flags=re.IGNORECASE)
        cleaned = re.sub(
            r"^(?:please\s+)?(?:make|create|generate|build|write)\s+(?:me\s+)?",
            "",
            cleaned,
            flags=re.IGNORECASE,
        )
        cleaned = re.sub(
            r"^(?:a|an)\s+(?:detailed\s+|clean\s+|short\s+)?(?:pdf|doc|docx|report|brief)\s+(?:on|about|for|of)?\s*",
            "",
            cleaned,
            flags=re.IGNORECASE,
        )
        cleaned = re.sub(r"^(?:on|about|for|of)\s+", "", cleaned, flags=re.IGNORECASE)
        topic_raw = cleaned.strip(" \"'.,") or "General Brief"

    m_pages = re.search(r"\b(\d{1,3})\s*pages?\b", text, re.IGNORECASE)
    sections = max(3, min(max_sections, int(m_pages.group(1)))) if m_pages else default_sections
    return _title_topic(_clean_pdf_text(topic_raw)), sections


def _fetch_json(url: str, timeout: float = 4.0):
    req = urllib.request.Request(url, headers={"User-Agent": "NEXORA/1.0 (pc-brief)"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _fetch_topic_extracts(topic: str, limit: int = 3) -> list[dict[str, str]]:
    key = f"v3::{topic.lower()}::{limit}"
    if key in _SEARCH_CACHE:
        return _SEARCH_CACHE[key]

    keywords = {
        w.lower()
        for w in re.findall(r"[A-Za-z]{4,}", topic)
        if w.lower() not in {"economy", "economic", "overview", "report", "brief", "analysis"}
    }

    hits: list[dict[str, str]] = []
    q = urllib.parse.quote(topic)
    try:
        data = _fetch_json(
            f"https://en.wikipedia.org/w/api.php?action=query&list=search&srsearch={q}&format=json&srlimit=8"
        )
        for item in data.get("query", {}).get("search", []):
            title = _clean_pdf_text(item.get("title", ""))
            if not title:
                continue
            low_title = title.lower()
            if keywords and not any(k in low_title for k in keywords):
                continue
            summary = _clean_pdf_text(item.get("snippet", ""))
            try:
                sdata = _fetch_json(
                    f"https://en.wikipedia.org/api.php?action=query&prop=extracts&exintro=1&explaintext=1&titles={urllib.parse.quote(title)}&format=json"
                )
                for p in sdata.get("query", {}).get("pages", {}).values():
                    ext = _clean_pdf_text(p.get("extract", ""))
                    if ext:
                        summary = ext[:620]
                        break
            except Exception:
                pass
            hits.append({
                "source": "Wikipedia",
                "title": title,
                "summary": summary,
                "url": f"https://en.wikipedia.org/wiki/{urllib.parse.quote(title.replace(' ', '_'))}",
            })
            if len(hits) >= limit:
                break
    except Exception:
        pass

    _SEARCH_CACHE[key] = hits
    return hits


def _make_chart_png(title: str, labels: list[str], values: list[float], xlabel: str) -> bytes | None:
    if plt is None or not labels:
        return None
    fig, ax = plt.subplots(figsize=(6.4, 2.35), dpi=170)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#F8FAFC")

    bars = ax.barh(labels[::-1], values[::-1], color="#1E3A8A", height=0.55)
    ax.set_title(title, fontsize=10, fontweight="bold", color="#0F172A", loc="left", pad=8)
    ax.set_xlabel(xlabel, fontsize=8, color="#475569")
    ax.tick_params(axis="both", labelsize=8, colors="#1E293B")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="x", linestyle="--", alpha=0.45, color="#CBD5E1")

    max_v = max(values) if values else 1.0
    for bar, v in zip(bars, values[::-1]):
        ax.text(
            bar.get_width() + max_v * 0.02,
            bar.get_y() + bar.get_height() / 2,
            f"{int(round(v))}",
            va="center",
            ha="left",
            fontsize=8,
            color="#0F172A",
        )

    plt.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="PNG", dpi=170)
    plt.close(fig)
    return buf.getvalue()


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
    topic, sections_count = _parse_doc_request(prompt, default_sections=6, max_sections=24)
    hits = _fetch_topic_extracts(topic, limit=3)

    doc = Document()
    doc.add_heading(topic, level=0)
    doc.add_paragraph(f"NEXORA Brief  |  Sections: {sections_count}  |  Sources: {len(hits)}")
    for n in notes:
        doc.add_paragraph(_clean_pdf_text(n))

    for i in range(sections_count):
        title, overview, takeaway = _SECTIONS[i % len(_SECTIONS)]
        doc.add_heading(f"{i + 1}. {title}", level=1)
        doc.add_paragraph(overview)
        if hits:
            h = hits[i % len(hits)]
            doc.add_paragraph(h["summary"])
        doc.add_paragraph(f"Key takeaway: {takeaway}")

    if hits:
        doc.add_heading("Sources", level=1)
        for idx, h in enumerate(hits, 1):
            doc.add_paragraph(f"{idx}. {h['title']} - {h['url']}")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue(), len(hits)


def build_pdf_bytes(prompt: str, files) -> tuple[bytes, int]:
    _, notes = _extract_images_and_notes(files)
    topic, sections_count = _parse_doc_request(prompt, default_sections=6, max_sections=24)
    hits = _fetch_topic_extracts(topic, limit=3)

    buf = io.BytesIO()
    pdf = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=38,
        rightMargin=38,
        topMargin=52,
        bottomMargin=42,
        title=topic,
    )

    styles = getSampleStyleSheet()
    sec_title = styles["Heading2"].clone("SecTitle")
    sec_title.textColor = colors.HexColor("#0F172A")
    sec_title.fontSize = 12
    sec_title.leading = 16
    sec_title.spaceBefore = 12
    sec_title.spaceAfter = 3

    body = styles["BodyText"].clone("CleanBody")
    body.textColor = colors.HexColor("#1E293B")
    body.fontSize = 9.6
    body.leading = 14.2

    callout_style = styles["BodyText"].clone("Callout")
    callout_style.textColor = colors.HexColor("#1E3A8A")
    callout_style.fontSize = 9
    callout_style.leading = 13

    def _header_footer(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(colors.HexColor("#0F172A"))
        canvas.rect(0, h - 34, w, 34, stroke=0, fill=1)
        canvas.setFont("Helvetica-Bold", 8.5)
        canvas.setFillColor(colors.white)
        canvas.drawString(38, h - 20, "NEXORA")
        canvas.setFont("Helvetica", 8.5)
        canvas.setFillColor(colors.HexColor("#CBD5E1"))
        canvas.drawRightString(w - 38, h - 20, topic[:48])

        canvas.setStrokeColor(colors.HexColor("#E2E8F0"))
        canvas.setLineWidth(0.6)
        canvas.line(38, 30, w - 38, 30)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawString(38, 18, "NEXORA Brief")
        canvas.drawRightString(w - 38, 18, f"{doc.page}")
        canvas.restoreState()

    hero = Table(
        [[Paragraph(f"<font color='#93C5FD' size='8'>BRIEF</font><br/><font color='#FFFFFF' size='18'><b>{escape(topic)}</b></font>", styles["Normal"])]],
        colWidths=[A4[0] - 76],
    )
    hero.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#0F172A")),
        ("LEFTPADDING", (0, 0), (-1, -1), 16),
        ("RIGHTPADDING", (0, 0), (-1, -1), 16),
        ("TOPPADDING", (0, 0), (-1, -1), 14),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 14),
    ]))

    story = [hero, Spacer(1, 10)]

    if hits:
        png = _make_chart_png(
            "Source Coverage",
            [h["title"][:24] for h in hits],
            [float(max(50, len(h["summary"]))) for h in hits],
            "Summary length (chars)",
        )
        if png:
            story.append(RLImage(io.BytesIO(png), width=A4[0] - 76, height=2.2 * inch))
            story.append(Spacer(1, 8))

    if notes:
        story.append(Paragraph("Attached Notes", sec_title))
        for n in notes[:4]:
            story.append(Paragraph(escape(_clean_pdf_text(n)), body))
        story.append(Spacer(1, 6))

    for i in range(sections_count):
        title, overview, takeaway = _SECTIONS[i % len(_SECTIONS)]
        story.append(Paragraph(escape(f"{i + 1}. {title}"), sec_title))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#E2E8F0"), spaceAfter=5))
        story.append(Paragraph(escape(overview), body))
        if hits:
            h = hits[i % len(hits)]
            story.append(Spacer(1, 3))
            story.append(Paragraph(escape(h["summary"]), body))
        box = Table(
            [[Paragraph(escape(f"Takeaway: {takeaway}"), callout_style)]],
            colWidths=[A4[0] - 76],
        )
        box.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EFF6FF")),
            ("LINEBEFORE", (0, 0), (0, -1), 3, colors.HexColor("#1D4ED8")),
            ("LEFTPADDING", (0, 0), (-1, -1), 10),
            ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(Spacer(1, 5))
        story.append(box)

    if hits:
        story.append(PageBreak())
        story.append(Paragraph("Sources", sec_title))
        rows = [["#", "Article", "Link"]]
        for idx, h in enumerate(hits, 1):
            rows.append([str(idx), h["title"], h["url"]])
        tbl = Table(rows, colWidths=[0.4 * inch, 2.3 * inch, A4[0] - 76 - 2.7 * inch], repeatRows=1)
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.2),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("PADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(tbl)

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
            reason = f" ({info['notes'][0]})" if info.get("notes") else ""
            return f"No screenshots attached{reason} - tap the paperclip in the typing bar to add UPI images."
        unv = info["unverified"]
        tail = f" {unv} went to Unverified." if unv else " Every date matched."
        return f"Packed {info['embedded']} screenshots across {info['dates']} dates.{tail}"
    topic, sections_count = _parse_doc_request(prompt, default_sections=6, max_sections=24)
    kind = "PDF" if mode == "PDF" else "DOC"
    src_note = f"{hits_count} sources" if hits_count else "local outline"
    return f"{kind} ready - {topic} ({sections_count} sections, {src_note}, {files_count} files)."


def _bg_css(filename: str = BG_FILENAME) -> str:
    path = Path(__file__).resolve().parent / filename
    if not path.exists():
        return ""
    ext = path.suffix.lower().lstrip(".")
    mime = "image/png" if ext == "png" else ("image/webp" if ext == "webp" else "image/jpeg")
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"""
    <style>
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
        background:
            linear-gradient(180deg, rgba(9, 13, 22, 0.28) 0%, rgba(9, 13, 22, 0.45) 100%),
            url("data:{mime};base64,{b64}") center / cover no-repeat fixed !important;
    }}
    </style>
    """


def _quick_chat_reply(mode: str, prompt: str) -> str:
    q = (prompt or "").strip().lower()
    if any(k in q for k in ("hi", "hello", "hey", "yo")):
        return f"Hey! You're in {mode} mode. Drop files with the paperclip or ask for a topic brief."
    if "help" in q or "what can you do" in q:
        return "XLS packs UPI screenshots/PDFs into Excel by date; DOC and PDF build structured briefs with charts and sources."
    if mode == "XLS":
        return "Attach UPI images, a ZIP, or a PDF in XLS mode and I'll pack them into upi_transactions.xlsx."
    topic, sections_count = _parse_doc_request(prompt, default_sections=6, max_sections=24)
    return f"Switch to {mode} mode or ask for a {mode.lower()} on “{topic}” ({sections_count} sections)."


st.set_page_config(
    page_title="NEXORA",
    page_icon="✦",
    layout="wide",
    initial_sidebar_state="expanded",
)

if "pc_mode" not in st.session_state:
    st.session_state["pc_mode"] = "XLS"
if "pc_chats" not in st.session_state:
    st.session_state["pc_chats"] = {m: [] for m in MODES}
if "settings_notice" not in st.session_state:
    st.session_state["settings_notice"] = False

mode = st.session_state["pc_mode"]
messages = st.session_state["pc_chats"][mode]

st.markdown(_bg_css(), unsafe_allow_html=True)

st.markdown(
    """
    <style>
    [data-testid="stMainBlockContainer"] {
        max-width: 100% !important;
        padding: 0.6rem 0 6.5rem 0 !important;
    }
    .block-container {
        max-width: 100% !important;
        padding-left: 0 !important;
        padding-right: 0 !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
    }
    section[data-testid="stSidebar"] {
        background: rgba(13, 18, 29, 0.88) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.14) !important;
    }
    .nex-hdr {
        width: 100%;
        display: flex;
        align-items: flex-end;
        justify-content: space-between;
        gap: 1rem;
        padding: 0.45rem 2.2rem 0.85rem 2rem;
        border-bottom: 1.5px solid rgba(255, 255, 255, 0.24);
        margin-bottom: 1.1rem;
    }
    .nex-brand {
        display: flex;
        align-items: center;
        gap: 0.9rem;
        font-weight: 800;
        letter-spacing: 0.24em;
        color: #F8FAFC;
        font-size: clamp(1.9rem, 3.6vw, 2.85rem);
        line-height: 1.05;
        text-shadow: 0 2px 10px rgba(0, 0, 0, 0.55);
    }
    .nex-pill {
        letter-spacing: 0.09em;
        font-size: 0.85rem;
        padding: 0.28rem 0.85rem;
        border-radius: 999px;
        background: #A8C7FA;
        color: #0B1120;
        font-weight: 700;
        vertical-align: middle;
    }
    .nex-workspace-label {
        color: #E2E8F0;
        font-size: clamp(0.95rem, 1.3vw, 1.1rem);
        font-weight: 600;
        letter-spacing: 0.06em;
        text-transform: uppercase;
        white-space: nowrap;
        padding-bottom: 0.25rem;
        text-shadow: 0 1px 6px rgba(0, 0, 0, 0.55);
    }
    .nex-body {
        max-width: clamp(340px, 88vw, 960px);
        margin: 0 auto;
        padding: 0 clamp(0.9rem, 3vw, 2.2rem);
    }
    .nex-hello {
        color: #F8FAFC;
        font-size: clamp(1.2rem, 2.2vw, 1.45rem);
        font-weight: 600;
        padding: 0.2rem 0 1rem 0;
        text-shadow: 0 1px 6px rgba(0, 0, 0, 0.45);
    }
    .nex-row-u {
        padding: 0.75rem 0.95rem 0.75rem 0;
        margin-left: auto;
        max-width: 68%;
        text-align: right;
        border-right: 2px solid #60A5FA;
        border-bottom: 1px solid rgba(255, 255, 255, 0.10);
        overflow-wrap: anywhere;
    }
    .nex-row-b {
        padding: 0.8rem 0 0.8rem 0.95rem;
        margin-right: auto;
        max-width: 82%;
        text-align: left;
        border-left: 2px solid #A8C7FA;
        border-bottom: 1px solid rgba(255, 255, 255, 0.10);
        overflow-wrap: anywhere;
    }
    .nex-who-u {
        font-size: 0.76rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #93C5FD;
        margin-bottom: 0.25rem;
        text-shadow: 0 1px 4px rgba(0, 0, 0, 0.55);
    }
    .nex-who-b {
        font-size: 0.76rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #A8C7FA;
        margin-bottom: 0.25rem;
        text-shadow: 0 1px 4px rgba(0, 0, 0, 0.55);
    }
    .nex-text-u {
        color: #F8FAFC;
        font-size: 1rem;
        line-height: 1.55;
        text-shadow: 0 1px 6px rgba(0, 0, 0, 0.55);
    }
    .nex-text-b {
        color: #F1F5F9;
        font-size: 0.98rem;
        line-height: 1.6;
        text-shadow: 0 1px 6px rgba(0, 0, 0, 0.55);
    }
    @media (max-width: 640px) {
        .nex-hdr {
            padding: 0.45rem 1rem 0.75rem 1rem;
        }
        .nex-row-u, .nex-row-b {
            max-width: 92%;
        }
    }
    .stButton > button, .stDownloadButton > button {
        background: rgba(30, 36, 51, 0.80) !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.24) !important;
        border-radius: 12px !important;
        font-weight: 600 !important;
    }
    div[data-testid="stBottom"],
    div[data-testid="stBottom"] > div,
    div[data-testid="stBottom"] > div > div,
    div[data-testid="stChatInputContainer"] {
        background: transparent !important;
        background-color: transparent !important;
        box-shadow: none !important;
    }
    div[data-testid="stChatInput"] {
        max-width: clamp(340px, 88vw, 960px) !important;
        margin: 0 auto !important;
        background: rgba(15, 23, 42, 0.28) !important;
        border: 1px solid rgba(255, 255, 255, 0.30) !important;
        border-radius: 24px !important;
    }
    div[data-testid="stChatInput"] textarea {
        color: #F8FAFC !important;
        background: transparent !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### NEXORA")
    choice = st.radio("Chat thread", MODES, index=MODES.index(mode))
    if choice != mode:
        st.session_state["pc_mode"] = choice
        st.rerun()
    st.divider()
    if st.button("Clear current chat", use_container_width=True):
        st.session_state["pc_chats"][mode] = []
        st.rerun()
    if st.button("Settings", use_container_width=True):
        st.session_state["settings_notice"] = not st.session_state["settings_notice"]
    if st.session_state["settings_notice"]:
        st.caption("Settings placeholder - nothing wired yet.")

st.markdown(
    f'<div class="nex-hdr">'
    f'<div class="nex-brand"><span>NEXORA</span><span class="nex-pill">{mode}</span></div>'
    f'<span class="nex-workspace-label">Desktop Workspace</span>'
    f'</div>',
    unsafe_allow_html=True,
)

st.markdown('<div class="nex-body">', unsafe_allow_html=True)
st.markdown('<div class="nex-hello">Hello User</div>', unsafe_allow_html=True)

if st.session_state["settings_notice"]:
    st.info("Settings placeholder - nothing wired yet.")

if not messages:
    st.markdown(
        f'<div class="nex-row-b">'
        f'<div class="nex-who-b">NEXORA</div>'
        f'<div class="nex-text-b">{escape(mode)} mode is ready. Attach files with the paperclip below or type a message.</div>'
        f'</div>',
        unsafe_allow_html=True,
    )
else:
    for i, m in enumerate(messages):
        if m["role"] == "user":
            st.markdown(
                f'<div class="nex-row-u">'
                f'<div class="nex-who-u">User</div>'
                f'<div class="nex-text-u">{escape(m["text"])}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                f'<div class="nex-row-b">'
                f'<div class="nex-who-b">NEXORA</div>'
                f'<div class="nex-text-b">{escape(m["tick"])}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            if m.get("bytes"):
                st.download_button(
                    f"Download {m['filename']}",
                    data=m["bytes"],
                    file_name=m["filename"],
                    mime=m["mime"],
                    key=f"dl_pc_{mode}_{i}",
                    use_container_width=True,
                )

st.markdown("</div>", unsafe_allow_html=True)

try:
    submitted = st.chat_input(
        f"Ask NEXORA ({mode})...",
        accept_file="multiple",
        file_type=["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"],
        key=f"pc_chat_in_{mode}",
    )
    prompt_text = submitted.text if submitted is not None else None
    files = list(submitted.files) if submitted is not None else []
except TypeError:
    prompt_text = st.chat_input(f"Ask NEXORA ({mode})...", key=f"pc_chat_in_{mode}")
    files = []

if prompt_text is not None or files:
    files_count = len(files)
    default_label = "UPI XLS" if mode == "XLS" else f"{mode} request"
    text = (prompt_text or "").strip() or default_label
    st.session_state["pc_chats"][mode].append({"role": "user", "text": text})

    if mode == "XLS":
        if files_count == 0 and (prompt_text or "").strip():
            reply = _quick_chat_reply("XLS", text)
            st.session_state["pc_chats"][mode].append({"role": "assistant", "tick": reply})
        else:
            xlsx_bytes, info = build_upi_xlsx(files)
            st.session_state["pc_chats"][mode].append({
                "role": "assistant",
                "tick": talkative_tick("XLS", files_count, info, prompt=text),
                "filename": "upi_transactions.xlsx",
                "bytes": xlsx_bytes if info["embedded"] else None,
                "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            })
    elif mode == "DOC":
        doc_bytes, hits_count = build_doc_bytes(text, files)
        st.session_state["pc_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("DOC", files_count, prompt=text, hits_count=hits_count),
            "filename": "nexora_brief.docx",
            "bytes": doc_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        })
    else:
        pdf_bytes, hits_count = build_pdf_bytes(text, files)
        st.session_state["pc_chats"][mode].append({
            "role": "assistant",
            "tick": talkative_tick("PDF", files_count, prompt=text, hits_count=hits_count),
            "filename": "nexora_brief.pdf",
            "bytes": pdf_bytes,
            "mime": "application/pdf",
        })

    st.rerun()
    
