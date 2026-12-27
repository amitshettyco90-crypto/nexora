import base64
from collections import defaultdict
from datetime import datetime
import html
import io
import json
import math
from pathlib import Path
import re
import textwrap
import unicodedata
import urllib.parse
import urllib.request
from xml.sax.saxutils import escape
import zipfile

from docx import Document
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageDraw, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    BaseDocTemplate,
    Flowable,
    Frame,
    HRFlowable,
    Image as RLImage,
    NextPageTemplate,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents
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
PDF_TEMPLATES = ("Report Deck", "Resume", "Letter")
BG_FILENAME = "4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg"
MAX_DECK_SECTIONS = 40

MONTHS = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
    "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}

_SEARCH_CACHE: dict[str, list[dict]] = {}

_DECK_SECTIONS = [
    ("Overview & Context", "card"),
    ("Origins & Early Turning Points", "timeline"),
    ("Core Developments & Institutions", "features"),
    ("Expansion & Strategic Shifts", "features"),
    ("Friction, Limits & Countermeasures", "table"),
    ("Cultural & Institutional Impact", "quote"),
    ("Synthesis & Next Questions", "quote"),
]


class _DeckCanvas(rl_canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self._draw_chrome(total)
            super().showPage()
        super().save()

    def _draw_chrome(self, total_pages: int):
        tpl = getattr(self, "_nex_template", "body")
        w, h = A4
        bg_path = Path(__file__).resolve().parent / BG_FILENAME

        if tpl in ("cover", "back"):
            if bg_path.exists():
                try:
                    self.drawImage(
                        str(bg_path), 0, 0, width=w, height=h,
                        preserveAspectRatio=False, mask="auto",
                    )
                except Exception:
                    pass
            self.setFillColor(colors.HexColor("#060B16"))
            self.setFillAlpha(0.72)
            self.rect(0, 0, w, h, stroke=0, fill=1)
            self.setFillAlpha(1.0)
            self.setFillColor(colors.HexColor("#050912"))
            self.rect(0, 0, w, 34, stroke=0, fill=1)
            self.setFillColor(colors.HexColor("#60A5FA"))
            self.setFont("Helvetica-Bold", 10)
            self.drawString(36, 12, "N  NEXORA")
            self.setFillColor(colors.HexColor("#CBD5E1"))
            self.setFont("Helvetica", 8.5)
            right_txt = (
                "Explore. Analyse. Innovate."
                if tpl == "back"
                else f"Page {self._pageNumber} of {total_pages}"
            )
            self.drawRightString(w - 36, 12, right_txt)
            return

        self.setFillColor(colors.HexColor("#1D4ED8"))
        self.rect(0, h - 5, w, 5, stroke=0, fill=1)
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.7)
        self.line(36, 36, w - 36, 36)
        self.setFillColor(colors.HexColor("#0F172A"))
        self.setFont("Helvetica-Bold", 9.5)
        self.drawString(36, 19, "N  NEXORA")
        self.setFillColor(colors.HexColor("#64748B"))
        self.setFont("Helvetica", 8.5)
        self.drawRightString(w - 36, 19, f"Page {self._pageNumber} of {total_pages}")


class _TimelineFlowable(Flowable):
    def __init__(self, items: list[tuple[str, str]], width: float):
        super().__init__()
        self.items = items
        self.width = width
        self.label_w = 88
        self.line_x = 104
        self.text_x = 122
        self.text_w = max(140.0, width - self.text_x)
        chars_per_line = max(28, int(self.text_w / 5.4))

        self._wrapped: list[tuple[str, list[str]]] = []
        total_h = 12.0
        for label, desc in items:
            lines = textwrap.wrap(_clean_text(desc), width=chars_per_line) or [""]
            self._wrapped.append((label, lines))
            row_h = max(28.0, len(lines) * 13.5 + 14.0)
            total_h += row_h
        self.height = max(84.0, total_h)

    def draw(self):
        c = self.canv
        accent = colors.HexColor("#1D4ED8")
        c.setStrokeColor(colors.HexColor("#93C5FD"))
        c.setLineWidth(2)

        centers = []
        cursor_y = self.height - 14.0
        for label, lines in self._wrapped:
            row_h = max(28.0, len(lines) * 13.5 + 14.0)
            dot_y = cursor_y - 4.0
            centers.append(dot_y)
            cursor_y -= row_h

        if len(centers) > 1:
            c.line(self.line_x, centers[-1], self.line_x, centers[0])

        cursor_y = self.height - 14.0
        for idx, (label, lines) in enumerate(self._wrapped):
            row_h = max(28.0, len(lines) * 13.5 + 14.0)
            dot_y = cursor_y - 4.0
            c.setFillColor(accent)
            c.setFont("Helvetica-Bold", 10)
            c.drawString(0, dot_y - 3, label[:16])

            c.setFillColor(colors.white)
            c.setStrokeColor(accent)
            c.setLineWidth(2)
            c.circle(self.line_x, dot_y, 4.5, stroke=1, fill=1)

            c.setFillColor(colors.HexColor("#1E293B"))
            c.setFont("Helvetica", 9.6)
            for l_i, line in enumerate(lines):
                c.drawString(self.text_x, dot_y - 3 - (l_i * 13.5), line)
            cursor_y -= row_h


def _rounded_image_bytes(pil_img: Image.Image, target_w: int, target_h: int, radius: int = 18) -> bytes:
    im = ImageOps.fit(pil_img.convert("RGB"), (target_w, target_h), method=Image.Resampling.LANCZOS)
    mask = Image.new("L", (target_w, target_h), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, target_w, target_h), radius=radius, fill=255)
    out = Image.new("RGBA", (target_w, target_h), (0, 0, 0, 0))
    out.paste(im.convert("RGBA"), (0, 0), mask)
    buf = io.BytesIO()
    out.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _make_topic_visual(topic: str, index: int) -> bytes | None:
    if plt is None:
        return None
    palettes = [
        ("#0B1736", "#38BDF8", "#1D4ED8"),
        ("#0F172A", "#60A5FA", "#2563EB"),
        ("#111827", "#93C5FD", "#0284C7"),
    ]
    bg, line_c, fill_c = palettes[index % len(palettes)]
    fig, ax = plt.subplots(figsize=(6.6, 2.2), dpi=160)
    fig.patch.set_facecolor(bg)
    ax.set_facecolor(bg)
    xs = [i * 0.25 for i in range(40)]
    if index % 3 == 0:
        ys = [math.sin(x + index) * 0.4 + 0.6 + (x * 0.04) for x in xs]
        ax.fill_between(xs, ys, 0, color=fill_c, alpha=0.35)
        ax.plot(xs, ys, color=line_c, linewidth=2.2)
    elif index % 3 == 1:
        cats = ["Pillar A", "Pillar B", "Pillar C", "Pillar D"]
        vals = [72, 85, 64, 91]
        ax.bar(cats, vals, color=line_c, width=0.52)
        ax.set_ylim(0, 105)
        ax.tick_params(colors="#E2E8F0", labelsize=8)
    else:
        ys = [math.cos(x * 0.7) * 0.35 + 0.55 for x in xs]
        ax.plot(xs, ys, color=line_c, linewidth=2.2)
        ax.scatter(xs[::6], [ys[i] for i in range(0, len(xs), 6)], color="#F8FAFC", s=24)
    ax.set_title(f"{topic}  —  Visual {index + 1}", color="#F8FAFC", fontsize=9.5, loc="left", pad=6)
    for sp in ax.spines.values():
        sp.set_visible(False)
    if index % 3 != 1:
        ax.set_xticks([])
        ax.set_yticks([])
    plt.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="PNG", dpi=160, facecolor=bg)
    plt.close(fig)
    return _rounded_image_bytes(Image.open(io.BytesIO(buf.getvalue())), 960, 320, radius=22)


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
                for i in range(page_count):
                    page = None
                    bitmap = None
                    try:
                        page = doc[i]
                        bitmap = page.render(scale=1.5)
                        pil = bitmap.to_pil().convert("RGB")
                        extracted.append((f"{name} [p{i + 1}]", pil))
                    finally:
                        if bitmap is not None:
                            bitmap.close()
                        if page is not None:
                            page.close()
            except Exception as exc:
                notes.append(f"PDF error ({name}): {type(exc).__name__}: {exc}")
            finally:
                if doc is not None:
                    doc.close()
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


def _clean_text(s: str) -> str:
    txt = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    txt = re.sub(r"\[[^\]]*[IPAəɪʊɔɛæθðʃʒŋɾ][^\]]*\]", "", txt)
    txt = unicodedata.normalize("NFKD", txt)
    txt = txt.encode("latin-1", "ignore").decode("latin-1")
    txt = txt.replace("—", " - ").replace("–", " - ").replace("•", "-")
    return re.sub(r"\s+", " ", txt).strip()


def _title_topic(raw: str) -> str:
    minor = {"of", "and", "in", "on", "for", "to", "the", "a", "an"}
    words = []
    for i, w in enumerate(raw.split()):
        low = w.lower()
        if i > 0 and low in minor:
            words.append(low)
        elif low == "india":
            words.append("India")
        else:
            words.append(w.capitalize())
    return " ".join(words) or "NEXORA Report"


def _parse_doc_request(prompt: str, default_sections: int = 7, max_sections: int = MAX_DECK_SECTIONS):
    text = re.sub(r"\s+", " ", (prompt or "").strip())
    requested_pages = None
    m_pages = re.search(r"\b(\d{1,3})\s*pages?\b", text, re.IGNORECASE)
    if m_pages:
        requested_pages = int(m_pages.group(1))

    m_topic = re.search(r"""topic\s*["']([^"']+)["']""", text, re.IGNORECASE)
    if m_topic:
        topic_raw = m_topic.group(1).strip()
    else:
        cleaned = re.sub(r"\b\d+\s*(?:pages?|sections?)\b", "", text, flags=re.IGNORECASE)
        cleaned = re.sub(
            r"^(?:please\s+)?(?:make|create|generate|build|write)\s+(?:me\s+)?",
            "", cleaned, flags=re.IGNORECASE,
        )
        cleaned = re.sub(
            r"^(?:a|an)\s+(?:detailed\s+|clean\s+|short\s+)?(?:pdf|doc|docx|report|brief|resume|letter)\s+(?:on|about|for|of)?\s*",
            "", cleaned, flags=re.IGNORECASE,
        )
        cleaned = re.sub(r"^(?:on|about|for|of)\s+", "", cleaned, flags=re.IGNORECASE)
        topic_raw = cleaned.strip(" \"'.,") or "General Report"

    sections = (
        max(3, min(max_sections, requested_pages))
        if requested_pages is not None
        else default_sections
    )
    return _title_topic(_clean_text(topic_raw)), sections, requested_pages


def _fetch_json(url: str, timeout: float = 5.0):
    req = urllib.request.Request(url, headers={"User-Agent": "NEXORA/1.2 (mobile-deck)"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _fetch_topic_extracts(topic: str, limit: int = 8) -> list[dict]:
    low_q = topic.lower()
    key = f"deck_v2::{low_q}::{limit}"
    if key in _SEARCH_CACHE:
        return _SEARCH_CACHE[key]

    candidates = [topic]
    if "napoleon" in low_q and "hill" not in low_q:
        candidates = [
            "Napoleon",
            "Napoleonic Wars",
            "First French Empire",
            "Napoleonic Code",
            "Battle of Waterloo",
            "War of the Sixth Coalition",
            "Peninsular War",
            "French Consulate",
        ]
    else:
        try:
            q = urllib.parse.quote(topic)
            search_data = _fetch_json(
                f"https://en.wikipedia.org/w/api.php?action=query&list=search&srsearch={q}&format=json&srlimit=8"
            )
            for item in search_data.get("query", {}).get("search", []):
                t = _clean_text(item.get("title", ""))
                if t and t not in candidates:
                    candidates.append(t)
        except Exception:
            pass

    hits: list[dict] = []
    seen_titles: set[str] = set()

    for title_q in candidates:
        if len(hits) >= limit:
            break
        try:
            url = (
                "https://en.wikipedia.org/w/api.php?action=query&prop=extracts"
                "&explaintext=1&exsectionformat=plain&redirects=1&format=json&titles="
                + urllib.parse.quote(title_q)
            )
            data = _fetch_json(url)
            for page in data.get("query", {}).get("pages", {}).values():
                title = _clean_text(page.get("title", ""))
                extract = page.get("extract", "")
                if not title or title in seen_titles or not extract:
                    continue
                if "napoleon" in low_q and "hill" not in low_q and "hill" in title.lower():
                    continue
                seen_titles.add(title)

                paras = [
                    _clean_text(p)
                    for p in extract.split("\n")
                    if len(p.strip()) > 110
                    and not p.strip().startswith(("See also", "References", "External links", "Notes", "Further reading"))
                ]
                if not paras:
                    continue
                hits.append({
                    "title": title,
                    "summary": paras[0],
                    "paragraphs": paras[:10],
                    "url": f"https://en.wikipedia.org/wiki/{urllib.parse.quote(title.replace(' ', '_'))}",
                })
        except Exception:
            continue

    _SEARCH_CACHE[key] = hits
    return hits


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


def build_doc_bytes(prompt: str, files) -> tuple[bytes, int, str | None]:
    _, notes = _extract_images_and_notes(files)
    topic, sections_count, requested_pages = _parse_doc_request(prompt, default_sections=6)
    hits = _fetch_topic_extracts(topic, limit=6)
    doc = Document()
    doc.add_heading(topic, level=0)
    doc.add_paragraph(f"NEXORA Brief  |  Sections: {sections_count}  |  Sources: {len(hits)}")
    for n in notes:
        doc.add_paragraph(_clean_text(n))

    all_paras = [p for h_item in hits for p in h_item.get("paragraphs", [])]
    for i in range(sections_count):
        title, _ = _DECK_SECTIONS[i % len(_DECK_SECTIONS)]
        heading = f"{i + 1}. {title}" if i < len(_DECK_SECTIONS) else f"{i + 1}. {hits[i % len(hits)]['title']} - Extended Notes"
        doc.add_heading(heading, level=1)
        if all_paras:
            p1 = all_paras[(i * 2) % len(all_paras)]
            p2 = all_paras[(i * 2 + 1) % len(all_paras)]
            doc.add_paragraph(p1)
            if p2 != p1:
                doc.add_paragraph(p2)
        else:
            doc.add_paragraph(f"Source material for {topic} was unavailable during export.")
    buf = io.BytesIO()
    doc.save(buf)
    cap_note = None
    if requested_pages and requested_pages > MAX_DECK_SECTIONS:
        cap_note = f"Capped at {MAX_DECK_SECTIONS} sections (requested {requested_pages} pages) to avoid filler."
    return buf.getvalue(), len(hits), cap_note


def build_pdf_bytes(prompt: str, files, template: str = "Report Deck") -> tuple[bytes, int, str | None]:
    extracted, _ = _extract_images_and_notes(files)
    topic, sections_count, requested_pages = _parse_doc_request(prompt, default_sections=7)
    hits = _fetch_topic_extracts(topic, limit=8)

    cap_note = None
    if requested_pages and requested_pages > MAX_DECK_SECTIONS:
        cap_note = f"Capped at {MAX_DECK_SECTIONS} sections (requested {requested_pages} pages) to avoid filler."

    buf = io.BytesIO()
    w, h = A4
    margin_x = 38
    content_w = w - 2 * margin_x

    styles = getSampleStyleSheet()
    h1 = ParagraphStyle(
        name="DeckH1", parent=styles["Heading1"],
        fontName="Times-Bold", fontSize=24, leading=29,
        textColor=colors.HexColor("#0F172A"), spaceAfter=6,
    )
    body = ParagraphStyle(
        name="DeckBody", parent=styles["BodyText"],
        fontName="Helvetica", fontSize=10.3, leading=15.5,
        textColor=colors.HexColor("#1E293B"), spaceAfter=8,
    )
    quote_s = ParagraphStyle(
        name="DeckQuote", parent=styles["BodyText"],
        fontName="Times-Italic", fontSize=12.5, leading=18.0,
        textColor=colors.HexColor("#0F172A"), alignment=1,
    )

    pool: list[tuple[str, str]] = []
    for h_item in hits:
        for para in h_item.get("paragraphs", []):
            pool.append((h_item["title"], para))

    if template == "Resume":
        doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=44, rightMargin=44, topMargin=44, bottomMargin=44)
        doc.addPageTemplates([PageTemplate(id="resume", frames=[Frame(44, 44, w - 88, h - 88, id="normal")])])
        story = [
            Paragraph(
                escape(topic.upper()),
                ParagraphStyle(name="CVName", fontName="Times-Bold", fontSize=22, alignment=1, textColor=colors.HexColor("#0F172A")),
            ),
            Spacer(1, 8),
            HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#0F766E"), spaceAfter=12),
        ]
        for i in range(min(sections_count, 5)):
            sec_t, _ = _DECK_SECTIONS[i]
            story.append(Paragraph(
                escape(sec_t.upper()),
                ParagraphStyle(name="CVSec", fontName="Helvetica-Bold", fontSize=11, textColor=colors.HexColor("#0F766E"), spaceBefore=8, spaceAfter=4),
            ))
            src_title, para = pool[i % len(pool)] if pool else (topic, f"Summary notes for {topic}.")
            story.append(Paragraph(escape(para[:460]), body))
            story.append(Paragraph(escape(f"- Reference subject: {src_title}"), body))
        doc.build(story)
        return buf.getvalue(), len(hits), cap_note

    if template == "Letter":
        doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=52, rightMargin=52, topMargin=64, bottomMargin=64)
        doc.addPageTemplates([PageTemplate(id="letter", frames=[Frame(52, 64, w - 104, h - 128, id="normal")])])
        story = [
            Paragraph("NEXORA STUDIO", ParagraphStyle(name="LBrand", fontName="Helvetica-Bold", fontSize=18, textColor=colors.HexColor("#334155"))),
            Paragraph(
                datetime.now().strftime("%B %d, %Y"),
                ParagraphStyle(name="LDate", fontName="Helvetica", fontSize=9.5, textColor=colors.HexColor("#64748B"), spaceAfter=18),
            ),
            Paragraph(escape(topic), h1),
            Spacer(1, 8),
        ]
        for i in range(min(sections_count, 4)):
            _, para = pool[i % len(pool)] if pool else (topic, f"Notes on {topic}.")
            story.append(Paragraph(escape(para[:520]), body))
        doc.build(story)
        return buf.getvalue(), len(hits), cap_note

    doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=margin_x, rightMargin=margin_x, topMargin=46, bottomMargin=54, title=topic)
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[Frame(margin_x, 56, content_w, h - 110, id="c")], onPage=lambda c, _d: setattr(c, "_nex_template", "cover")),
        PageTemplate(id="toc", frames=[Frame(margin_x, 56, content_w, h - 110, id="t")], onPage=lambda c, _d: setattr(c, "_nex_template", "toc")),
        PageTemplate(id="body", frames=[Frame(margin_x, 56, content_w, h - 110, id="b")], onPage=lambda c, _d: setattr(c, "_nex_template", "body")),
        PageTemplate(id="back", frames=[Frame(margin_x, 56, content_w, h - 110, id="k")], onPage=lambda c, _d: setattr(c, "_nex_template", "back")),
    ])

    def _after_flowable(flowable):
        if isinstance(flowable, Paragraph) and flowable.style.name == "DeckH1":
            doc.notify("TOCEntry", (0, flowable.getPlainText(), doc.page))

    doc.afterFlowable = _after_flowable

    toc = TableOfContents()
    toc.levelStyles = [
        ParagraphStyle(
            name="DeckTOC0",
            fontName="Helvetica",
            fontSize=10.5,
            leftIndent=0,
            firstLineIndent=0,
            spaceBefore=5,
            leading=14,
            textColor=colors.HexColor("#0F172A"),
        ),
    ]

    story = [
        NextPageTemplate("cover"),
        Spacer(1, 36),
        Paragraph("<font color='#60A5FA'><b>N</b></font>  <font color='#FFFFFF'><b>NEXORA</b></font>", ParagraphStyle(name="CHdr", fontName="Helvetica-Bold", fontSize=22, textColor=colors.white)),
        Paragraph("<font color='#94A3B8'>Explore. Analyse. Innovate.</font>", ParagraphStyle(name="CSub", fontName="Helvetica", fontSize=10.5, spaceAfter=72)),
        Paragraph(escape(topic), ParagraphStyle(name="CTitle", fontName="Times-Bold", fontSize=38, leading=44, textColor=colors.white, spaceAfter=14)),
        Paragraph("<i>Structured Research. Verifiable Context. Clear Synthesis.</i>", ParagraphStyle(name="CTag", fontName="Times-Italic", fontSize=14, textColor=colors.HexColor("#BAE6FD"), spaceAfter=140)),
        HRFlowable(width="22%", thickness=2, color=colors.HexColor("#60A5FA"), hAlign="LEFT", spaceAfter=18),
        Paragraph("<b>Prepared By:</b> NEXORA Research Division", ParagraphStyle(name="CMeta", fontName="Helvetica", fontSize=10, textColor=colors.HexColor("#E2E8F0"), spaceAfter=4)),
        Paragraph(f"<b>Date:</b> {datetime.now().strftime('%B %Y')}", ParagraphStyle(name="CMeta2", fontName="Helvetica", fontSize=10, textColor=colors.HexColor("#E2E8F0"))),
        PageBreak(),
        NextPageTemplate("toc"),
        Paragraph("Table of Contents", ParagraphStyle(name="TOCHdr", parent=h1, spaceAfter=6)),
        HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#1D4ED8"), spaceAfter=16),
        toc,
        Spacer(1, 24),
        NextPageTemplate("body"),
        PageBreak(),
    ]

    user_imgs = [img for _, img in extracted]
    for i in range(sections_count):
        sec_title, style_kind = _DECK_SECTIONS[i % len(_DECK_SECTIONS)]
        src_title, para = pool[i % len(pool)] if pool else (topic, f"Reference extract for {topic} is unavailable.")
        heading = f"{i + 1}. {sec_title}" if i < len(_DECK_SECTIONS) else f"{i + 1}. {src_title}"

        story.append(Paragraph(escape(heading), h1))
        story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#1D4ED8"), spaceAfter=10))
        story.append(Paragraph(escape(para[:680]), body))

        if style_kind == "timeline":
            tl_items = [
                (h_item["title"][:16], h_item["summary"][:160])
                for h_item in hits[:4]
            ] or [("Source", f"Primary context for {topic}")]
            story.append(Spacer(1, 6))
            story.append(_TimelineFlowable(tl_items, content_w))
        elif style_kind in ("features", "table"):
            hdr = ["Article", "Key Excerpt"]
            rows = [hdr]
            for h_item in hits[:3]:
                rows.append([h_item["title"][:34], h_item["summary"][:150]])
            if len(rows) == 1:
                rows.append([topic, para[:150]])
            tbl = Table(rows, colWidths=[content_w * 0.32, content_w * 0.68])
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A") if style_kind == "table" else colors.HexColor("#EFF6FF")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white if style_kind == "table" else colors.HexColor("#1E3A8A")),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 9.0),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("PADDING", (0, 0), (-1, -1), 7),
            ]))
            story.append(tbl)
        elif style_kind == "quote":
            first_sent = re.split(r"(?<=[.!?])\s+", para)[0][:220]
            qbox = Table([[Paragraph(escape(f"\"{first_sent}\"  —  {src_title}"), quote_s)]], colWidths=[content_w])
            qbox.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EFF6FF")),
                ("LINEBEFORE", (0, 0), (0, -1), 4, colors.HexColor("#1D4ED8")),
                ("PADDING", (0, 0), (-1, -1), 14),
            ]))
            story.append(Spacer(1, 6))
            story.append(qbox)

        story.append(Spacer(1, 12))
        if user_imgs:
            img_bytes = _rounded_image_bytes(user_imgs[i % len(user_imgs)], 960, 320, radius=22)
            story.append(RLImage(io.BytesIO(img_bytes), width=content_w, height=content_w / 3.0))
        else:
            vis = _make_topic_visual(topic, i)
            if vis:
                story.append(RLImage(io.BytesIO(vis), width=content_w, height=content_w / 3.0))

        if i < sections_count - 1:
            story.append(PageBreak())

    if hits:
        story.append(PageBreak())
        story.append(Paragraph("References", ParagraphStyle(name="RefHdr", parent=h1, spaceAfter=6)))
        story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#1D4ED8"), spaceAfter=12))
        ref_rows = [["#", "Source", "URL"]] + [[str(idx), h_item["title"], h_item["url"]] for idx, h_item in enumerate(hits, 1)]
        rtbl = Table(ref_rows, colWidths=[34, 175, content_w - 209], repeatRows=1)
        rtbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.6),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("PADDING", (0, 0), (-1, -1), 7),
        ]))
        story.append(rtbl)

    story.append(NextPageTemplate("back"))
    story.append(PageBreak())
    story.append(Spacer(1, 130))
    story.append(Paragraph("<font color='#60A5FA'><b>N</b></font>  <font color='#FFFFFF'><b>NEXORA</b></font>", ParagraphStyle(name="BHdr", fontName="Helvetica-Bold", fontSize=28, alignment=1)))
    story.append(Paragraph("Explore. Analyse. Innovate.", ParagraphStyle(name="BSub", fontName="Helvetica", fontSize=11, alignment=1, textColor=colors.HexColor("#CBD5E1"), spaceAfter=48)))
    story.append(Paragraph("Thank You", ParagraphStyle(name="BThk", fontName="Times-Italic", fontSize=34, alignment=1, textColor=colors.white, spaceAfter=10)))
    story.append(Paragraph("For being a part of our journey.", ParagraphStyle(name="BNote", fontName="Helvetica", fontSize=10.5, alignment=1, textColor=colors.HexColor("#94A3B8"))))

    doc.multiBuild(story, canvasmaker=_DeckCanvas)
    return buf.getvalue(), len(hits), cap_note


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
            linear-gradient(180deg, rgba(9, 13, 22, 0.34) 0%, rgba(9, 13, 22, 0.52) 100%),
            url("data:{mime};base64,{b64}") center / cover no-repeat fixed !important;
    }}
    </style>
    """


st.set_page_config(
    page_title="NEXORA",
    page_icon="✦",
    layout="centered",
    initial_sidebar_state="collapsed",
)

if "mob_mode" not in st.session_state:
    st.session_state["mob_mode"] = "XLS"
if "mob_pdf_tpl" not in st.session_state:
    st.session_state["mob_pdf_tpl"] = "Report Deck"
if "mob_chats" not in st.session_state:
    st.session_state["mob_chats"] = {m: [] for m in MODES}
if "mob_settings_notice" not in st.session_state:
    st.session_state["mob_settings_notice"] = False

mode = st.session_state["mob_mode"]
pdf_tpl = st.session_state["mob_pdf_tpl"]
messages = st.session_state["mob_chats"][mode]

st.markdown(_bg_css(), unsafe_allow_html=True)
st.markdown(
    """
    <style>
    .block-container {
        max-width: 560px !important;
        padding: 0.75rem 1rem 6.5rem 1rem !important;
        margin: 0 auto !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
    }
    section[data-testid="stSidebar"] {
        background: rgba(13, 18, 29, 0.94) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.14) !important;
    }
    div[data-testid="stHorizontalBlock"] {
        flex-wrap: nowrap !important;
        gap: 0.45rem !important;
    }
    div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] {
        min-width: 0 !important;
        flex: 1 1 0 !important;
    }
    .nex-hdr {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 0.5rem;
        padding: 0.45rem 0.1rem 0.85rem 0.1rem;
        border-bottom: 1px solid rgba(255, 255, 255, 0.22);
        margin-bottom: 0.9rem;
    }
    .nex-brand {
        font-weight: 800;
        letter-spacing: 0.2em;
        color: #F8FAFC;
        font-size: 1.55rem;
        text-shadow: 0 2px 8px rgba(0, 0, 0, 0.55);
    }
    .nex-pill {
        font-size: 0.76rem;
        padding: 0.2rem 0.7rem;
        border-radius: 999px;
        background: #A8C7FA;
        color: #0B1120;
        font-weight: 700;
    }
    .nex-row-u {
        padding: 0.65rem 0.85rem 0.65rem 0;
        margin-left: auto;
        max-width: 82%;
        text-align: right;
        border-right: 2px solid #60A5FA;
        border-bottom: 1px solid rgba(255, 255, 255, 0.10);
        overflow-wrap: anywhere;
    }
    .nex-row-b {
        padding: 0.7rem 0 0.7rem 0.85rem;
        margin-right: auto;
        max-width: 90%;
        text-align: left;
        border-left: 2px solid #A8C7FA;
        border-bottom: 1px solid rgba(255, 255, 255, 0.10);
        overflow-wrap: anywhere;
    }
    .nex-who-u { font-size: 0.72rem; font-weight: 700; color: #93C5FD; text-transform: uppercase; }
    .nex-who-b { font-size: 0.72rem; font-weight: 700; color: #A8C7FA; text-transform: uppercase; }
    .nex-text-u, .nex-text-b { color: #F8FAFC; font-size: 0.96rem; line-height: 1.55; text-shadow: 0 1px 6px rgba(0,0,0,0.55); }
    .stButton > button, .stDownloadButton > button {
        background: rgba(30, 36, 51, 0.82) !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.24) !important;
        border-radius: 12px !important;
        font-weight: 600 !important;
    }
    div[data-testid="stBottom"], div[data-testid="stBottom"] > div, div[data-testid="stChatInputContainer"] {
        background: transparent !important;
        box-shadow: none !important;
    }
    div[data-testid="stChatInput"] {
        max-width: 560px !important;
        margin: 0 auto !important;
        background: rgba(15, 23, 42, 0.35) !important;
        border: 1px solid rgba(255, 255, 255, 0.30) !important;
        border-radius: 24px !important;
    }
    div[data-testid="stChatInput"] textarea { color: #F8FAFC !important; background: transparent !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### NEXORA")
    side_choice = st.radio("Chat thread", MODES, index=MODES.index(mode))
    if side_choice != mode:
        st.session_state["mob_mode"] = side_choice
        st.rerun()
    if side_choice == "PDF":
        side_tpl = st.selectbox("PDF Layout", PDF_TEMPLATES, index=PDF_TEMPLATES.index(pdf_tpl), key="side_pdf_tpl")
        if side_tpl != pdf_tpl:
            st.session_state["mob_pdf_tpl"] = side_tpl
            st.rerun()
    st.divider()
    if st.button("Clear current chat", use_container_width=True, key="mob_clear"):
        st.session_state["mob_chats"][mode] = []
        st.rerun()
    if st.button("Settings", use_container_width=True, key="mob_settings"):
        st.session_state["mob_settings_notice"] = not st.session_state["mob_settings_notice"]
    if st.session_state["mob_settings_notice"]:
        st.caption("Settings placeholder - nothing wired yet.")

st.markdown(
    f'<div class="nex-hdr">'
    f'<div class="nex-brand">NEXORA <span class="nex-pill">{mode}</span></div>'
    f'<span style="color:#E2E8F0;font-size:0.82rem;">Mobile</span>'
    f'</div>',
    unsafe_allow_html=True,
)

cols = st.columns(3)
for idx, m in enumerate(MODES):
    if cols[idx].button(m, use_container_width=True, key=f"m_mode_{m}"):
        st.session_state["mob_mode"] = m
        st.rerun()

if mode == "PDF":
    picked = st.selectbox("PDF Layout", PDF_TEMPLATES, index=PDF_TEMPLATES.index(pdf_tpl), key="main_pdf_tpl")
    if picked != pdf_tpl:
        st.session_state["mob_pdf_tpl"] = picked
        pdf_tpl = picked

if st.session_state["mob_settings_notice"]:
    st.info("Settings placeholder - nothing wired yet.")

if not messages:
    st.markdown(
        f'<div class="nex-row-b"><div class="nex-who-b">NEXORA</div>'
        f'<div class="nex-text-b">{escape(mode)} mode is ready. Attach files with the paperclip or type a topic.</div></div>',
        unsafe_allow_html=True,
    )
else:
    for i, m in enumerate(messages):
        if m["role"] == "user":
            st.markdown(
                f'<div class="nex-row-u"><div class="nex-who-u">User</div>'
                f'<div class="nex-text-u">{escape(m["text"])}</div></div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                f'<div class="nex-row-b"><div class="nex-who-b">NEXORA</div>'
                f'<div class="nex-text-b">{escape(m["tick"])}</div></div>',
                unsafe_allow_html=True,
            )
            if m.get("bytes"):
                st.download_button(
                    f"Download {m['filename']}",
                    data=m["bytes"],
                    file_name=m["filename"],
                    mime=m["mime"],
                    key=f"dl_mob_{mode}_{i}",
                    use_container_width=True,
                )

try:
    submitted = st.chat_input(
        f"Ask NEXORA ({mode})...",
        accept_file="multiple",
        file_type=["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"],
        key=f"mob_in_{mode}",
    )
    prompt_text = submitted.text if submitted is not None else None
    files = list(submitted.files) if submitted is not None else []
except TypeError:
    prompt_text = st.chat_input(f"Ask NEXORA ({mode})...", key=f"mob_in_{mode}")
    files = []

if prompt_text is not None or files:
    text = (prompt_text or "").strip() or (f"{pdf_tpl} PDF" if mode == "PDF" else f"{mode} request")
    st.session_state["mob_chats"][mode].append({"role": "user", "text": text})

    if mode == "XLS":
        xlsx_bytes, info = build_upi_xlsx(files)
        st.session_state["mob_chats"][mode].append({
            "role": "assistant",
            "tick": f"Packed {info['embedded']} screenshots across {info['dates']} dates.",
            "filename": "upi_transactions.xlsx",
            "bytes": xlsx_bytes if info["embedded"] else None,
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
    elif mode == "DOC":
        doc_bytes, hits_count, cap_note = build_doc_bytes(text, files)
        tick = f"DOC ready ({hits_count} sources)." + (f" {cap_note}" if cap_note else "")
        st.session_state["mob_chats"][mode].append({
            "role": "assistant",
            "tick": tick,
            "filename": "nexora_brief.docx",
            "bytes": doc_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        })
    else:
        pdf_bytes, hits_count, cap_note = build_pdf_bytes(text, files, template=pdf_tpl)
        tick = f"{pdf_tpl} PDF ready ({hits_count} sources)." + (f" {cap_note}" if cap_note else "")
        st.session_state["mob_chats"][mode].append({
            "role": "assistant",
            "tick": tick,
            "filename": "nexora_deck.pdf",
            "bytes": pdf_bytes,
            "mime": "application/pdf",
        })
    st.rerun()
