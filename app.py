   import base64
import csv
import io
import os
import re
import zipfile
from collections import defaultdict
from datetime import datetime
from urllib.parse import quote_plus
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import requests
import streamlit as st
import trafilatura
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    HRFlowable,
    Image as RLImage,
    ListFlowable,
    ListItem,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

try:
    import pytesseract
except Exception:
    pytesseract = None

try:
    import pypdfium2 as pdfium
except Exception:
    pdfium = None

MAX_BYTES = 3 * 1024 * 1024
MAX_IMAGE_BYTES = 12 * 1024 * 1024
TIMEOUT_SEC = 10
DEFAULT_FULL_WORDS = 1800
HEADERS = {"User-Agent": "Nexora/0.7 (https://github.com/amitshettyco90-crypto/nexora)"}

DOC_THEME = {
    "primary": "1E3A8A",
    "accent": "2563EB",
    "dark": "0F172A",
    "muted": "475569",
    "light": "EFF6FF",
    "border": "CBD5E1",
}

SKIP_SECTIONS = {
    "see also", "references", "external links", "further reading",
    "notes", "sources", "bibliography", "citations", "gallery",
    "notes and references", "footnotes", "explanatory notes",
}

MONTHS = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def load_bg_data_uri(path: str = "7eb1de9d2ca2fef07c1c689fa7ccf543.jpg") -> str:
    candidates = [
        path,
        "assets/nexora_bg.png",
        "assets/nexora_bg.jpg",
        "nexora_bg.png",
        "nexora_bg.jpg",
    ]
    chosen = next((p for p in candidates if os.path.exists(p)), "")
    if not chosen:
        return ""
    try:
        with open(chosen, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        mime = "image/png" if chosen.lower().endswith(".png") else "image/jpeg"
        return f"data:{mime};base64,{b64}"
    except Exception:
        return ""


def extract_topic_and_words(prompt: str) -> tuple[str, int]:
    text = prompt.strip()
    target_words = 0

    m_range = re.search(r"\b(\d{2,4})\s*(?:to|-|–)\s*(\d{2,4})\s*words?\b", text, flags=re.I)
    if m_range:
        target_words = min(4000, int(m_range.group(2)))
        text = text.replace(m_range.group(0), " ")
    else:
        m_single = re.search(r"\b(?:in|about|around|of|under|max)?\s*(\d{2,4})\s*words?\b", text, flags=re.I)
        if m_single:
            target_words = min(4000, int(m_single.group(1)))
            text = text.replace(m_single.group(0), " ")

    lead_pattern = re.compile(
        r"^(?:"
        r"ah+|oh+|um+|uh+|hey+|hi+|hello+|yo+|bro+|okay+|ok+|well+|please+|pls+|plz+|"
        r"can\s+you|could\s+you|would\s+you|i\s+want(?:\s+you\s+to)?|i\s+need(?:\s+you\s+to)?|"
        r"make(?:\s+me)?|create(?:\s+me)?|generate(?:\s+me)?|build(?:\s+me)?|give(?:\s+me)?|"
        r"write(?:\s+me)?|prepare(?:\s+me)?|tell\s+me|find|search(?:\s+for)?|"
        r"a|an|the|some|short|long|brief|detailed|good|clean|readable|full|"
        r"pdf|doc|docx|document|word|xls|xlsx|excel|sheet|spreadsheet|report|brief|summary|essay|notes|info|information|topic|article|project|"
        r"on|about|of|for|regarding|me"
        r")\b[\s,.:;-]*",
        flags=re.I,
    )
    prev = None
    while text != prev:
        prev = text
        text = lead_pattern.sub("", text).strip()

    text = re.sub(
        r"\s+(?:please|pls|plz|bro|thanks|thank you|in\s+pdf|as\s+(?:a\s+)?pdf|as\s+(?:a\s+)?doc(?:x)?|as\s+(?:an?\s+)?xls(?:x)?|for\s+me|topic)\s*$",
        "",
        text,
        flags=re.I,
    ).strip(" .,:;?!-")

    text = re.sub(r"\s+", " ", text).strip()
    return (text if text else prompt.strip()), target_words


def pdf_safe_text(text: str) -> str:
    text = re.sub(r"\[\d+\]", "", text)
    replacements = {
        "\u2013": "-", "\u2014": " - ", "\u2018": "'", "\u2019": "'",
        "\u201c": '"', "\u201d": '"', "\u2026": "...", "\u00a0": " ",
        "\u2212": "-", "\u00d7": "x", "\u2022": "-",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = text.encode("latin-1", errors="ignore").decode("latin-1")
    text = re.sub(r"\(\s*[A-Za-z ]*:\s*[,;/\s]*\)", "", text)
    text = re.sub(r"\(\s*\)", "", text)
    text = re.sub(r"\s{2,}", " ", text)
    return text.strip()


def clean_text(text: str) -> str:
    return pdf_safe_text(text)


def extract_urls_from_text(text: str) -> list[str]:
    found = re.findall(r"https?://[^\s\]\)\"\'<>]+", text)
    seen, out = set(), []
    for u in found:
        u = u.rstrip(".,;:")
        if u not in seen:
            seen.add(u)
            out.append(u)
    return out[:6]


def safe_excel(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def parse_wiki_sections(raw_extract: str) -> list[dict]:
    sections, cur_heading, cur_paras = [], "Overview", []
    for line in raw_extract.splitlines():
        s = line.strip()
        if not s:
            continue
        m = re.match(r"^={2,4}\s*(.+?)\s*={2,4}$", s)
        if m:
            if cur_paras and cur_heading.lower() not in SKIP_SECTIONS:
                sections.append({"heading": clean_text(cur_heading), "paragraphs": cur_paras})
            cur_heading = m.group(1).strip()
            cur_paras = []
        else:
            cleaned = clean_text(s)
            if len(cleaned.split()) >= 6:
                cur_paras.append(cleaned)
    if cur_paras and cur_heading.lower() not in SKIP_SECTIONS:
        sections.append({"heading": clean_text(cur_heading), "paragraphs": cur_paras})
    return sections


def trim_sections_to_words(sections: list[dict], max_words: int) -> list[dict]:
    if max_words <= 0:
        return sections
    out, total = [], 0
    for sec in sections:
        if total >= max_words:
            break
        kept = []
        for p in sec["paragraphs"]:
            if total >= max_words:
                break
            pw = len(p.split())
            if total + pw <= max_words:
                kept.append(p)
                total += pw
            else:
                remaining = max_words - total
                if remaining >= 12 or total == 0:
                    sents = re.split(r"(?<=[.!?])\s+", p)
                    buf, bw = [], 0
                    for sent in sents:
                        sw = len(sent.split())
                        if bw == 0 and sw > remaining:
                            buf.append(" ".join(sent.split()[:remaining]).rstrip(".,;:") + ".")
                            bw = remaining
                            break
                        if bw + sw > remaining:
                            break
                        buf.append(sent)
                        bw += sw
                    if buf:
                        kept.append(" ".join(buf))
                        total += bw
                break
        if kept:
            out.append({"heading": sec["heading"], "paragraphs": kept})
    return out


def extract_key_stats(sections: list[dict], max_items: int = 6) -> list[str]:
    stat_hits, seen = [], set()
    stat_re = re.compile(
        r"\b(?:\d+(?:\.\d+)?%|\$[\d,.]+|\d{1,3}(?:,\d{3})+|\d+\s+(?:million|billion|trillion|thousand|countries|nations|states|people|years|kilometres|kilometers|miles))\b",
        flags=re.I,
    )
    for sec in sections:
        for p in sec["paragraphs"]:
            for s in re.split(r"(?<=[.!?])\s+", p):
                s = s.strip()
                if 10 <= len(s.split()) <= 38 and stat_re.search(s):
                    key = s[:50].lower()
                    if key not in seen:
                        seen.add(key)
                        stat_hits.append(s)
                        if len(stat_hits) >= max_items:
                            return stat_hits
    return stat_hits


def fetch_wikipedia_main(topic: str) -> list[dict]:
    try:
        r = requests.get(
            "https://en.wikipedia.org/w/api.php",
            params={"action": "query", "list": "search", "srsearch": topic, "srlimit": 3, "format": "json"},
            headers=HEADERS,
            timeout=TIMEOUT_SEC,
        )
        r.raise_for_status()
        hits = r.json().get("query", {}).get("search", [])
        if not hits:
            return []
        top_title = hits[0].get("title", "")
        pr = requests.get(
            "https://en.wikipedia.org/w/api.php",
            params={"action": "query", "prop": "extracts|info", "explaintext": True, "inprop": "url", "titles": top_title, "format": "json"},
            headers=HEADERS,
            timeout=TIMEOUT_SEC,
        )
        pr.raise_for_status()
        for page in pr.json().get("query", {}).get("pages", {}).values():
            extract = (page.get("extract") or "").strip()
            url = page.get("fullurl") or f"https://en.wikipedia.org/wiki/{quote_plus(top_title.replace(' ', '_'))}"
            sections = parse_wiki_sections(extract)
            if sections:
                total_w = sum(len(p.split()) for sec in sections for p in sec["paragraphs"])
                return [{"title": top_title, "url": url, "ok": True, "sections": sections, "words": total_w}]
    except Exception as e:
        return [{"title": topic, "url": "", "ok": False, "error": str(e)}]
    return []


def extract_page(url: str) -> dict:
    try:
        resp = requests.get(url, timeout=TIMEOUT_SEC, headers=HEADERS, stream=True)
        resp.raise_for_status()
        ct = resp.headers.get("Content-Type", "")
        if "text/html" not in ct.lower():
            return {"title": url, "url": url, "ok": False, "error": f"Unsupported type: {ct}"}
        raw = resp.raw.read(MAX_BYTES + 1, decode_content=True)
        if len(raw) > MAX_BYTES:
            return {"title": url, "url": url, "ok": False, "error": "Page too large (> 3 MB)"}
        html = raw.decode(resp.encoding or "utf-8", errors="replace")
        meta = trafilatura.extract_metadata(html)
        title = clean_text((meta.title if meta and meta.title else url).strip())
        text = trafilatura.extract(html, include_links=False, include_tables=False)
        if not text or len(text.split()) < 25:
            return {"title": title, "url": url, "ok": False, "error": "Very little text found"}
        paras = [clean_text(p) for p in text.splitlines() if len(p.strip().split()) >= 5]
        sections = [{"heading": "Extracted Content", "paragraphs": paras}]
        return {"title": title, "url": url, "ok": True, "sections": sections, "words": sum(len(p.split()) for p in paras)}
    except Exception as e:
        return {"title": url, "url": url, "ok": False, "error": str(e)}


def unpack_uploads(uploaded_files) -> tuple[list[tuple[str, bytes]], list[tuple[str, bytes]], list[str]]:
    images, csvs, notes = [], [], []
    if not uploaded_files:
        return images, csvs, notes

    def handle_one(name: str, data: bytes):
        low = name.lower()
        if low.endswith((".png", ".jpg", ".jpeg", ".webp")):
            images.append((name, data))
        elif low.endswith(".csv"):
            csvs.append((name, data))
        elif low.endswith((".txt", ".md")):
            txt = clean_text(data.decode("utf-8", errors="replace"))
            if txt:
                notes.append(f"{name}: {txt}")

    for f in uploaded_files:
        data = f.getvalue()
        if f.name.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for info in zf.infolist():
                        if info.is_dir() or info.file_size > MAX_IMAGE_BYTES:
                            continue
                        handle_one(info.filename.split("/")[-1], zf.read(info.filename))
            except Exception:
                notes.append(f"Could not read zip archive: {f.name}")
        else:
            handle_one(f.name, data)
    return images, csvs, notes


# ---------- UPI Screenshot OCR -> Excel Grid ----------
def _normalize_date(year: int, month: int, day: int) -> datetime | None:
    if year < 100:
        year += 2000
    try:
        dt = datetime(year, month, day)
        if 2015 <= dt.year <= 2035:
            return dt
    except ValueError:
        return None
    return None


def extract_upi_date(img: Image.Image) -> datetime | None:
    if pytesseract is None:
        return None
    gray = ImageOps.grayscale(img)
    w, h = gray.size
    if max(w, h) < 1100:
        gray = gray.resize((int(w * 1.5), int(h * 1.5)), Image.Resampling.LANCZOS)
    try:
        text = pytesseract.image_to_string(gray, config="--psm 6")
    except Exception:
        return None

    for m in re.finditer(r"\b(\d{1,2})\s+([A-Za-z]{3,9}),?\s+(20\d{2})\b", text):
        month = MONTHS.get(m.group(2).lower())
        if month:
            dt = _normalize_date(int(m.group(3)), month, int(m.group(1)))
            if dt:
                return dt

    for m in re.finditer(r"\b([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(20\d{2})\b", text):
        month = MONTHS.get(m.group(1).lower())
        if month:
            dt = _normalize_date(int(m.group(3)), month, int(m.group(2)))
            if dt:
                return dt

    for m in re.finditer(r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b", text):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        dt = _normalize_date(y, mo, d) or _normalize_date(y, d, mo)
        if dt:
            return dt

    for m in re.finditer(r"\b(20\d{2})[/-](\d{1,2})[/-](\d{1,2})\b", text):
        dt = _normalize_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if dt:
            return dt

    return None


def _open_image_safe(data: bytes) -> Image.Image | None:
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
        return im.convert("RGB")
    except Exception:
        return None


def extract_upi_images(uploaded_files) -> list[tuple[str, Image.Image]]:
    items: list[tuple[str, Image.Image]] = []
    if not uploaded_files:
        return items

    for f in uploaded_files:
        name = getattr(f, "name", "upload")
        data = f.getvalue()
        low = name.lower()

        if low.endswith((".png", ".jpg", ".jpeg", ".webp")):
            im = _open_image_safe(data)
            if im:
                items.append((name, im))
        elif low.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for info in sorted(zf.infolist(), key=lambda x: x.filename.lower()):
                        if info.is_dir() or info.file_size > MAX_IMAGE_BYTES:
                            continue
                        inner = info.filename.split("/")[-1]
                        if inner.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
                            im = _open_image_safe(zf.read(info.filename))
                            if im:
                                items.append((inner, im))
            except Exception:
                continue
        elif low.endswith(".pdf") and pdfium is not None:
            try:
                doc_pdf = pdfium.PdfDocument(data)
                for i in range(len(doc_pdf)):
                    bitmap = doc_pdf[i].render(scale=1.4)
                    items.append((f"{name}_page_{i + 1}.png", bitmap.to_pil().convert("RGB")))
            except Exception:
                continue
    return items


def _make_thumbnail(img: Image.Image, max_w: int = 180, max_h: int = 320) -> tuple[bytes, int, int]:
    thumb = img.copy()
    thumb.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    thumb.save(buf, format="PNG", optimize=True)
    return buf.getvalue(), thumb.width, thumb.height


def build_upi_excel(uploaded_files, max_thumb_w: int = 180, max_thumb_h: int = 320) -> tuple[bytes, dict]:
    images = extract_upi_images(uploaded_files)
    grouped: dict[datetime | None, list[tuple[str, Image.Image]]] = defaultdict(list)
    for name, img in images:
        grouped[extract_upi_date(img)].append((name, img))

    dated_keys = sorted([k for k in grouped.keys() if k is not None])
    ordered_keys: list[datetime | None] = dated_keys + ([None] if grouped.get(None) else [])
    max_cols = max([len(grouped[k]) for k in ordered_keys], default=1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UPI Transactions"
    ws.views.sheetView[0].showGridLines = True

    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    date_font = Font(name="Calibri", size=11, bold=True, color="1E293B")
    num_font = Font(name="Calibri", size=10, color="64748B")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.cell(row=1, column=1, value="").fill = hdr_fill
    ws.cell(row=1, column=1).border = border

    b_hdr = ws.cell(row=1, column=2, value="Date")
    b_hdr.fill, b_hdr.font, b_hdr.border = hdr_fill, hdr_font, border
    b_hdr.alignment = Alignment(horizontal="center", vertical="center")

    for c_idx in range(1, max_cols + 1):
        col = 2 + c_idx
        cell = ws.cell(row=1, column=col, value=f"Screenshot {c_idx}")
        cell.fill, cell.font, cell.border = hdr_fill, hdr_font, border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 16
    col_w = max(28, round(max_thumb_w / 6.8) + 4)
    for col in range(3, 3 + max_cols):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = col_w

    row_h = round(max_thumb_h * 0.78) + 18
    for r_off, key in enumerate(ordered_keys):
        row_num = r_off + 2
        ws.row_dimensions[row_num].height = row_h

        idx_c = ws.cell(row=row_num, column=1, value=r_off + 1)
        idx_c.font, idx_c.border = num_font, border
        idx_c.alignment = Alignment(horizontal="center", vertical="center")

        label = key.strftime("%d/%m/%Y") if key is not None else "Unverified"
        d_c = ws.cell(row=row_num, column=2, value=label)
        d_c.font, d_c.border = date_font, border
        d_c.alignment = Alignment(horizontal="center", vertical="center")

        for s_idx, (_, pil_img) in enumerate(grouped[key]):
            col = 3 + s_idx
            ws.cell(row=row_num, column=col).border = border
            png_bytes, tw, th = _make_thumbnail(pil_img, max_thumb_w, max_thumb_h)
            xl_img = XLImage(io.BytesIO(png_bytes))
            xl_img.width, xl_img.height = tw, th
            ws.add_image(xl_img, f"{openpyxl.utils.get_column_letter(col)}{row_num}")

    ws.freeze_panes = "C2"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), {
        "total_images": len(images),
        "dates_found": len(dated_keys),
        "unverified": len(grouped.get(None, [])),
        "ocr_available": pytesseract is not None,
    }


def build_pdf(title: str, sources: list[dict], sections: list[dict], stats: list[str], images: list[tuple[str, bytes]], notes: list[str]) -> bytes:
    buf = io.BytesIO()
    primary = colors.HexColor(f"#{DOC_THEME['primary']}")
    accent = colors.HexColor(f"#{DOC_THEME['accent']}")
    dark = colors.HexColor(f"#{DOC_THEME['dark']}")
    muted = colors.HexColor(f"#{DOC_THEME['muted']}")
    light = colors.HexColor(f"#{DOC_THEME['light']}")
    border_c = colors.HexColor(f"#{DOC_THEME['border']}")

    def chrome(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(primary)
        canvas.rect(0, h - 8, w, 8, fill=1, stroke=0)
        if doc.page > 1:
            canvas.setFont("Helvetica-Bold", 8.5)
            canvas.setFillColor(muted)
            canvas.drawString(52, h - 32, f"NEXORA  |  {title[:60]}")
        canvas.setStrokeColor(border_c)
        canvas.setLineWidth(0.6)
        canvas.line(52, 42, w - 52, 42)
        canvas.setFont("Helvetica", 8.5)
        canvas.setFillColor(muted)
        canvas.drawString(52, 26, f"Generated {datetime.now().strftime('%d %b %Y')}  •  NEXORA")
        canvas.drawRightString(w - 52, 26, f"Page {doc.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(buf, pagesize=A4, leftMargin=52, rightMargin=52, topMargin=52, bottomMargin=56, title=title)
    base = getSampleStyleSheet()
    s_kick = ParagraphStyle("K", parent=base["Normal"], fontName="Helvetica-Bold", fontSize=9.5, textColor=accent, spaceAfter=6)
    s_title = ParagraphStyle("T", parent=base["Title"], fontName="Helvetica-Bold", fontSize=26, leading=32, textColor=dark, alignment=0, spaceAfter=8)
    s_meta = ParagraphStyle("M", parent=base["Normal"], fontName="Helvetica", fontSize=10.5, textColor=muted, spaceAfter=14)
    s_h1 = ParagraphStyle("H1", parent=base["Heading2"], fontName="Helvetica-Bold", fontSize=16, leading=21, textColor=primary, spaceBefore=16, spaceAfter=7)
    s_body = ParagraphStyle("B", parent=base["Normal"], fontName="Helvetica", fontSize=12, leading=18.5, textColor=dark, spaceAfter=9)
    s_bullet = ParagraphStyle("BL", parent=s_body, fontSize=11.5, leading=17, leftIndent=6, spaceAfter=5)
    s_ref = ParagraphStyle("R", parent=base["Normal"], fontName="Helvetica", fontSize=9.5, leading=14, textColor=muted, spaceAfter=4)

    total_w = sum(len(p.split()) for sec in sections for p in sec["paragraphs"])
    story = [
        Paragraph("NEXORA RESEARCH REPORT", s_kick),
        Paragraph(escape(clean_text(title)), s_title),
        Paragraph(escape(f"{datetime.now().strftime('%d %b %Y')}   •   {len(sections)} section(s)   •   {total_w:,} words"), s_meta),
        HRFlowable(width="100%", thickness=2, color=primary, spaceAfter=14),
    ]

    if stats:
        stat_items = [ListItem(Paragraph(escape(st_line), s_bullet), bulletColor=accent) for st_line in stats]
        box_content = [
            [Paragraph("<b>KEY FACTS &amp; FIGURES</b>", s_kick)],
            [ListFlowable(stat_items, bulletType="bullet", leftIndent=14, bulletFontSize=10)],
        ]
        box = Table(box_content, colWidths=[A4[0] - 104])
        box.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), light),
            ("BOX", (0, 0), (-1, -1), 0.75, border_c),
            ("LINEBEFORE", (0, 0), (0, -1), 3.5, primary),
            ("LEFTPADDING", (0, 0), (-1, -1), 14),
            ("RIGHTPADDING", (0, 0), (-1, -1), 14),
            ("TOPPADDING", (0, 0), (-1, 0), 10),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 2),
            ("TOPPADDING", (0, 1), (-1, 1), 2),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 10),
        ]))
        story.append(box)
        story.append(Spacer(1, 16))

    for i, sec in enumerate(sections, 1):
        story.append(Paragraph(escape(f"{i}. {sec['heading']}"), s_h1))
        story.append(HRFlowable(width="100%", thickness=0.5, color=border_c, spaceAfter=8))
        for p in sec["paragraphs"]:
            story.append(Paragraph(escape(p), s_body))
        story.append(Spacer(1, 6))

    for n in notes:
        story.append(Paragraph("Uploaded Notes", s_h1))
        story.append(Paragraph(escape(n), s_body))

    if images:
        story.append(Paragraph("Attached Images", s_h1))
        for name, data in images:
            try:
                img = RLImage(io.BytesIO(data))
                ratio = img.imageHeight / max(1, img.imageWidth)
                img.drawWidth = 5.8 * inch
                img.drawHeight = min(4.2 * inch, img.drawWidth * ratio)
                story.append(img)
                story.append(Paragraph(escape(name), s_ref))
                story.append(Spacer(1, 10))
            except Exception:
                story.append(Paragraph(escape(f"[Could not embed image: {name}]"), s_ref))

    if sources:
        story.append(Spacer(1, 10))
        story.append(HRFlowable(width="100%", thickness=1, color=border_c, spaceAfter=8))
        story.append(Paragraph("Sources &amp; References", s_h1))
        for i, s in enumerate(sources, 1):
            story.append(Paragraph(escape(f"[{i}] {s['title']} — {s['url']}"), s_ref))

    pdf.build(story, onFirstPage=chrome, onLaterPages=chrome)
    return buf.getvalue()


def build_docx(title: str, sources: list[dict], sections: list[dict], stats: list[str], images: list[tuple[str, bytes]], notes: list[str]) -> bytes:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(12)
    normal.font.color.rgb = hex_to_rgb(DOC_THEME["dark"])
    normal.paragraph_format.line_spacing = 1.35
    normal.paragraph_format.space_after = Pt(8)

    for sec in doc.sections:
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin = Inches(0.8)
        sec.right_margin = Inches(0.8)
        sec.header.paragraphs[0].text = f"NEXORA  |  {title}"
        sec.footer.paragraphs[0].text = f"Generated with Nexora  •  {datetime.now().strftime('%d %b %Y')}"

    tp = doc.add_paragraph()
    tr = tp.add_run(title)
    tr.font.name = "Calibri"
    tr.font.size = Pt(24)
    tr.font.bold = True
    tr.font.color.rgb = hex_to_rgb(DOC_THEME["primary"])

    total_w = sum(len(p.split()) for sec in sections for p in sec["paragraphs"])
    sub = doc.add_paragraph()
    sr = sub.add_run(f"Nexora Research Report  •  {datetime.now().strftime('%d %b %Y')}  •  {len(sections)} section(s)  •  {total_w:,} words")
    sr.font.size = Pt(10.5)
    sr.font.color.rgb = hex_to_rgb(DOC_THEME["muted"])

    if stats:
        hp = doc.add_heading(level=1)
        hr = hp.add_run("Key Facts & Figures")
        hr.font.size = Pt(15)
        hr.font.color.rgb = hex_to_rgb(DOC_THEME["primary"])
        for st_line in stats:
            doc.add_paragraph(st_line, style="List Bullet")

    for i, sec in enumerate(sections, 1):
        hp = doc.add_heading(level=1)
        hr = hp.add_run(f"{i}. {sec['heading']}")
        hr.font.name = "Calibri"
        hr.font.size = Pt(15)
        hr.font.color.rgb = hex_to_rgb(DOC_THEME["primary"])
        for p in sec["paragraphs"]:
            doc.add_paragraph(p)

    for n in notes:
        doc.add_heading("Uploaded Notes", level=1)
        doc.add_paragraph(n)

    if images:
        doc.add_heading("Attached Images", level=1)
        for name, data in images:
            doc.add_picture(io.BytesIO(data), width=Inches(5.6))
            cap = doc.add_paragraph(name)
            cap.runs[0].font.size = Pt(9.5)
            cap.runs[0].font.italic = True

    if sources:
        doc.add_heading("Sources & References", level=1)
        for i, s in enumerate(sources, 1):
            rp = doc.add_paragraph(f"[{i}] {s['title']} — {s['url']}")
            rp.runs[0].font.size = Pt(10)
            rp.runs[0].font.color.rgb = hex_to_rgb(DOC_THEME["muted"])

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_xlsx(title: str, sources: list[dict], sections: list[dict], stats: list[str], csvs: list[tuple[str, bytes]], notes: list[str]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"

    hdr_fill = PatternFill("solid", fgColor=DOC_THEME["primary"])
    zebra_fill = PatternFill("solid", fgColor=DOC_THEME["light"])
    hdr_font = Font(name="Calibri", size=11.5, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color=DOC_THEME["dark"])
    bold_font = Font(name="Calibri", size=11, bold=True, color=DOC_THEME["dark"])
    thin = Side(style="thin", color=DOC_THEME["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = f"NEXORA — {safe_excel(title)}"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=DOC_THEME["primary"])
    ws.merge_cells("A1:C1")
    ws["A2"] = f"Generated: {datetime.now().strftime('%d %b %Y')}"
    ws["A2"].font = Font(name="Calibri", size=10, color=DOC_THEME["muted"])
    ws.merge_cells("A2:C2")

    sr = 4
    for col, h in enumerate(["#", "Section Heading", "Word Count"], 1):
        c = ws.cell(row=sr, column=col, value=h)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center" if col in (1, 3) else "left", vertical="center")
    ws.row_dimensions[sr].height = 25

    for idx, sec in enumerate(sections, 1):
        r = sr + idx
        wc = sum(len(p.split()) for p in sec["paragraphs"])
        for col, v in enumerate([idx, safe_excel(sec["heading"]), wc], 1):
            c = ws.cell(row=r, column=col, value=v)
            c.font, c.border = body_font, border
            if idx % 2 == 0:
                c.fill = zebra_fill
            c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if col == 3 else "left")
            if col == 3:
                c.number_format = "#,##0"

    tr = sr + len(sections) + 1
    ws.cell(row=tr, column=2, value="Total Words").font = bold_font
    ws.cell(row=tr, column=3, value=f"=SUM(C{sr+1}:C{tr-1})" if sections else 0).font = bold_font
    ws.cell(row=tr, column=3).number_format = "#,##0"
    for col in range(1, 4):
        ws.cell(row=tr, column=col).fill = zebra_fill
        ws.cell(row=tr, column=col).border = border

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 16
    ws.freeze_panes = f"A{sr+1}"
    if sections:
        ws.auto_filter.ref = f"A{sr}:C{sr+len(sections)}"

    if stats:
        ws_st = wb.create_sheet("Key Facts & Stats")
        for col, h in enumerate(["#", "Fact / Statistic"], 1):
            c = ws_st.cell(row=1, column=col, value=h)
            c.fill, c.font, c.border = hdr_fill, hdr_font, border
        for i, line in enumerate(stats, 1):
            ws_st.cell(row=i + 1, column=1, value=i).border = border
            c = ws_st.cell(row=i + 1, column=2, value=safe_excel(line))
            c.font, c.border = body_font, border
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws_st.column_dimensions["A"].width = 6
        ws_st.column_dimensions["B"].width = 90
        ws_st.freeze_panes = "A2"

    if sections or notes:
        ws2 = wb.create_sheet("Content")
        for col, h in enumerate(["#", "Section", "Content"], 1):
            c = ws2.cell(row=1, column=col, value=h)
            c.fill, c.font, c.border = hdr_fill, hdr_font, border
        r_idx = 2
        for i, sec in enumerate(sections, 1):
            body = "\n\n".join(sec["paragraphs"])
            for col, v in enumerate([i, safe_excel(sec["heading"]), safe_excel(body)], 1):
                c = ws2.cell(row=r_idx, column=col, value=v)
                c.font, c.border = body_font, border
                c.alignment = Alignment(wrap_text=True, vertical="top")
            r_idx += 1
        for n in notes:
            for col, v in enumerate(["Note", "Uploaded File", safe_excel(n)], 1):
                c = ws2.cell(row=r_idx, column=col, value=v)
                c.font, c.border = body_font, border
                c.alignment = Alignment(wrap_text=True, vertical="top")
            r_idx += 1
        ws2.column_dimensions["A"].width = 8
        ws2.column_dimensions["B"].width = 30
        ws2.column_dimensions["C"].width = 90
        ws2.freeze_panes = "A2"

    for idx, (fname, data) in enumerate(csvs, 1):
        sname = re.sub(r"[\\/*?:\[\]]", "_", fname.rsplit(".", 1)[0])[:28] or f"CSV_{idx}"
        wsc = wb.create_sheet(sname)
        for r_i, row in enumerate(csv.reader(io.StringIO(data.decode("utf-8", errors="replace"))), 1):
            for c_i, val in enumerate(row, 1):
                cell = wsc.cell(row=r_i, column=c_i, value=safe_excel(val))
                cell.border = border
                if r_i == 1:
                    cell.fill, cell.font = hdr_fill, hdr_font
                else:
                    cell.font = body_font
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------- Cosmic UI ----------
st.set_page_config(page_title="NEXORA", page_icon="✦", layout="centered")

bg_uri = load_bg_data_uri()
bg_layer = f'url("{bg_uri}") center / cover no-repeat fixed,' if bg_uri else ""

st.markdown(
    f"""
    <style>
    html, body, .stApp, .nex-hero, .nex-hero-title, .nex-brand, .nex-feat, .nex-msg, div[data-testid="stForm"] {{
        writing-mode: horizontal-tb !important;
        text-orientation: mixed !important;
        transform: none !important;
    }}
    .stApp {{
        background:
            linear-gradient(180deg, rgba(3, 7, 18, 0.72) 0%, rgba(5, 13, 36, 0.82) 55%, rgba(2, 5, 15, 0.94) 100%),
            {bg_layer}
            radial-gradient(ellipse at 50% 35%, rgba(56, 189, 248, 0.16), transparent 60%),
            linear-gradient(165deg, #000000 0%, #050b1f 55%, #09132e 100%);
        color: #F8FAFC;
    }}
    .block-container {{
        width: 100% !important;
        max-width: 920px !important;
        margin: 0 auto !important;
        padding: 1.25rem 1.25rem 3rem 1.25rem !important;
    }}
    .nex-brand {{
        display: flex;
        align-items: center;
        gap: 0.65rem;
        font-weight: 700;
        letter-spacing: 0.2em;
        color: #FFFFFF;
        font-size: 1.05rem;
    }}
    .nex-brand-mark {{
        width: 30px;
        height: 30px;
        border-radius: 8px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        background: rgba(37, 99, 235, 0.25);
        border: 1px solid rgba(147, 197, 253, 0.45);
        box-shadow: 0 0 18px rgba(59, 130, 246, 0.45);
        font-style: italic;
        font-size: 1rem;
    }}
    .nex-status-pill {{
        padding: 0.38rem 0.9rem;
        border-radius: 999px;
        background: rgba(15, 23, 42, 0.75);
        border: 1px solid rgba(125, 211, 252, 0.35);
        color: #E2E8F0;
        font-size: 0.82rem;
        font-weight: 600;
        white-space: nowrap;
        box-shadow: 0 0 16px rgba(37, 99, 235, 0.22);
    }}
    .nex-hero {{
        text-align: center;
        padding: 0.75rem 0 1.4rem 0;
    }}
    .nex-kicker {{
        font-size: 0.76rem;
        letter-spacing: 0.34em;
        color: #CBD5E1;
        text-transform: uppercase;
        margin-bottom: 0.45rem;
    }}
    .nex-hero-title {{
        font-family: Georgia, "Times New Roman", serif;
        font-size: clamp(2.2rem, 5vw, 3.8rem);
        font-weight: 500;
        letter-spacing: 0.14em;
        line-height: 1.1;
        color: #FFFFFF;
        text-shadow: 0 0 28px rgba(96, 165, 250, 0.6), 0 4px 24px rgba(0, 0, 0, 0.85);
        margin: 0;
    }}
    .nex-subbar {{
        margin-top: 0.65rem;
        font-size: 0.92rem;
        letter-spacing: 0.16em;
        color: #DBEAFE;
    }}
    .nex-tagline {{
        margin-top: 0.75rem;
        font-family: Georgia, "Times New Roman", serif;
        font-style: italic;
        font-size: 1.25rem;
        color: #E2E8F0;
        text-shadow: 0 0 14px rgba(59, 130, 246, 0.45);
    }}
    .nex-drop-hint {{
        border: 1.5px dashed rgba(147, 197, 253, 0.42);
        border-radius: 16px;
        background: rgba(9, 18, 42, 0.66);
        padding: 0.95rem 1.1rem;
        text-align: center;
        color: #E2E8F0;
        margin: 0.65rem 0 0.85rem 0;
    }}
    .nex-drop-hint small {{
        display: block;
        color: #94A3B8;
        margin-top: 0.15rem;
    }}
    .nex-features {{
        display: grid;
        grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 0.75rem;
        margin-top: 1.25rem;
    }}
    @media (max-width: 768px) {{
        .block-container {{
            max-width: 100% !important;
            padding: 0.85rem 0.75rem 2.2rem 0.75rem !important;
        }}
        .nex-features {{
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }}
    }}
    .nex-feat {{
        background: rgba(8, 16, 38, 0.76);
        border: 1px solid rgba(147, 197, 253, 0.25);
        border-radius: 14px;
        padding: 0.85rem 0.65rem;
        text-align: center;
        backdrop-filter: blur(8px);
    }}
    .nex-feat-icon {{ font-size: 1.25rem; margin-bottom: 0.3rem; }}
    .nex-feat-title {{ font-size: 0.86rem; font-weight: 700; color: #FFFFFF; }}
    .nex-feat-desc {{ font-size: 0.74rem; color: #94A3B8; margin-top: 0.2rem; line-height: 1.25; }}
    .nex-msg {{
        background: rgba(10, 20, 46, 0.82);
        border: 1px solid rgba(147, 197, 253, 0.28);
        border-radius: 16px;
        padding: 0.9rem 1.05rem;
        margin-bottom: 0.75rem;
        color: #F8FAFC;
    }}
    .nex-msg-user {{
        background: rgba(30, 58, 138, 0.55);
        border-color: rgba(147, 197, 253, 0.45);
    }}
    .nex-footer {{
        text-align: center;
        margin-top: 1.6rem;
        font-size: 0.75rem;
        letter-spacing: 0.28em;
        color: #94A3B8;
        text-transform: uppercase;
    }}
    div[data-testid="stForm"] {{
        width: 100% !important;
        box-sizing: border-box !important;
        background: rgba(10, 22, 52, 0.74);
        border: 1px solid rgba(125, 211, 252, 0.45);
        border-radius: 20px;
        padding: 1rem 1.1rem 0.85rem 1.1rem;
        box-shadow: 0 0 28px rgba(37, 99, 235, 0.28), inset 0 0 18px rgba(96, 165, 250, 0.12);
    }}
    div[data-testid="stForm"] textarea {{
        width: 100% !important;
        min-height: 96px !important;
        resize: vertical !important;
    }}
    div[data-testid="stFormSubmitButton"] > button[kind="primary"] {{
        width: 100%;
        border-radius: 999px !important;
        padding: 0.72rem 1.2rem !important;
        font-size: 1.05rem !important;
        font-weight: 700 !important;
        background: linear-gradient(90deg, #1d4ed8 0%, #3b82f6 50%, #1d4ed8 100%) !important;
        border: 1px solid rgba(191, 219, 254, 0.65) !important;
        box-shadow: 0 0 24px rgba(59, 130, 246, 0.55) !important;
    }}
    div.stDownloadButton > button {{
        border-radius: 14px !important;
        font-weight: 700 !important;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------- Session & Auth ----------
if "chats" not in st.session_state:
    st.session_state["chats"] = {"PDF": [], "DOC": [], "XLS": []}
if "format_choice" not in st.session_state:
    st.session_state["format_choice"] = "PDF"
if "show_uploader" not in st.session_state:
    st.session_state["show_uploader"] = False
if "show_about" not in st.session_state:
    st.session_state["show_about"] = False

is_logged_in = False
user_email = ""
user_name = ""
oauth_ready = False
try:
    user_obj = getattr(st, "user", None)
    if user_obj is not None:
        is_logged_in = bool(getattr(user_obj, "is_logged_in", False))
        user_email = getattr(user_obj, "email", "") or ""
        user_name = getattr(user_obj, "name", "") or user_email
        oauth_ready = hasattr(st, "login")
except Exception:
    is_logged_in = False

status_text = f"Signed in • {user_email or 'Unlimited'}" if is_logged_in else "Unlimited • Auth paused"

# ---------- Top Bar ----------
c_brand, c_pill, c_menu = st.columns([5.2, 3.1, 1.4], vertical_alignment="center")
with c_brand:
    st.markdown(
        '<div class="nex-brand"><span class="nex-brand-mark">N</span><span>NEXORA</span></div>',
        unsafe_allow_html=True,
    )
with c_pill:
    st.markdown(f'<div class="nex-status-pill">⚡ {escape(status_text)}</div>', unsafe_allow_html=True)
with c_menu:
    with st.popover("☰", use_container_width=True):
        st.markdown("**Document Format**")
        picked = st.radio(
            "Document Format",
            ["PDF", "DOC", "XLS"],
            index=["PDF", "DOC", "XLS"].index(st.session_state["format_choice"]),
            format_func=lambda x: {
                "PDF": "📕 PDF (.pdf)",
                "DOC": "📘 Word (.docx)",
                "XLS": "📗 Excel (.xlsx)",
            }[x],
            label_visibility="collapsed",
        )
        st.session_state["format_choice"] = picked

        st.divider()
        st.caption("Free limit temporarily disabled while debugging Google login.")
        if is_logged_in:
            st.caption(f"Account: {user_email or user_name}")
            if st.button("Sign out", use_container_width=True):
                st.logout()
        else:
            if st.button("🔐 Sign in with Google", use_container_width=True, type="primary"):
                if oauth_ready:
                    st.login()
                else:
                    st.warning("Configure Authlib>=1.3.2 and [auth] Secrets.")

        if st.button("ℹ️ About NEXORA", use_container_width=True):
            st.session_state["show_about"] = not st.session_state["show_about"]
        if st.button("🗑️ Clear chat", use_container_width=True):
            st.session_state["chats"][st.session_state["format_choice"]] = []
            st.rerun()

section = st.session_state["format_choice"]

# ---------- Hero ----------
st.markdown(
    """
    <div class="nex-hero">
        <div class="nex-kicker">Research to Reality</div>
        <h1 class="nex-hero-title">NEXØRA</h1>
        <div class="nex-subbar">Search &nbsp;•&nbsp; Research &nbsp;•&nbsp; Generate</div>
        <div class="nex-tagline">Turn any topic into professional documents.</div>
    </div>
    """,
    unsafe_allow_html=True,
)

if st.session_state["show_about"]:
    st.markdown(
        '<div class="nex-msg"><b>About NEXORA:</b> Researches topics via Wikipedia or URLs, exports <b>PDF</b>, <b>DOCX</b>, and <b>XLSX</b>, and can group UPI screenshots by date into Excel sheets.</div>',
        unsafe_allow_html=True,
    )

# ---------- Chat / Downloads ----------
history = st.session_state["chats"][section]
for idx, item in enumerate(history):
    if item["role"] == "user":
        st.markdown(f'<div class="nex-msg nex-msg-user"><b>You:</b> {escape(item["text"])}</div>', unsafe_allow_html=True)
    else:
        st.markdown(f'<div class="nex-msg"><b>NEXORA:</b> {escape(item["summary"])}</div>', unsafe_allow_html=True)
        st.download_button(
            label=f"⬇️ Download {item['filename']}",
            data=item["file_bytes"],
            file_name=item["filename"],
            mime=item["mime"],
            key=f"dl_{section}_{idx}",
            use_container_width=True,
        )

# ---------- Composer Form ----------
with st.form(key=f"composer_{section}", clear_on_submit=True):
    user_msg = st.text_area(
        "Prompt",
        height=92,
        placeholder='✦ Ask naturally — e.g. "make me a pdf on World War 2" or upload a ZIP/PDF of UPI screenshots in XLS mode.',
        label_visibility="collapsed",
    )
    c_attach, c_fmt = st.columns([2.4, 7.6], vertical_alignment="center")
    with c_attach:
        toggle_upload = st.form_submit_button("📎 Attach", use_container_width=True)
    with c_fmt:
        st.caption(f"Format: **{section}** • Press Send to generate")
    send_clicked = st.form_submit_button("✦  Send  →", type="primary", use_container_width=True)

if toggle_upload:
    st.session_state["show_uploader"] = not st.session_state["show_uploader"]
    st.rerun()

# ---------- Optional Uploader ----------
uploaded = []
upi_mode = False
if st.session_state["show_uploader"]:
    st.markdown(
        '<div class="nex-drop-hint">☁️ <b>Upload files (images, CSV, TXT, MD, PDF, ZIP)</b><small>Optional • Supports UPI screenshot ZIP/PDF grouping in XLS</small></div>',
        unsafe_allow_html=True,
    )
    uploaded = st.file_uploader(
        "Upload files",
        type=["png", "jpg", "jpeg", "webp", "csv", "txt", "md", "pdf", "zip"],
        accept_multiple_files=True,
        key=f"upl_{section}",
        label_visibility="collapsed",
    )
    if section == "XLS" and uploaded:
        upi_mode = st.checkbox("Group uploaded screenshots by UPI date (Date | Screenshot 1..N)", value=True)

# ---------- Generation Handler ----------
if send_clicked:
    if not user_msg.strip() and not uploaded:
        st.warning("Enter a topic or click 📎 Attach to add files first.")
    else:
        prompt_text = user_msg.strip() or "Uploaded Files Report"
        st.session_state["chats"][section].append({"role": "user", "text": prompt_text})

        if section == "XLS" and uploaded and (upi_mode or any(f.name.lower().endswith(".zip") for f in uploaded)):
            with st.status("Reading UPI screenshot dates and building Excel grid...", expanded=False) as status:
                fbytes, info = build_upi_excel(uploaded)
                status.update(label="Done!", state="complete")
            fname = "upi_transactions.xlsx"
            mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ocr_note = "" if info["ocr_available"] else " (install tesseract-ocr + pytesseract for auto-dates)"
            summary = (
                f"Created {fname} from {info['total_images']} screenshot(s) "
                f"({info['dates_found']} date group(s), {info['unverified']} unverified){ocr_note}."
            )
            st.session_state["chats"][section].append({
                "role": "assistant",
                "summary": summary,
                "filename": fname,
                "file_bytes": fbytes,
                "mime": mime,
            })
            st.session_state["show_uploader"] = False
            st.rerun()

        images, csvs, notes = unpack_uploads(uploaded)
        urls = extract_urls_from_text(prompt_text)
        no_url_prompt = re.sub(r"https?://\S+", "", prompt_text).strip()
        clean_topic, requested_words = extract_topic_and_words(no_url_prompt or "Research Report")
        target_words = requested_words if requested_words > 0 else DEFAULT_FULL_WORDS

        sources, all_sections = [], []
        with st.status(f"NEXORA is researching '{clean_topic}'...", expanded=False) as status:
            if urls:
                for u in urls:
                    r = extract_page(u)
                    if r["ok"]:
                        sources.append(r)
                        all_sections.extend(r["sections"])
            elif clean_topic and clean_topic != "Uploaded Files Report":
                for r in fetch_wikipedia_main(clean_topic):
                    if r["ok"]:
                        sources.append(r)
                        all_sections.extend(r["sections"])

            final_title = sources[0]["title"] if (sources and len(sources) == 1) else clean_topic
            trimmed_sections = trim_sections_to_words(all_sections, target_words)
            stats = extract_key_stats(all_sections, max_items=6) if target_words >= 400 else []

            slug = re.sub(r"[^a-z0-9]+", "_", final_title.lower()).strip("_") or "nexora_report"
            if section == "PDF":
                fbytes = build_pdf(final_title, sources, trimmed_sections, stats, images, notes)
                fname, mime = f"{slug}.pdf", "application/pdf"
            elif section == "DOC":
                fbytes = build_docx(final_title, sources, trimmed_sections, stats, images, notes)
                fname, mime = f"{slug}.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            else:
                fbytes = build_xlsx(final_title, sources, trimmed_sections, stats, csvs, notes)
                fname, mime = f"{slug}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            status.update(label="Done!", state="complete")

        total_w = sum(len(p.split()) for sec in trimmed_sections for p in sec["paragraphs"])
        mode_note = f"{requested_words}-word target" if requested_words > 0 else "full multi-page report"
        summary = f"Created {fname} titled '{final_title}' ({total_w:,} words, {len(trimmed_sections)} sections, {mode_note})."
        st.session_state["chats"][section].append({
            "role": "assistant",
            "summary": summary,
            "filename": fname,
            "file_bytes": fbytes,
            "mime": mime,
        })
        st.session_state["show_uploader"] = False
        st.rerun()

# ---------- Feature Cards & Footer ----------
st.markdown(
    """
    <div class="nex-features">
        <div class="nex-feat">
            <div class="nex-feat-icon">⚡</div>
            <div class="nex-feat-title">Fast &amp; Smart</div>
            <div class="nex-feat-desc">Structured research instantly</div>
        </div>
        <div class="nex-feat">
            <div class="nex-feat-icon">🛡️</div>
            <div class="nex-feat-title">Trusted Sources</div>
            <div class="nex-feat-desc">Citations &amp; extracted text</div>
        </div>
        <div class="nex-feat">
            <div class="nex-feat-icon">📄</div>
            <div class="nex-feat-title">Multiple Formats</div>
            <div class="nex-feat-desc">PDF, Word &amp; Excel</div>
        </div>
        <div class="nex-feat">
            <div class="nex-feat-icon">💻</div>
            <div class="nex-feat-title">Session Exports</div>
            <div class="nex-feat-desc">Direct browser downloads</div>
        </div>
    </div>
    <div class="nex-footer">Powered by Nexora</div>
    """,
    unsafe_allow_html=True,
)
