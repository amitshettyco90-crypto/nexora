import base64
import csv
import glob
import hashlib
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
import streamlit.components.v1 as components
import trafilatura
from docx import Document
from docx.shared import Inches, RGBColor
from PIL import Image, ImageOps
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import HRFlowable, Image as RLImage, Paragraph, SimpleDocTemplate, Spacer

try:
    import pytesseract
except Exception:
    pytesseract = None

try:
    import pypdfium2 as pdfium
except Exception:
    pdfium = None

MAX_BYTES = 3 * 1024 * 1024
MAX_IMAGE_BYTES = 15 * 1024 * 1024
TIMEOUT_SEC = 10
DEFAULT_FULL_WORDS = 1800
HEADERS = {"User-Agent": "Nexora/1.0 (https://github.com/amitshettyco90-crypto/nexora)"}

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
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
    "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}

FORMAT_META = {
    "XLS": ("Excel", "(.xlsx)", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "xlsx", "#16A34A"),
    "PDF": ("PDF", "(.pdf)", "application/pdf", "pdf", "#DC2626"),
    "DOC": ("Word", "(.docx)", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "docx", "#2563EB"),
}


def load_image_uri() -> str:
    candidates = [
        "4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg",
        "assets/4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg",
        "4f0149c8c6cd312cc01daaa908814d49.jpeg",
        "4f0149c8c6cd312cc01daaa908814d49.jpg",
        "1000037559.jpg",
        "assets/1000037559.jpg",
        "b69b9a52-8626-40aa-8955-5f69b74c01dd.jpg",
        "b69b9a52-8626-40aa-8955-5f69b74c01dd.jpeg",
        "b69b9a52-8626-40aa-8955-5f69b74c01dd.png",
        "assets/nexora_bg.png",
        "assets/nexora_bg.jpg",
        "7eb1de9d2ca2fef07c1c689fa7ccf543.jpg",
    ]
    chosen = next((p for p in candidates if os.path.exists(p)), "")
    if not chosen:
        matches = sorted(
            glob.glob("4f0149c8c6cd312cc01daaa908814d49*")
            or glob.glob("1000037559*")
            or glob.glob("b69b9a52-8626-40aa-8955-5f69b74c01dd*")
        )
        chosen = matches[0] if matches else ""
    if not chosen:
        return ""
    try:
        with open(chosen, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        ext = os.path.splitext(chosen)[1].lower()
        mime = "image/png" if ext == ".png" else ("image/webp" if ext == ".webp" else "image/jpeg")
        return f"data:{mime};base64,{b64}"
    except Exception:
        return ""


def clean_text(text: str) -> str:
    text = re.sub(r"\[\d+\]", "", text or "")
    replacements = {
        "\u2013": "-", "\u2014": " - ", "\u2018": "'", "\u2019": "'",
        "\u201c": '"', "\u201d": '"', "\u2026": "...", "\u00a0": " ",
        "\u2212": "-", "\u00d7": "x", "\u2022": "-",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = text.encode("latin-1", errors="ignore").decode("latin-1")
    return re.sub(r"\s{2,}", " ", text).strip()


def safe_excel(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def extract_topic_and_words(prompt: str) -> tuple[str, int]:
    text = (prompt or "").strip()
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
    text = re.sub(r"\s+", " ", text).strip(" .,:;?!-")
    return (text or "Research Report"), target_words


def extract_urls_from_text(text: str) -> list[str]:
    found = re.findall(r"https?://[^\s\]\)\"'<>]+", text or "")
    seen, out = set(), []
    for u in found:
        u = u.rstrip(".,;:")
        if u not in seen:
            seen.add(u)
            out.append(u)
    return out[:6]


def parse_wiki_sections(raw_extract: str) -> list[dict]:
    sections, cur_heading, cur_paras = [], "Overview", []
    for line in (raw_extract or "").splitlines():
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
                rem = max(0, max_words - total)
                if rem >= 12:
                    kept.append(" ".join(p.split()[:rem]).rstrip(".,;:") + ".")
                    total += rem
                break
        if kept:
            out.append({"heading": sec["heading"], "paragraphs": kept})
    return out


def fetch_wikipedia_main(topic: str) -> list[dict]:
    try:
        r = requests.get(
            "https://en.wikipedia.org/w/api.php",
            params={"action": "query", "list": "search", "srsearch": topic, "srlimit": 2, "format": "json"},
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
            sections = parse_wiki_sections((page.get("extract") or "").strip())
            if sections:
                url = page.get("fullurl") or f"https://en.wikipedia.org/wiki/{quote_plus(top_title.replace(' ', '_'))}"
                return [{"title": top_title, "url": url, "ok": True, "sections": sections}]
    except Exception:
        return []
    return []


def extract_page(url: str) -> dict:
    try:
        resp = requests.get(url, timeout=TIMEOUT_SEC, headers=HEADERS, stream=True)
        resp.raise_for_status()
        if "text/html" not in resp.headers.get("Content-Type", "").lower():
            return {"ok": False}
        raw = resp.raw.read(MAX_BYTES + 1, decode_content=True)
        if len(raw) > MAX_BYTES:
            return {"ok": False}
        html = raw.decode(resp.encoding or "utf-8", errors="replace")
        meta = trafilatura.extract_metadata(html)
        title = clean_text((meta.title if meta and meta.title else url).strip())
        text = trafilatura.extract(html, include_links=False, include_tables=False) or ""
        paras = [clean_text(p) for p in text.splitlines() if len(p.strip().split()) >= 5]
        if not paras:
            return {"ok": False}
        return {"title": title, "url": url, "ok": True, "sections": [{"heading": "Extracted Content", "paragraphs": paras}]}
    except Exception:
        return {"ok": False}


def _normalize_date(year: int, month: int, day: int) -> datetime | None:
    if year < 100:
        year += 2000
    try:
        dt = datetime(year, month, day)
        return dt if 2015 <= dt.year <= 2035 else None
    except ValueError:
        return None


def _parse_date_from_string(text: str) -> datetime | None:
    if not text:
        return None
    for m in re.finditer(r"\b(\d{1,2})\s+([A-Za-z]{3,9}),?\s+(20\d{2})\b", text):
        month = MONTHS.get(m.group(2).lower())
        if month:
            dt = _normalize_date(int(m.group(3)), month, int(m.group(1)))
            if dt:
                return dt
    for m in re.finditer(r"\b(20\d{2})[-_](\d{1,2})[-_](\d{1,2})\b", text):
        dt = _normalize_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if dt:
            return dt
    for m in re.finditer(r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b", text):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        dt = _normalize_date(y, mo, d) or _normalize_date(y, d, mo)
        if dt:
            return dt
    return None


def extract_upi_date(img: Image.Image, fallback_name: str = "") -> tuple[datetime | None, str]:
    if pytesseract is not None:
        gray = ImageOps.grayscale(img)
        w, h = gray.size
        if max(w, h) < 1200:
            gray = gray.resize((int(w * 1.5), int(h * 1.5)), Image.Resampling.LANCZOS)
        try:
            text = pytesseract.image_to_string(gray, config="--psm 6")
            dt = _parse_date_from_string(text)
            if dt:
                return dt, "OCR"
        except Exception:
            pass
    dt_name = _parse_date_from_string(fallback_name)
    if dt_name:
        return dt_name, "Filename"
    return None, "Unverified"


def _render_pdf_pages(data: bytes, name: str, scale: float = 1.6) -> tuple[list[tuple[str, Image.Image, str]], list[str]]:
    out, errs = [], []
    if pdfium is None:
        return out, [f"{name}: pypdfium2 not installed"]
    try:
        doc_pdf = pdfium.PdfDocument(data)
        for i in range(len(doc_pdf)):
            pil = doc_pdf[i].render(scale=scale).to_pil().convert("RGB")
            out.append((f"{name} [page {i + 1}]", pil, "PDF Page"))
    except Exception as e:
        errs.append(f"{name}: PDF render error ({e})")
    return out, errs


def _snapshot_uploads(uploaded_files) -> tuple[tuple[str, bytes], ...]:
    snap = []
    for f in uploaded_files or []:
        name = getattr(f, "name", "upload")
        data = f.getvalue()
        snap.append((name, data))
    return tuple(snap)


@st.cache_data(show_spinner=False)
def _cached_extract_payload(snapshot: tuple[tuple[str, bytes], ...]):
    extracted_pngs = []
    manifest = []
    errors = []

    def inspect_blob(label: str, raw: bytes, source_kind: str):
        low = label.lower()
        if low.endswith((".png", ".jpg", ".jpeg", ".webp")):
            try:
                im = Image.open(io.BytesIO(raw))
                im.load()
                rgb = im.convert("RGB")
                buf = io.BytesIO()
                rgb.save(buf, format="PNG", optimize=True)
                extracted_pngs.append((label, buf.getvalue(), source_kind))
                manifest.append({"source": label, "type": source_kind, "status": "Extracted", "size": f"{rgb.width}x{rgb.height}"})
            except Exception as e:
                errors.append(f"{label}: image read failed ({e})")
                manifest.append({"source": label, "type": source_kind, "status": "Failed", "size": "-"})
        elif low.endswith(".pdf"):
            pages, p_errs = _render_pdf_pages(raw, label)
            errors.extend(p_errs)
            if pages:
                for p_label, rgb, p_kind in pages:
                    buf = io.BytesIO()
                    rgb.save(buf, format="PNG", optimize=True)
                    extracted_pngs.append((p_label, buf.getvalue(), p_kind))
                    manifest.append({"source": p_label, "type": p_kind, "status": "Extracted", "size": f"{rgb.width}x{rgb.height}"})
            else:
                manifest.append({"source": label, "type": "PDF", "status": "Failed", "size": "-"})
        elif low.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    infos = sorted(zf.infolist(), key=lambda x: x.filename.lower())
                    for info in infos:
                        if info.is_dir():
                            continue
                        if info.file_size > MAX_IMAGE_BYTES:
                            errors.append(f"{info.filename}: skipped (too large)")
                            continue
                        inner = info.filename.split("/")[-1]
                        inspect_blob(f"{label}/{inner}", zf.read(info.filename), "ZIP Entry")
            except Exception as e:
                errors.append(f"{label}: zip open failed ({e})")

    for name, data in snapshot:
        low = name.lower()
        if low.endswith((".png", ".jpg", ".jpeg", ".webp", ".pdf", ".zip")):
            inspect_blob(name, data, "Upload")

    return extracted_pngs, manifest, errors


def analyze_and_extract_media(uploaded_files):
    snap = _snapshot_uploads(uploaded_files)
    png_items, manifest, errors = _cached_extract_payload(snap)
    extracted = []
    for label, png_bytes, kind in png_items:
        im = Image.open(io.BytesIO(png_bytes))
        im.load()
        extracted.append((label, im.convert("RGB"), kind))
    return extracted, manifest, errors


def unpack_uploads(uploaded_files):
    images, csvs, notes = [], [], []
    if not uploaded_files:
        return images, csvs, notes

    extracted, _, errs = analyze_and_extract_media(uploaded_files)
    for label, rgb, _ in extracted:
        b = io.BytesIO()
        rgb.save(b, format="PNG")
        images.append((label, b.getvalue()))
    notes.extend(errs)

    for f in uploaded_files:
        name = getattr(f, "name", "upload")
        data = f.getvalue()
        low = name.lower()
        if low.endswith(".csv"):
            csvs.append((name, data))
        elif low.endswith((".txt", ".md")):
            txt = clean_text(data.decode("utf-8", errors="replace"))
            if txt:
                notes.append(f"{name}: {txt}")
    return images, csvs, notes


def _snapshot_digest(snapshot: tuple[tuple[str, bytes], ...]) -> str:
    h = hashlib.sha256()
    for name, data in snapshot:
        h.update(name.encode("utf-8", errors="replace"))
        h.update(str(len(data)).encode("ascii"))
        h.update(hashlib.sha256(data).digest())
    return h.hexdigest()


@st.cache_data(show_spinner=False)
def _cached_upi_excel(digest: str, snapshot: tuple[tuple[str, bytes], ...], max_w: int = 180, max_h: int = 320):
    _ = digest
    png_items, manifest, errors = _cached_extract_payload(snapshot)
    items = []
    for label, png_bytes, kind in png_items:
        im = Image.open(io.BytesIO(png_bytes))
        im.load()
        items.append((label, im.convert("RGB"), kind))

    grouped = defaultdict(list)
    rows_meta = []
    for label, img, kind in items:
        dt, method = extract_upi_date(img, fallback_name=label)
        grouped[dt].append((label, img, method))
        rows_meta.append({
            "source": label,
            "kind": kind,
            "date": dt.strftime("%d/%m/%Y") if dt else "Unverified",
            "method": method,
        })

    dated_keys = sorted([k for k in grouped if k is not None])
    ordered_keys = dated_keys + ([None] if grouped.get(None) else [])
    max_cols = max([len(grouped[k]) for k in ordered_keys], default=1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UPI Transactions"
    ws.views.sheetView[0].showGridLines = True

    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.cell(row=1, column=1, value="#").fill = hdr_fill
    ws.cell(row=1, column=1).border = border
    b_hdr = ws.cell(row=1, column=2, value="Date")
    b_hdr.fill, b_hdr.font, b_hdr.border = hdr_fill, hdr_font, border
    b_hdr.alignment = Alignment(horizontal="center", vertical="center")
    for c_idx in range(1, max_cols + 1):
        c = ws.cell(row=1, column=2 + c_idx, value=f"Screenshot {c_idx}")
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 16
    col_w = max(28, round(max_w / 6.8) + 4)
    for col in range(3, 3 + max_cols):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = col_w

    row_h = round(max_h * 0.78) + 18
    embedded = 0
    for r_off, key in enumerate(ordered_keys):
        row_num = r_off + 2
        ws.row_dimensions[row_num].height = row_h
        ws.cell(row=row_num, column=1, value=r_off + 1).border = border
        label = key.strftime("%d/%m/%Y") if key else "Unverified"
        d_c = ws.cell(row=row_num, column=2, value=label)
        d_c.font, d_c.border = Font(name="Calibri", size=11, bold=True), border
        d_c.alignment = Alignment(horizontal="center", vertical="center")
        for s_idx, (_, pil_img, _) in enumerate(grouped[key]):
            col = 3 + s_idx
            ws.cell(row=row_num, column=col).border = border
            thumb = pil_img.copy()
            thumb.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            thumb.save(buf, format="PNG", optimize=True)
            xl_img = XLImage(io.BytesIO(buf.getvalue()))
            xl_img.width, xl_img.height = thumb.width, thumb.height
            ws.add_image(xl_img, f"{openpyxl.utils.get_column_letter(col)}{row_num}")
            embedded += 1

    ws.freeze_panes = "C2"

    wm = wb.create_sheet("Extraction Log")
    wm.append(["Source", "Type", "Assigned Date", "Detection Method"])
    for m in rows_meta:
        wm.append([safe_excel(m["source"]), m["kind"], m["date"], m["method"]])
    for err in errors:
        wm.append([safe_excel(err), "Warning", "Unverified", "Error"])

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), {
        "total_images": len(items),
        "embedded_images": embedded,
        "dates_found": len(dated_keys),
        "unverified": len(grouped.get(None, [])),
        "ocr_available": pytesseract is not None,
        "pdf_available": pdfium is not None,
        "errors": errors,
        "manifest_count": len(manifest),
    }


def build_upi_excel(uploaded_files, max_w: int = 180, max_h: int = 320) -> tuple[bytes, dict]:
    snap = _snapshot_uploads(uploaded_files)
    digest = _snapshot_digest(snap)
    return _cached_upi_excel(digest, snap, max_w=max_w, max_h=max_h)


def build_pdf(title, sources, sections, images, notes) -> bytes:
    buf = io.BytesIO()
    primary = colors.HexColor(f"#{DOC_THEME['primary']}")
    dark = colors.HexColor(f"#{DOC_THEME['dark']}")
    pdf = SimpleDocTemplate(buf, pagesize=A4, leftMargin=52, rightMargin=52, topMargin=52, bottomMargin=56, title=title)
    base = getSampleStyleSheet()
    s_title = ParagraphStyle("T", parent=base["Title"], fontSize=24, textColor=dark, spaceAfter=10)
    s_h1 = ParagraphStyle("H1", parent=base["Heading2"], fontSize=15, textColor=primary, spaceBefore=14, spaceAfter=6)
    s_body = ParagraphStyle("B", parent=base["Normal"], fontSize=11.5, leading=17, textColor=dark, spaceAfter=8)
    story = [Paragraph(escape(clean_text(title)), s_title), HRFlowable(width="100%", thickness=2, color=primary, spaceAfter=12)]
    for i, sec in enumerate(sections, 1):
        story.append(Paragraph(escape(f"{i}. {sec['heading']}"), s_h1))
        for p in sec["paragraphs"]:
            story.append(Paragraph(escape(p), s_body))
    for n in notes:
        story.append(Paragraph("Notes", s_h1))
        story.append(Paragraph(escape(n), s_body))
    for _, data in images:
        try:
            img = RLImage(io.BytesIO(data))
            img.drawWidth = 5.4 * inch
            img.drawHeight = min(3.8 * inch, img.drawWidth * (img.imageHeight / max(1, img.imageWidth)))
            story.extend([img, Spacer(1, 8)])
        except Exception:
            pass
    if sources:
        story.append(Paragraph("Sources", s_h1))
        for i, s in enumerate(sources, 1):
            story.append(Paragraph(escape(f"[{i}] {s['title']} - {s['url']}"), s_body))
    pdf.build(story)
    return buf.getvalue()


def build_docx(title, sources, sections, images, notes) -> bytes:
    doc = Document()
    doc.add_heading(title, level=0)
    for i, sec in enumerate(sections, 1):
        doc.add_heading(f"{i}. {sec['heading']}", level=1)
        for p in sec["paragraphs"]:
            doc.add_paragraph(p)
    for n in notes:
        doc.add_heading("Notes", level=1)
        doc.add_paragraph(n)
    for _, data in images:
        try:
            doc.add_picture(io.BytesIO(data), width=Inches(5.5))
        except Exception:
            pass
    if sources:
        doc.add_heading("Sources", level=1)
        for i, s in enumerate(sources, 1):
            doc.add_paragraph(f"[{i}] {s['title']} - {s['url']}")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_xlsx(title, sections, csvs, notes) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    hdr_fill = PatternFill("solid", fgColor=DOC_THEME["primary"])
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col, h in enumerate(["#", "Section", "Words"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill, c.font = hdr_fill, hdr_font
    for idx, sec in enumerate(sections, 1):
        wc = sum(len(p.split()) for p in sec["paragraphs"])
        ws.cell(row=idx + 1, column=1, value=idx)
        ws.cell(row=idx + 1, column=2, value=safe_excel(sec["heading"]))
        ws.cell(row=idx + 1, column=3, value=wc)
    for idx, (fname, data) in enumerate(csvs, 1):
        safe_sheet_name = re.sub(r'[\\/*?:\[\]]', "_", fname)[:28] or f"CSV_{idx}"
        wsc = wb.create_sheet(safe_sheet_name)
        for r_i, row in enumerate(csv.reader(io.StringIO(data.decode("utf-8", errors="replace"))), 1):
            for c_i, val in enumerate(row, 1):
                wsc.cell(row=r_i, column=c_i, value=safe_excel(val))
    for n in notes:
        ws.append(["Note", safe_excel(n), 0])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def inject_composer_helpers():
    components.html(
        """
        <script>
        (function() {
            const doc = window.parent ? window.parent.document : document;
            const MIN_H = 44, MAX_H = 150;

            function resize(ta) {
                ta.style.height = MIN_H + "px";
                const next = Math.min(MAX_H, Math.max(MIN_H, ta.scrollHeight));
                ta.style.height = next + "px";
                ta.style.overflowY = ta.scrollHeight > MAX_H ? "auto" : "hidden";
            }

            function bind() {
                const forms = doc.querySelectorAll('div[data-testid="stForm"]');
                const form = forms[forms.length - 1];
                if (!form) return;
                const ta = form.querySelector('textarea');
                const btn = form.querySelector('button[kind="formSubmit"], button[type="submit"]');
                if (!ta || ta.dataset.nexBound) return;
                ta.dataset.nexBound = "1";
                resize(ta);

                ta.addEventListener("input", () => resize(ta));
                ta.addEventListener("keydown", (e) => {
                    if (e.key === "Enter" && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
                        e.preventDefault();
                        if (btn) btn.click();
                    }
                });
            }

            bind();
            new MutationObserver(bind).observe(doc.body, { childList: true, subtree: true });
        })();
        </script>
        """,
        height=0,
    )


st.set_page_config(page_title="NEXORA", page_icon="✦", layout="wide")

if "chats" not in st.session_state:
    st.session_state["chats"] = {"XLS": [], "PDF": [], "DOC": []}
if "format_choice" not in st.session_state:
    st.session_state["format_choice"] = "XLS"
if "show_uploader" not in st.session_state:
    st.session_state["show_uploader"] = False
if "show_more_opts" not in st.session_state:
    st.session_state["show_more_opts"] = False

bg_uri = load_image_uri()
bg_layer = (
    f"""
    .stApp::before {{
        content: "";
        position: fixed;
        inset: 0;
        background-image: linear-gradient(180deg, rgba(4,12,30,0.32) 0%, rgba(4,13,34,0.52) 65%, rgba(3,9,24,0.74) 100%), url("{bg_uri}");
        background-size: cover;
        background-position: center center;
        background-repeat: no-repeat;
        filter: brightness(1.12) contrast(1.06) saturate(1.1);
        z-index: 0;
        pointer-events: none;
    }}
    .stApp > div {{ position: relative; z-index: 1; }}
    """
    if bg_uri
    else ".stApp { background: radial-gradient(circle at 50% 15%, #163a7a 0%, #050c1f 75%); }"
)

st.markdown(
    f"""
    <style>
    html, body, .stApp {{
        color: #F8FAFC;
    }}
    {bg_layer}
    header[data-testid='stHeader'] {{
        background: transparent !important;
        height: 2.2rem !important;
    }}
    .block-container {{
        max-width: 1360px !important;
        padding: 0.6rem 1.6rem 3rem 1.6rem !important;
    }}

    /* Top bar */
    .nex-brand-left {{
        display: flex;
        align-items: center;
        gap: 0.7rem;
        font-size: 1.12rem;
        font-weight: 700;
        letter-spacing: 0.2em;
        color: #FFFFFF;
    }}
    .nex-ws-pill {{
        display: inline-flex;
        align-items: center;
        gap: 0.4rem;
        padding: 0.3rem 0.85rem;
        border-radius: 999px;
        font-size: 0.84rem;
        background: rgba(12, 27, 58, 0.84);
        border: 1px solid rgba(125, 211, 252, 0.35);
        color: #E2E8F0;
    }}
    .nex-top-icons {{
        display: flex;
        justify-content: flex-end;
        gap: 0.55rem;
    }}
    .nex-icon-dot {{
        width: 36px;
        height: 36px;
        border-radius: 999px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        background: rgba(12, 27, 58, 0.84);
        border: 1px solid rgba(147, 197, 253, 0.32);
        color: #E2E8F0;
    }}

    /* Right-aligned wordmark above hero */
    .nex-wordmark {{
        text-align: right;
        font-size: clamp(1.85rem, 3.1vw, 2.9rem);
        font-weight: 400;
        letter-spacing: 0.44em;
        color: #E2F1FF;
        text-shadow: 0 0 26px rgba(56, 189, 248, 0.55);
        margin: 0.25rem 0 0.4rem 0;
        user-select: none;
    }}

    /* Center hero */
    .nex-hero {{
        text-align: center;
        padding: 1.4rem 0 1.6rem 0;
    }}
    .nex-hero-title {{
        font-size: clamp(2.15rem, 3.8vw, 3.25rem);
        font-weight: 600;
        color: #FFFFFF;
        margin: 0;
        text-shadow: 0 4px 22px rgba(0, 0, 0, 0.55);
    }}
    .nex-hero-accent {{
        color: #38BDF8;
    }}
    .nex-hero-sub-wrap {{
        display: flex;
        align-items: center;
        justify-content: center;
        gap: 1rem;
        margin-top: 0.7rem;
    }}
    .nex-hero-line {{
        height: 1px;
        width: min(18vw, 220px);
        background: linear-gradient(90deg, transparent, rgba(125, 211, 252, 0.55), transparent);
    }}
    .nex-hero-sub {{
        color: #CBD5E1;
        font-size: 0.96rem;
        letter-spacing: 0.12em;
    }}

    /* Bordered Export card in right column */
    div[data-testid='stVerticalBlockBorderWrapper'] {{
        background: rgba(6, 16, 38, 0.88) !important;
        border: 1px solid rgba(56, 189, 248, 0.45) !important;
        border-radius: 20px !important;
        backdrop-filter: blur(12px);
    }}
    .nex-export-row {{
        display: flex;
        align-items: center;
        gap: 0.65rem;
        padding: 0.42rem 0.55rem;
        margin-bottom: 0.3rem;
        border-radius: 12px;
        background: rgba(15, 33, 72, 0.75);
        border: 1px solid rgba(148, 163, 184, 0.22);
    }}
    .nex-export-row.active {{
        border-color: rgba(56, 189, 248, 0.9);
        background: rgba(23, 53, 108, 0.92);
    }}
    .nex-badge {{
        width: 28px;
        height: 28px;
        border-radius: 8px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        font-weight: 800;
        font-size: 0.85rem;
        color: #FFFFFF;
        flex-shrink: 0;
    }}
    .nex-badge-title {{
        font-size: 0.92rem;
        font-weight: 600;
        line-height: 1.1;
    }}
    .nex-badge-ext {{
        font-size: 0.74rem;
        color: #94A3B8;
        line-height: 1.1;
    }}

    /* Chat cards */
    .nex-turn-user {{
        background: rgba(15, 39, 86, 0.86);
        border: 1px solid rgba(125, 211, 252, 0.3);
        border-radius: 16px;
        padding: 0.85rem 1rem;
        margin-bottom: 0.65rem;
    }}
    .nex-turn-bot {{
        background: rgba(9, 24, 54, 0.92);
        border: 1px solid rgba(59, 130, 246, 0.38);
        border-radius: 16px;
        padding: 0.9rem 1rem;
        margin-bottom: 0.85rem;
    }}
    .nex-turn-role {{
        font-size: 0.74rem;
        letter-spacing: 0.1em;
        text-transform: uppercase;
        color: #7DD3FC;
        font-weight: 700;
        margin-bottom: 0.3rem;
    }}
    .nex-file-card {{
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 0.75rem;
        margin-top: 0.65rem;
        padding: 0.65rem 0.85rem;
        border-radius: 12px;
        background: rgba(2, 10, 26, 0.78);
        border: 1px solid rgba(147, 197, 253, 0.24);
    }}
    .nex-ready-pill {{
        font-size: 0.72rem;
        font-weight: 700;
        padding: 0.2rem 0.55rem;
        border-radius: 999px;
        background: rgba(16, 185, 129, 0.18);
        border: 1px solid rgba(52, 211, 153, 0.5);
        color: #6EE7B7;
    }}

    /* Composer form */
    .nex-add-chip {{
        display: inline-block;
        padding: 0.22rem 0.7rem;
        margin-bottom: 0.3rem;
        border-radius: 8px;
        font-size: 0.78rem;
        color: #E2E8F0;
        background: rgba(12, 24, 48, 0.92);
        border: 1px solid rgba(148, 163, 184, 0.35);
    }}
    div[data-testid='stForm'] {{
        background: rgba(6, 16, 38, 0.92) !important;
        border: 1.5px solid rgba(56, 189, 248, 0.72) !important;
        border-radius: 999px !important;
        padding: 0.35rem 0.55rem !important;
        box-shadow: 0 0 28px rgba(14, 165, 233, 0.3) !important;
    }}
    div[data-testid='stForm'] [data-testid='InputInstructions'] {{
        display: none !important;
    }}
    div[data-testid='stForm'] textarea {{
        background: transparent !important;
        color: #F8FAFC !important;
        border: none !important;
        box-shadow: none !important;
        resize: none !important;
        padding-top: 0.55rem !important;
    }}
    div[data-testid='stForm'] button[kind='formSubmit'] {{
        height: 44px !important;
        min-height: 44px !important;
        width: 44px !important;
        border-radius: 999px !important;
        padding: 0 !important;
        background: #2563EB !important;
        border: none !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

section = st.session_state["format_choice"]
history = st.session_state["chats"][section]

# Top bar (in normal flow)
t_left, t_right = st.columns([8, 2], vertical_alignment="center")
with t_left:
    st.markdown(
        '<div class="nex-brand-left"><span>✦ NEXORA</span><span class="nex-ws-pill">⊞ Workspace</span></div>',
        unsafe_allow_html=True,
    )
with t_right:
    st.markdown(
        '<div class="nex-top-icons">'
        '<span class="nex-icon-dot" title="History">🕒</span>'
        '<span class="nex-icon-dot" title="Settings">⚙</span>'
        '<span class="nex-icon-dot" title="Profile">👤</span>'
        '</div>',
        unsafe_allow_html=True,
    )

# Main workspace grid (center canvas + right Export panel)
main_col, rail_col = st.columns([7.9, 2.1], gap="large", vertical_alignment="top")

with rail_col:
    with st.container(border=True):
        st.markdown("**Export  ›**")
        for code, (label, ext_lbl, _, _, badge_bg) in FORMAT_META.items():
            is_active = section == code
            st.markdown(
                f'<div class="nex-export-row {"active" if is_active else ""}">'
                f'<span class="nex-badge" style="background:{badge_bg};">{code[0]}</span>'
                f'<div><div class="nex-badge-title">{label}</div><div class="nex-badge-ext">{ext_lbl}</div></div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            if st.button(f"{'✓ ' if is_active else ''}{code}", key=f"exp_pick_{code}", use_container_width=True):
                st.session_state["format_choice"] = code
                st.rerun()

        if st.button("••• More Options", key="more_opts_btn", use_container_width=True):
            st.session_state["show_more_opts"] = not st.session_state["show_more_opts"]
            st.rerun()

        if st.session_state["show_more_opts"]:
            if st.button("Add files", key="rail_add_files", use_container_width=True):
                st.session_state["show_uploader"] = True
                st.rerun()
            if st.button("Clear chat", key="rail_clear_chat", use_container_width=True):
                st.session_state["chats"][section] = []
                st.rerun()

with main_col:
    st.markdown('<div class="nex-wordmark">NEXORA</div>', unsafe_allow_html=True)

    if not history:
        st.markdown(
            """
            <div class="nex-hero">
                <h1 class="nex-hero-title">How can I help you <span class="nex-hero-accent">today?</span></h1>
                <div class="nex-hero-sub-wrap">
                    <span class="nex-hero-line"></span>
                    <span class="nex-hero-sub">From scattered information to finished work.</span>
                    <span class="nex-hero-line"></span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        for i, item in enumerate(history):
            if item["role"] == "user":
                st.markdown(
                    f'<div class="nex-turn-user"><div class="nex-turn-role">You</div>{escape(item["text"]).replace(chr(10), "<br>")}</div>',
                    unsafe_allow_html=True,
                )
            else:
                ext = item["filename"].rsplit(".", 1)[-1].upper() if "." in item["filename"] else section
                st.markdown(
                    f'<div class="nex-turn-bot">'
                    f'<div class="nex-turn-role">✦ NEXORA</div>'
                    f'<div>{escape(item["summary"])}</div>'
                    f'<div class="nex-file-card">'
                    f'<div><strong>{escape(ext)}</strong> · {escape(item["filename"])}</div>'
                    f'<span class="nex-ready-pill">Ready</span>'
                    f'</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
                st.download_button(
                    f"Export ↓ ({item['filename']})",
                    data=item["file_bytes"],
                    file_name=item["filename"],
                    mime=item["mime"],
                    key=f"export_{section}_{i}",
                    use_container_width=True,
                )

    st.markdown('<div class="nex-add-chip">Add files</div>', unsafe_allow_html=True)

    uploaded = []
    upi_mode = False
    if st.session_state["show_uploader"]:
        uploaded = st.file_uploader(
            "Add files (PDF, ZIP, images, CSV, TXT, MD)",
            type=["png", "jpg", "jpeg", "webp", "zip", "pdf", "csv", "txt", "md"],
            accept_multiple_files=True,
        )
        if section == "XLS" and uploaded:
            upi_mode = st.checkbox("Analyze, extract & embed images into Excel (Date | Screenshot 1..N)", value=True)

    inject_composer_helpers()
    with st.form("nexora_prompt_form", clear_on_submit=True):
        c_plus, c_input, c_send = st.columns([0.11, 0.78, 0.11], vertical_alignment="center")
        with c_plus:
            toggle_files = st.form_submit_button("+", use_container_width=True, help="Add files")
        with c_input:
            prompt = st.text_area(
                "Prompt",
                placeholder="Ask NEXORA anything...",
                height=44,
                label_visibility="collapsed",
            )
        with c_send:
            submitted = st.form_submit_button("↑", use_container_width=True)

if toggle_files and not (prompt or "").strip():
    st.session_state["show_uploader"] = not st.session_state["show_uploader"]
    st.rerun()

if submitted:
    prompt_clean = (prompt or "").strip() or "Uploaded Files Report"
    st.session_state["chats"][section].append({"role": "user", "text": prompt_clean})

    has_media = any(
        f.name.lower().endswith((".pdf", ".zip", ".png", ".jpg", ".jpeg", ".webp"))
        for f in (uploaded or [])
    )
    if section == "XLS" and uploaded and (upi_mode or has_media):
        with st.spinner("Rendering pages, running OCR, and embedding images..."):
            fbytes, info = build_upi_excel(uploaded)
        warn_txt = f" Warnings: {'; '.join(info['errors'])}" if info["errors"] else ""
        st.session_state["chats"][section].append({
            "role": "assistant",
            "summary": (
                f"Your spreadsheet is ready ({info['embedded_images']}/{info['total_images']} images embedded, "
                f"{info['dates_found']} dates, {info['unverified']} unverified, "
                f"PDF={'yes' if info['pdf_available'] else 'no'}, OCR={'yes' if info['ocr_available'] else 'no'})."
                f"{warn_txt}"
            ),
            "filename": "upi_transactions.xlsx",
            "file_bytes": fbytes,
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })
        st.session_state["show_uploader"] = False
        st.rerun()

    with st.spinner("Building report..."):
        images, csvs, notes = unpack_uploads(uploaded)
        urls = extract_urls_from_text(prompt_clean)
        topic, req_words = extract_topic_and_words(re.sub(r"https?://\S+", "", prompt_clean))
        target_words = req_words or DEFAULT_FULL_WORDS

        sources, all_sections = [], []
        if urls:
            for u in urls:
                r = extract_page(u)
                if r.get("ok"):
                    sources.append(r)
                    all_sections.extend(r["sections"])
        elif topic != "Uploaded Files Report":
            for r in fetch_wikipedia_main(topic):
                if r.get("ok"):
                    sources.append(r)
                    all_sections.extend(r["sections"])

        trimmed = trim_sections_to_words(all_sections, target_words)
        slug = re.sub(r"[^a-z0-9]+", "_", topic.lower()).strip("_") or "nexora_report"
        _, _, mime, ext, _ = FORMAT_META[section]
        if section == "PDF":
            fbytes = build_pdf(topic, sources, trimmed, images, notes)
        elif section == "DOC":
            fbytes = build_docx(topic, sources, trimmed, images, notes)
        else:
            fbytes = build_xlsx(topic, trimmed, csvs, notes)
        fname = f"{slug}.{ext}"

    st.session_state["chats"][section].append({
        "role": "assistant",
        "summary": f"Your report is ready. Generated {fname} ({len(trimmed)} sections).",
        "filename": fname,
        "file_bytes": fbytes,
        "mime": mime,
    })
    st.session_state["show_uploader"] = False
    st.rerun()
