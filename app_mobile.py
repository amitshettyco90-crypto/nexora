import io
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
        for s_i, (_, pil_img) in enumerate(grouped[key]):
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
    pdf = SimpleDocTemplate(buf, pagesize=A4, leftMargin=44, rightMargin=44, topMargin=44, bottomMargin=44)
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
    if mode == "X
