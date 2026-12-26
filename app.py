import io
import re
import zipfile
from collections import defaultdict
from datetime import datetime

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageOps

try:
    import pytesseract
except ImportError:
    pytesseract = None

try:
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None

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

MAX_IMAGE_BYTES = 12 * 1024 * 1024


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
    """Extract a transaction date from a UPI/GPay screenshot using OCR."""
    if pytesseract is None:
        return None

    # Light cleanup helps OCR read timestamps like "9 Jul 2026, 10:42am"
    gray = ImageOps.grayscale(img)
    w, h = gray.size
    if max(w, h) < 1100:
        gray = gray.resize((int(w * 1.5), int(h * 1.5)), Image.Resampling.LANCZOS)

    try:
        text = pytesseract.image_to_string(gray, config="--psm 6")
    except Exception:
        return None

    # 1. "9 Jul 2026" / "09 July, 2026"
    for m in re.finditer(
        r"\b(\d{1,2})\s+([A-Za-z]{3,9}),?\s+(20\d{2})\b",
        text,
    ):
        month = MONTHS.get(m.group(2).lower())
        if month:
            dt = _normalize_date(int(m.group(3)), month, int(m.group(1)))
            if dt:
                return dt

    # 2. "Jul 9, 2026"
    for m in re.finditer(
        r"\b([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(20\d{2})\b",
        text,
    ):
        month = MONTHS.get(m.group(1).lower())
        if month:
            dt = _normalize_date(int(m.group(3)), month, int(m.group(2)))
            if dt:
                return dt

    # 3. "09/07/2026" or "09-07-2026" (DD/MM/YYYY bias for UPI)
    for m in re.finditer(r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b", text):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        dt = _normalize_date(y, mo, d) or _normalize_date(y, d, mo)
        if dt:
            return dt

    # 4. "2026-07-09"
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


def extract_images_from_uploads(uploaded_files) -> list[tuple[str, Image.Image]]:
    """Unpack loose images, ZIP archives, and PDF pages into PIL images."""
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
                pdf = pdfium.PdfDocument(data)
                for i in range(len(pdf)):
                    page = pdf[i]
                    bitmap = page.render(scale=1.5)
                    im = bitmap.to_pil().convert("RGB")
                    items.append((f"{name}_page_{i + 1}.png", im))
            except Exception:
                continue

    return items


def _make_thumbnail_bytes(img: Image.Image, max_w: int = 190, max_h: int = 340) -> tuple[bytes, int, int]:
    thumb = img.copy()
    thumb.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    thumb.save(buf, format="PNG", optimize=True)
    return buf.getvalue(), thumb.width, thumb.height


def build_upi_excel(
    uploaded_files,
    sheet_title: str = "UPI Transactions",
    max_thumb_w: int = 190,
    max_thumb_h: int = 340,
) -> tuple[bytes, dict]:
    """Build an Excel sheet grouping UPI screenshots by DD/MM/YYYY with embedded images."""
    images = extract_images_from_uploads(uploaded_files)
    grouped: dict[datetime | None, list[tuple[str, Image.Image]]] = defaultdict(list)

    for name, img in images:
        dt = extract_upi_date(img)
        grouped[dt].append((name, img))

    dated_keys = sorted([k for k in grouped.keys() if k is not None])
    ordered_keys: list[datetime | None] = dated_keys + ([None] if grouped.get(None) else [])
    max_cols = max([len(grouped[k]) for k in ordered_keys], default=1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]
    ws.views.sheetView[0].showGridLines = True

    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    date_font = Font(name="Calibri", size=11, bold=True, color="1E293B")
    num_font = Font(name="Calibri", size=10, color="64748B")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Row 1 headers: Col A = row index, Col B = Date, Col C+ = Screenshot 1..N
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

    # Column widths sized for embedded thumbnails
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 16
    col_width = max(28, round(max_thumb_w / 6.8) + 4)
    for col in range(3, 3 + max_cols):
        col_letter = openpyxl.utils.get_column_letter(col)
        ws.column_dimensions[col_letter].width = col_width

    row_height = round(max_thumb_h * 0.78) + 18

    for r_offset, key in enumerate(ordered_keys):
        excel_row = r_offset + 2
        ws.row_dimensions[excel_row].height = row_height

        idx_cell = ws.cell(row=excel_row, column=1, value=r_offset + 1)
        idx_cell.font, idx_cell.border = num_font, border
        idx_cell.alignment = Alignment(horizontal="center", vertical="center")

        label = key.strftime("%d/%m/%Y") if key is not None else "Unverified"
        d_cell = ws.cell(row=excel_row, column=2, value=label)
        d_cell.font, d_cell.border = date_font, border
        d_cell.alignment = Alignment(horizontal="center", vertical="center")

        entries = grouped[key]
        for s_idx, (_, pil_img) in enumerate(entries):
            col = 3 + s_idx
            cell = ws.cell(row=excel_row, column=col)
            cell.border = border

            png_bytes, tw, th = _make_thumbnail_bytes(pil_img, max_thumb_w, max_thumb_h)
            xl_img = XLImage(io.BytesIO(png_bytes))
            xl_img.width = tw
            xl_img.height = th

            col_letter = openpyxl.utils.get_column_letter(col)
            ws.add_image(xl_img, f"{col_letter}{excel_row}")

    ws.freeze_panes = "C2"

    out = io.BytesIO()
    wb.save(out)
    stats = {
        "total_images": len(images),
        "dates_found": len(dated_keys),
        "unverified": len(grouped.get(None, [])),
        "max_per_day": max_cols if images else 0,
    }
    return out.getvalue(), stats
