import csv
import io
import re
import zipfile
from datetime import datetime
from urllib.parse import quote_plus
from xml.sax.saxutils import escape

import openpyxl
import requests
import streamlit as st
import trafilatura
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Inches, Pt, RGBColor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    HRFlowable,
    Image as RLImage,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

MAX_BYTES = 3 * 1024 * 1024
TIMEOUT_SEC = 10
FREE_LIMIT = 3
HEADERS = {"User-Agent": "Nexora/0.4 (https://github.com/amitshettyco90-crypto/nexora)"}

DOC_THEME = {
    "primary": "1E3A8A",
    "dark": "0F172A",
    "muted": "475569",
    "light": "EFF6FF",
    "border": "CBD5E1",
}


def clean_text(text: str) -> str:
    text = re.sub(r"\[\d+\]", "", text)
    return re.sub(r"\s+", " ", text).strip()


def smart_trim(text: str, max_words: int) -> str:
    text = clean_text(text)
    if max_words <= 0:
        return text
    sentences = re.split(r"(?<=[.!?])\s+", text)
    selected, count = [], 0
    for s in sentences:
        s = s.strip()
        if not s:
            continue
        w = len(s.split())
        if count == 0 and w > max_words:
            return " ".join(s.split()[:max_words]).rstrip(".,;:") + "."
        if count + w > max_words:
            break
        selected.append(s)
        count += w
    return " ".join(selected) if selected else " ".join(text.split()[:max_words])


def extract_target_words(prompt: str) -> tuple[str, int]:
    m = re.search(r"(\d{2,4})\s*(?:to|-|–)\s*(\d{2,4})\s*words?", prompt, flags=re.I)
    max_w = 0
    cleaned = prompt
    if m:
        max_w = min(2000, int(m.group(2)))
        cleaned = re.sub(m.group(0), "", cleaned)
    else:
        m2 = re.search(r"(?:in|about|around)?\s*(\d{2,4})\s*words?", prompt, flags=re.I)
        if m2:
            max_w = min(2000, int(m2.group(1)))
            cleaned = re.sub(m2.group(0), "", cleaned)
    cleaned = re.sub(r"^(give me|write|make|create|generate|search|about|on|info on|information on)\s+", "", cleaned.strip(), flags=re.I)
    cleaned = re.sub(r"\s+(on|about|for)\s*$", "", cleaned.strip(), flags=re.I)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .,:;-")
    return (cleaned or prompt.strip()), (max_w if max_w > 0 else 280)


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


def fetch_wikipedia_sources(topic: str, count: int = 2) -> list[dict]:
    results = []
    try:
        r = requests.get(
            "https://en.wikipedia.org/w/api.php",
            params={"action": "query", "list": "search", "srsearch": topic, "srlimit": count, "format": "json"},
            headers=HEADERS,
            timeout=TIMEOUT_SEC,
        )
        r.raise_for_status()
        hits = r.json().get("query", {}).get("search", [])
        for hit in hits:
            title = hit.get("title", "")
            pr = requests.get(
                "https://en.wikipedia.org/w/api.php",
                params={"action": "query", "prop": "extracts|info", "explaintext": True, "inprop": "url", "titles": title, "format": "json"},
                headers=HEADERS,
                timeout=TIMEOUT_SEC,
            )
            pr.raise_for_status()
            for page in pr.json().get("query", {}).get("pages", {}).values():
                extract = (page.get("extract") or "").strip()
                url = page.get("fullurl") or f"https://en.wikipedia.org/wiki/{quote_plus(title.replace(' ', '_'))}"
                if extract and len(extract.split()) >= 20:
                    paras = [clean_text(p) for p in extract.splitlines() if len(p.strip().split()) >= 6]
                    body = "\n\n".join(paras)
                    results.append({"title": title, "url": url, "ok": True, "text": body, "paragraphs": paras, "words": len(body.split())})
    except Exception as e:
        results.append({"title": "Search", "url": "", "ok": False, "error": str(e)})
    return results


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
        title = (meta.title if meta and meta.title else url).strip()
        text = trafilatura.extract(html, include_links=False, include_tables=False)
        if not text or len(text.split()) < 25:
            return {"title": title, "url": url, "ok": False, "error": "Very little text found"}
        paras = [clean_text(p) for p in text.splitlines() if len(p.strip().split()) >= 4]
        body = "\n\n".join(paras)
        return {"title": title, "url": url, "ok": True, "text": body, "paragraphs": paras, "words": len(body.split())}
    except Exception as e:
        return {"title": url, "url": url, "ok": False, "error": str(e)}


def unpack_uploads(uploaded_files) -> tuple[list[tuple[str, bytes]], list[tuple[str, bytes]], list[str]]:
    images, csvs, notes = [], [], []
    if not uploaded_files:
        return images, csvs, notes

    def handle_one(name: str, data: bytes):
        low = name.lower()
        if low.endswith((".png", ".jpg", ".jpeg")):
            images.append((name, data))
        elif low.endswith(".csv"):
            csvs.append((name, data))
        elif low.endswith((".txt", ".md")):
            txt = data.decode("utf-8", errors="replace").strip()
            if txt:
                notes.append(f"[{name}]\n{txt}")

    for f in uploaded_files:
        data = f.getvalue()
        if f.name.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for info in zf.infolist():
                        if info.is_dir() or info.file_size > MAX_BYTES:
                            continue
                        handle_one(info.filename.split("/")[-1], zf.read(info.filename))
            except Exception:
                notes.append(f"[Could not read zip archive: {f.name}]")
        else:
            handle_one(f.name, data)
    return images, csvs, notes


def build_docx(topic: str, sources: list[dict], images: list[tuple[str, bytes]], notes: list[str]) -> bytes:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = hex_to_rgb(DOC_THEME["dark"])
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_after = Pt(6)

    for sec in doc.sections:
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin = Inches(0.85)
        sec.right_margin = Inches(0.85)
        sec.header.paragraphs[0].text = f"NEXORA  |  {topic}"
        sec.footer.paragraphs[0].text = f"Generated with Nexora  •  {datetime.now().strftime('%d %b %Y')}"

    tp = doc.add_paragraph()
    tr = tp.add_run(topic)
    tr.font.name = "Calibri"
    tr.font.size = Pt(22)
    tr.font.bold = True
    tr.font.color.rgb = hex_to_rgb(DOC_THEME["primary"])

    total_w = sum(s["display_words"] for s in sources)
    sub = doc.add_paragraph()
    sr = sub.add_run(f"Nexora Document  •  {datetime.now().strftime('%d %b %Y, %H:%M')}  •  {len(sources)} source(s)  •  {total_w:,} words")
    sr.font.size = Pt(9.5)
    sr.font.color.rgb = hex_to_rgb(DOC_THEME["muted"])

    if sources:
        t = doc.add_table(rows=1, cols=3)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = "Light Grid Accent 1"
        t.rows[0].cells[0].text, t.rows[0].cells[1].text, t.rows[0].cells[2].text = "#", "Source", "Words"
        for i, s in enumerate(sources, 1):
            r = t.add_row().cells
            r[0].text, r[1].text, r[2].text = str(i), s["title"], f"{s['display_words']:,}"
        doc.add_paragraph()

    for i, s in enumerate(sources, 1):
        hp = doc.add_heading(level=1)
        hr = hp.add_run(f"{i}. {s['title']}")
        hr.font.name = "Calibri"
        hr.font.size = Pt(13.5)
        hr.font.color.rgb = hex_to_rgb(DOC_THEME["primary"])
        doc.add_paragraph(s["display_text"])

    for n in notes:
        doc.add_heading("Uploaded Notes", level=2)
        doc.add_paragraph(n)

    if images:
        doc.add_heading("Attached Images", level=1)
        for name, data in images:
            doc.add_picture(io.BytesIO(data), width=Inches(5.4))
            cap = doc.add_paragraph(name)
            cap.runs[0].font.size = Pt(8.5)
            cap.runs[0].font.italic = True

    if sources:
        doc.add_heading("References", level=1)
        for i, s in enumerate(sources, 1):
            rp = doc.add_paragraph(f"[{i}] {s['title']} — {s['url']}")
            rp.runs[0].font.size = Pt(9.5)
            rp.runs[0].font.color.rgb = hex_to_rgb(DOC_THEME["muted"])

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_pdf(topic: str, sources: list[dict], images: list[tuple[str, bytes]], notes: list[str]) -> bytes:
    buf = io.BytesIO()
    primary = colors.HexColor(f"#{DOC_THEME['primary']}")
    dark = colors.HexColor(f"#{DOC_THEME['dark']}")
    muted = colors.HexColor(f"#{DOC_THEME['muted']}")
    light = colors.HexColor(f"#{DOC_THEME['light']}")
    border_c = colors.HexColor(f"#{DOC_THEME['border']}")

    def chrome(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setStrokeColor(primary)
        canvas.setLineWidth(4)
        canvas.line(0, h - 2, w, h - 2)
        if doc.page > 1:
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(muted)
            canvas.drawString(56, h - 34, f"NEXORA  •  {topic[:65]}")
        canvas.setStrokeColor(border_c)
        canvas.setLineWidth(0.5)
        canvas.line(56, 40, w - 56, 40)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(muted)
        canvas.drawString(56, 26, f"Generated {datetime.now().strftime('%d %b %Y')}  •  Nexora")
        canvas.drawRightString(w - 56, 26, f"Page {doc.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(buf, pagesize=A4, leftMargin=56, rightMargin=56, topMargin=56, bottomMargin=56, title=topic)
    base = getSampleStyleSheet()
    s_kick = ParagraphStyle("K", parent=base["Normal"], fontName="Helvetica-Bold", fontSize=8.5, textColor=primary, spaceAfter=4)
    s_title = ParagraphStyle("T", parent=base["Title"], fontName="Helvetica-Bold", fontSize=22, leading=27, textColor=dark, alignment=0, spaceAfter=6)
    s_meta = ParagraphStyle("M", parent=base["Normal"], fontName="Helvetica", fontSize=9.5, textColor=muted, spaceAfter=14)
    s_h1 = ParagraphStyle("H", parent=base["Heading2"], fontName="Helvetica-Bold", fontSize=13, leading=17, textColor=primary, spaceBefore=14, spaceAfter=5)
    s_body = ParagraphStyle("B", parent=base["Normal"], fontName="Helvetica", fontSize=10.5, leading=15.5, textColor=dark, spaceAfter=7)
    s_ref = ParagraphStyle("R", parent=base["Normal"], fontName="Helvetica", fontSize=9, leading=13, textColor=muted, spaceAfter=4)

    total_w = sum(s["display_words"] for s in sources)
    story = [
        Paragraph("NEXORA RESEARCH BRIEF", s_kick),
        Paragraph(escape(topic), s_title),
        Paragraph(escape(f"{datetime.now().strftime('%d %b %Y, %H:%M')}   •   {len(sources)} source(s)   •   {total_w:,} words"), s_meta),
        HRFlowable(width="100%", thickness=1.2, color=primary, spaceAfter=12),
    ]

    if sources:
        td = [[Paragraph("<b>#</b>", s_ref), Paragraph("<b>Source Title</b>", s_ref), Paragraph("<b>Words</b>", s_ref)]]
        for i, s in enumerate(sources, 1):
            td.append([str(i), Paragraph(escape(s["title"]), s_body), f"{s['display_words']:,}"])
        tbl = Table(td, colWidths=[0.4 * inch, 4.9 * inch, 0.9 * inch])
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), light),
            ("GRID", (0, 0), (-1, -1), 0.5, border_c),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(tbl)
        story.append(Spacer(1, 12))

    for i, s in enumerate(sources, 1):
        story.append(Paragraph(escape(f"{i}. {s['title']}"), s_h1))
        story.append(Paragraph(escape(s["display_text"]), s_body))
        story.append(Spacer(1, 4))

    for n in notes:
        story.append(Paragraph("Uploaded Notes", s_h1))
        story.append(Paragraph(escape(n), s_body))

    if images:
        story.append(Paragraph("Attached Images", s_h1))
        for name, data in images:
            try:
                img = RLImage(io.BytesIO(data))
                ratio = img.imageHeight / max(1, img.imageWidth)
                img.drawWidth = 5.5 * inch
                img.drawHeight = min(3.8 * inch, img.drawWidth * ratio)
                story.append(img)
                story.append(Paragraph(escape(name), s_ref))
                story.append(Spacer(1, 8))
            except Exception:
                story.append(Paragraph(escape(f"[Could not embed image: {name}]"), s_ref))

    if sources:
        story.append(HRFlowable(width="100%", thickness=0.6, color=border_c, spaceBefore=8, spaceAfter=6))
        story.append(Paragraph("References", s_h1))
        for i, s in enumerate(sources, 1):
            story.append(Paragraph(escape(f"[{i}] {s['title']} — {s['url']}"), s_ref))

    pdf.build(story, onFirstPage=chrome, onLaterPages=chrome)
    return buf.getvalue()


def build_xlsx(topic: str, sources: list[dict], csvs: list[tuple[str, bytes]], notes: list[str]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"

    hdr_fill = PatternFill("solid", fgColor=DOC_THEME["primary"])
    zebra_fill = PatternFill("solid", fgColor=DOC_THEME["light"])
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10.5, color=DOC_THEME["dark"])
    bold_font = Font(name="Calibri", size=10.5, bold=True, color=DOC_THEME["dark"])
    thin = Side(style="thin", color=DOC_THEME["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = f"NEXORA — {topic}"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=DOC_THEME["primary"])
    ws.merge_cells("A1:D1")
    ws["A2"] = f"Generated: {datetime.now().strftime('%d %b %Y, %H:%M')}"
    ws["A2"].font = Font(name="Calibri", size=9.5, color=DOC_THEME["muted"])
    ws.merge_cells("A2:D2")

    sr = 4
    for col, h in enumerate(["#", "Source Title", "URL", "Words"], 1):
        c = ws.cell(row=sr, column=col, value=h)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center" if col in (1, 4) else "left", vertical="center")
    ws.row_dimensions[sr].height = 24

    for idx, s in enumerate(sources, 1):
        r = sr + idx
        for col, v in enumerate([idx, safe_excel(s["title"]), safe_excel(s["url"]), s["display_words"]], 1):
            c = ws.cell(row=r, column=col, value=v)
            c.font, c.border = body_font, border
            if idx % 2 == 0:
                c.fill = zebra_fill
            c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if col == 4 else "left")
            if col == 4:
                c.number_format = "#,##0"

    tr = sr + len(sources) + 1
    ws.cell(row=tr, column=2, value="Totals").font = bold_font
    ws.cell(row=tr, column=3, value=f"=COUNTA(B{sr+1}:B{tr-1})" if sources else 0).font = bold_font
    ws.cell(row=tr, column=4, value=f"=SUM(D{sr+1}:D{tr-1})" if sources else 0).font = bold_font
    ws.cell(row=tr, column=4).number_format = "#,##0"
    for col in range(1, 5):
        ws.cell(row=tr, column=col).fill = zebra_fill
        ws.cell(row=tr, column=col).border = border

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 48
    ws.column_dimensions["D"].width = 14
    ws.freeze_panes = f"A{sr+1}"
    if sources:
        ws.auto_filter.ref = f"A{sr}:D{sr+len(sources)}"

    if sources or notes:
        ws2 = wb.create_sheet("Content")
        for col, h in enumerate(["#", "Title", "Content"], 1):
            c = ws2.cell(row=1, column=col, value=h)
            c.fill, c.font, c.border = hdr_fill, hdr_font, border
        r_idx = 2
        for i, s in enumerate(sources, 1):
            for col, v in enumerate([i, safe_excel(s["title"]), safe_excel(s["display_text"])], 1):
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
        ws2.column_dimensions["B"].width = 28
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


# ---------- Galaxy UI (Black, White & Navy Blue) ----------
st.set_page_config(page_title="NEXORA", page_icon="✦", layout="centered")
st.markdown(
    """
    <style>
    @keyframes galaxyDrift {
        0% { background-position: 0% 0%, 100% 100%, 50% 50%; }
        50% { background-position: 100% 40%, 0% 60%, 55% 45%; }
        100% { background-position: 0% 0%, 100% 100%, 50% 50%; }
    }
    @keyframes starMove {
        from { transform: translateY(0px); }
        to { transform: translateY(-160px); }
    }
    .stApp {
        background:
            radial-gradient(ellipse at 20% 25%, rgba(30, 58, 138, 0.48), transparent 55%),
            radial-gradient(ellipse at 80% 75%, rgba(15, 23, 42, 0.85), transparent 60%),
            linear-gradient(160deg, #000000 0%, #050b1f 50%, #0a1433 100%);
        background-size: 160% 160%, 160% 160%, 100% 100%;
        animation: galaxyDrift 22s ease-in-out infinite;
        color: #FFFFFF;
    }
    .stApp::before {
        content: "";
        position: fixed;
        inset: 0;
        pointer-events: none;
        background-image:
            radial-gradient(1.5px 1.5px at 20px 30px, #FFFFFF, transparent),
            radial-gradient(1px 1px at 90px 120px, #93C5FD, transparent),
            radial-gradient(1.5px 1.5px at 170px 60px, #FFFFFF, transparent),
            radial-gradient(1px 1px at 250px 140px, #BFDBFE, transparent),
            radial-gradient(2px 2px at 310px 80px, #FFFFFF, transparent),
            radial-gradient(1px 1px at 60px 190px, #DBEAFE, transparent);
        background-size: 340px 220px;
        opacity: 0.65;
        animation: starMove 28s linear infinite;
        z-index: 0;
    }
    .block-container {
        position: relative;
        z-index: 1;
        padding-top: 1.4rem;
        padding-bottom: 2.5rem;
        max-width: 760px;
    }
    .nex-hero {
        text-align: center;
        padding: 0.6rem 0 0.8rem 0;
    }
    .nex-logo {
        font-size: 2.6rem;
        font-weight: 800;
        letter-spacing: 0.22em;
        color: #FFFFFF;
        text-shadow: 0 0 24px rgba(59, 130, 246, 0.55);
        margin: 0;
    }
    .nex-tag {
        font-size: 0.8rem;
        letter-spacing: 0.14em;
        text-transform: uppercase;
        color: #93C5FD;
        margin-top: 0.25rem;
    }
    .nex-pill {
        display: inline-block;
        padding: 0.22rem 0.7rem;
        border-radius: 999px;
        background: rgba(30, 58, 138, 0.45);
        border: 1px solid rgba(147, 197, 253, 0.35);
        color: #E2E8F0;
        font-size: 0.78rem;
        margin-top: 0.45rem;
    }
    div[data-testid="stRadio"] > div {
        display: flex;
        justify-content: center;
        gap: 0.5rem;
    }
    div[data-testid="stRadio"] label {
        background: rgba(15, 23, 42, 0.75);
        border: 1px solid rgba(147, 197, 253, 0.28);
        border-radius: 999px;
        padding: 0.4rem 1.05rem;
        color: #FFFFFF !important;
        font-weight: 600;
    }
    .nex-msg {
        background: rgba(15, 23, 42, 0.78);
        border: 1px solid rgba(147, 197, 253, 0.22);
        border-radius: 14px;
        padding: 0.85rem 1rem;
        margin-bottom: 0.7rem;
        color: #F8FAFC;
    }
    .nex-msg-user {
        background: rgba(30, 58, 138, 0.55);
        border-color: rgba(147, 197, 253, 0.4);
    }
    div.stButton > button, div.stDownloadButton > button {
        border-radius: 12px;
        font-weight: 700;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------- Session State ----------
if "chats" not in st.session_state:
    st.session_state["chats"] = {"PDF": [], "DOC": [], "XLS": []}
if "guest_used" not in st.session_state:
    st.session_state["guest_used"] = 0
if "signed_in" not in st.session_state:
    st.session_state["signed_in"] = False
if "show_uploader" not in st.session_state:
    st.session_state["show_uploader"] = False

# ---------- Header & Auth Status ----------
remaining = max(0, FREE_LIMIT - st.session_state["guest_used"])
status_label = "Google Account Connected • Unlimited" if st.session_state["signed_in"] else f"Guest Mode • {remaining}/{FREE_LIMIT} free docs left"

st.markdown(
    f"""
    <div class="nex-hero">
        <div class="nex-logo">NEXORA</div>
        <div class="nex-tag">Research to Reality</div>
        <div class="nex-pill">{status_label}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

section = st.radio(
    "Workspace",
    ["PDF", "DOC", "XLS"],
    format_func=lambda x: {"PDF": "📕 PDF", "DOC": "📄 Document", "XLS": "📊 XLS"}[x],
    horizontal=True,
    label_visibility="collapsed",
)

with st.sidebar:
    st.markdown("### ✦ NEXORA")
    st.caption("Black • White • Navy Workspace")
    st.divider()
    if st.session_state["signed_in"]:
        st.success("Signed in with Google (Unlimited)")
        if st.button("Sign out", use_container_width=True):
            st.session_state["signed_in"] = False
            st.rerun()
    else:
        st.info(f"Free guest limit: **{FREE_LIMIT} documents** ({remaining} left). Sign in with Google for unlimited generation.")
        st.caption("Real Google OAuth setup comes next via Google Cloud Client ID + Streamlit secrets.")
        if st.button("Continue with Google (Preview)", use_container_width=True):
            st.warning("Google OAuth isn't connected yet — add your Google Cloud OAuth credentials in the next step to enable real sign-in.")
    st.divider()
    if st.button("Clear current chat", use_container_width=True):
        st.session_state["chats"][section] = []
        st.rerun()

history = st.session_state["chats"][section]
if not history:
    placeholder_map = {
        "PDF": "Type any topic — e.g. <b>\"100 words on artificial intelligence\"</b> — or tap <b>+</b> to attach images, files, or a .zip.",
        "DOC": "Type any topic or paste links to generate a clean, editable <b>Word (.docx)</b> document.",
        "XLS": "Type any topic or tap <b>+</b> to attach CSVs / .zip files for a formatted <b>Excel (.xlsx)</b> workbook.",
    }
    st.markdown(f'<div class="nex-msg">{placeholder_map[section]}</div>', unsafe_allow_html=True)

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

st.write("")
if st.session_state["show_uploader"]:
    uploaded = st.file_uploader(
        "Attach images, CSV, TXT, or .zip archives",
        type=["png", "jpg", "jpeg", "csv", "txt", "md", "zip"],
        accept_multiple_files=True,
        key=f"upl_{section}",
    )
else:
    uploaded = []

with st.form(key=f"composer_{section}", clear_on_submit=True):
    c_plus, c_input, c_send = st.columns([1, 7, 1.6])
    with c_plus:
        plus_clicked = st.form_submit_button("➕", help="Attach files, images or .zip")
    with c_input:
        user_msg = st.text_input(
            "Message",
            placeholder=f"Ask NEXORA to build a {section} on any topic...",
            label_visibility="collapsed",
        )
    with c_send:
        send_clicked = st.form_submit_button("Send", type="primary", use_container_width=True)

if plus_clicked:
    st.session_state["show_uploader"] = not st.session_state["show_uploader"]
    st.rerun()

if send_clicked:
    if not st.session_state["signed_in"] and st.session_state["guest_used"] >= FREE_LIMIT:
        st.error(f"Free guest limit reached ({FREE_LIMIT}/{FREE_LIMIT}). Sign in with Google in the sidebar to continue with unlimited documents.")
    elif not user_msg.strip() and not uploaded:
        st.warning("Type a topic or tap ➕ to attach a file first.")
    else:
        prompt_text = user_msg.strip() or "Uploaded Files Report"
        st.session_state["chats"][section].append({"role": "user", "text": prompt_text})

        images, csvs, notes = unpack_uploads(uploaded)
        urls = extract_urls_from_text(prompt_text)
        topic, max_words = extract_target_words(re.sub(r"https?://\S+", "", prompt_text).strip() or "Research Report")

        raw_sources = []
        with st.status("NEXORA is preparing your file...", expanded=False) as status:
            if urls:
                for u in urls:
                    r = extract_page(u)
                    if r["ok"]:
                        raw_sources.append(r)
            elif topic and topic != "Uploaded Files Report":
                for r in fetch_wikipedia_sources(topic, count=2):
                    if r["ok"]:
                        raw_sources.append(r)

            prepared = []
            per_src = max(40, max_words // max(1, len(raw_sources))) if len(raw_sources) > 1 else max_words
            for s in raw_sources:
                trimmed = smart_trim(s["text"], per_src)
                prepared.append({**s, "display_text": trimmed, "display_words": len(trimmed.split())})

            slug = re.sub(r"[^a-z0-9]+", "_", topic.lower()).strip("_") or "nexora_report"
            if section == "PDF":
                fbytes = build_pdf(topic, prepared, images, notes)
                fname, mime = f"{slug}.pdf", "application/pdf"
            elif section == "DOC":
                fbytes = build_docx(topic, prepared, images, notes)
                fname, mime = f"{slug}.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            else:
                fbytes = build_xlsx(topic, prepared, csvs, notes)
                fname, mime = f"{slug}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

            status.update(label="Done!", state="complete")

        total_w = sum(s["display_words"] for s in prepared)
        summary = f"Created {fname} from {len(prepared)} web source(s), {len(images)} image(s), and {len(csvs)} CSV file(s) (~{total_w:,} words)."
        st.session_state["chats"][section].append({
            "role": "assistant",
            "summary": summary,
            "filename": fname,
            "file_bytes": fbytes,
            "mime": mime,
        })
        if not st.session_state["signed_in"]:
            st.session_state["guest_used"] += 1
        st.session_state["show_uploader"] = False
        st.rerun()
