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
from docx.shared import Inches, Pt, RGBColor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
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

MAX_BYTES = 3 * 1024 * 1024
TIMEOUT_SEC = 10
FREE_LIMIT = 3
DEFAULT_FULL_WORDS = 1800
HEADERS = {"User-Agent": "Nexora/0.5 (https://github.com/amitshettyco90-crypto/nexora)"}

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
        if low.endswith((".png", ".jpg", ".jpeg")):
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
                        if info.is_dir() or info.file_size > MAX_BYTES:
                            continue
                        handle_one(info.filename.split("/")[-1], zf.read(info.filename))
            except Exception:
                notes.append(f"Could not read zip archive: {f.name}")
        else:
            handle_one(f.name, data)
    return images, csvs, notes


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
    .block-container { position: relative; z-index: 1; padding-top: 1.4rem; padding-bottom: 2.5rem; max-width: 760px; }
    .nex-hero { text-align: center; padding: 0.5rem 0 0.8rem 0; }
    .nex-logo { font-size: 2.6rem; font-weight: 800; letter-spacing: 0.22em; color: #FFFFFF; text-shadow: 0 0 24px rgba(59, 130, 246, 0.55); margin: 0; }
    .nex-tag { font-size: 0.8rem; letter-spacing: 0.14em; text-transform: uppercase; color: #93C5FD; margin-top: 0.25rem; }
    .nex-pill { display: inline-block; padding: 0.22rem 0.7rem; border-radius: 999px; background: rgba(30, 58, 138, 0.45); border: 1px solid rgba(147, 197, 253, 0.35); color: #E2E8F0; font-size: 0.78rem; margin-top: 0.45rem; }
    div[data-testid="stRadio"] > div { display: flex; justify-content: center; gap: 0.5rem; }
    div[data-testid="stRadio"] label { background: rgba(15, 23, 42, 0.75); border: 1px solid rgba(147, 197, 253, 0.28); border-radius: 999px; padding: 0.4rem 1.05rem; color: #FFFFFF !important; font-weight: 600; }
    .nex-msg { background: rgba(15, 23, 42, 0.78); border: 1px solid rgba(147, 197, 253, 0.22); border-radius: 14px; padding: 0.85rem 1rem; margin-bottom: 0.7rem; color: #F8FAFC; }
    .nex-msg-user { background: rgba(30, 58, 138, 0.55); border-color: rgba(147, 197, 253, 0.4); }
    div.stButton > button, div.stDownloadButton > button { border-radius: 12px; font-weight: 700; }
    </style>
    """,
    unsafe_allow_html=True,
)

if "chats" not in st.session_state:
    st.session_state["chats"] = {"PDF": [], "DOC": [], "XLS": []}
if "guest_used" not in st.session_state:
    st.session_state["guest_used"] = 0

# ---------- Real Google OAuth Status ----------
try:
    is_logged_in = bool(st.user.is_logged_in)
    user_email = getattr(st.user, "email", "") or ""
    user_name = getattr(st.user, "name", "") or user_email
    oauth_ready = True
except Exception:
    is_logged_in = False
    user_email = ""
    user_name = ""
    oauth_ready = False

if "show_uploader" not in st.session_state:
    st.session_state["show_uploader"] = False

remaining = max(0, FREE_LIMIT - st.session_state["guest_used"])
status_label = (
    f"Signed in as {user_email or 'Google User'} • Unlimited"
    if is_logged_in
    else f"Guest Mode • {remaining}/{FREE_LIMIT} free docs left"
)

# Visible top-right Google Sign-In bar
top_l, top_r = st.columns([3, 2])
with top_l:
    st.caption("Open-source project in active development")
with top_r:
    if is_logged_in:
        if st.button(f"Sign out ({(user_name or 'Account')[:14]})", use_container_width=True):
            st.logout()
    else:
        if st.button("🔐 Sign in with Google", use_container_width=True, type="primary"):
            if oauth_ready:
                st.login()
            else:
                st.warning("Make sure Authlib>=1.3.2 is in requirements.txt and [auth] Secrets are saved.")

st.markdown(
    f"""
    <div class="nex-hero">
        <div class="nex-logo">NEXORA</div>
        <div class="nex-tag">Research to Reality</div>
        <div class="nex-pill">{escape(status_label)}</div>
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
    st.markdown("### ✦ NEXORA v0.6")
    st.caption("Open-source • Black, White & Navy Galaxy")
    st.divider()
    if is_logged_in:
        st.success(f"Signed in: **{user_email or user_name}**\n\nUnlimited documents unlocked!")
        if st.button("Sign out", key="sb_logout", use_container_width=True):
            st.logout()
    else:
        st.info(f"Guest limit: **{FREE_LIMIT} free docs** ({remaining} left).")
        if st.button("Continue with Google", key="sb_login", use_container_width=True, type="primary"):
            if oauth_ready:
                st.login()
            else:
                st.warning("Check Authlib>=1.3.2 and Streamlit Secrets.")
    st.caption("Active development build — full source code is public on GitHub.")
    st.divider()
    if st.button("Clear current chat", use_container_width=True):
        st.session_state["chats"][section] = []
        st.rerun()

history = st.session_state["chats"][section]
if not history:
    tips = {
        "PDF": "Ask naturally — e.g. <b>\"make me a pdf on World War 2\"</b> (~4 pages, big fonts, headings &amp; stats) or specify a word count like <b>\"200 words on AI\"</b>.",
        "DOC": "Ask for any topic to build a clean, editable <b>Word (.docx)</b> report with headings and key figures.",
        "XLS": "Ask for any topic or tap <b>➕</b> to attach CSV / .zip files for a formatted <b>Excel (.xlsx)</b> workbook.",
    }
    st.markdown(f'<div class="nex-msg">{tips[section]}</div>', unsafe_allow_html=True)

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
        user_msg = st.text_input("Message", placeholder=f"Ask NEXORA to build a {section} on any topic...", label_visibility="collapsed")
    with c_send:
        send_clicked = st.form_submit_button("Send", type="primary", use_container_width=True)

if plus_clicked:
    st.session_state["show_uploader"] = not st.session_state["show_uploader"]
    st.rerun()

if send_clicked:
    if not is_logged_in and st.session_state["guest_used"] >= FREE_LIMIT:
        st.error(f"Free guest limit reached ({FREE_LIMIT}/{FREE_LIMIT}). Sign in with Google to continue.")
    elif not user_msg.strip() and not uploaded:
        st.warning("Type a topic or tap ➕ to attach a file first.")
    else:
        prompt_text = user_msg.strip() or "Uploaded Files Report"
        st.session_state["chats"][section].append({"role": "user", "text": prompt_text})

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
        if not is_logged_in:
            st.session_state["guest_used"] += 1
        st.session_state["show_uploader"] = False
        st.rerun()

