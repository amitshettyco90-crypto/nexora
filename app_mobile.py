import base64
from collections import defaultdict
from datetime import datetime
import io
import json
from pathlib import Path
import re
import time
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
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    Image as RLImage,
    NextPageTemplate,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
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

# ---------- Report PDF Config ----------
MAX_PAGES = 150
SKIP = {
    "see also", "references", "external links", "notes", "further reading",
    "bibliography", "sources", "citations", "footnotes", "works cited", "gallery",
}
NAPOLEON = [
    "Napoleon", "Military career of Napoleon", "Napoleonic Wars", "French Revolution",
    "French Revolutionary Wars", "French campaign in Egypt and Syria", "Coup of 18 Brumaire",
    "French Consulate", "First French Empire", "Napoleonic Code", "War of the Third Coalition",
    "Battle of Austerlitz", "War of the Fourth Coalition", "Continental System",
    "Peninsular War", "War of the Fifth Coalition", "French invasion of Russia",
    "War of the Sixth Coalition", "Hundred Days", "Battle of Waterloo",
    "Death of Napoleon", "Legacy of Napoleon",
]

BG_FILENAME = "4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg"
BG_PATH = Path(__file__).resolve().parent / BG_FILENAME
MODES = ("XLS", "DOC", "PDF")
TEMPLATES = ("Report Deck", "Resume", "Letter")
MIME_PREFIX = "application/vnd.openxmlformats-officedocument."
UPLOAD_TYPES = ["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"]


def clean(s: str) -> str:
    s = unicodedata.normalize("NFC", s or "")
    for a, b in (
        ("\u2013", "-"), ("\u2014", " - "), ("\u2018", "'"), ("\u2019", "'"),
        ("\u201c", '"'), ("\u201d", '"'), ("\u2212", "-"),
    ):
        s = s.replace(a, b)
    s = s.encode("cp1252", "ignore").decode("cp1252")
    s = re.sub(r"\(\s*[;,]?\s*\)", "", s)
    s = re.sub(r":(?=\S)", ": ", s)
    return re.sub(r"\s+", " ", s).strip()


def api(params: dict) -> dict:
    url = "https://en.wikipedia.org/w/api.php?" + urllib.parse.urlencode({**params, "format": "json"})
    req = urllib.request.Request(url, headers={"User-Agent": "NEXORA/1.4 (mobile pdf builder)"})
    for attempt in range(3):
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception:
            time.sleep(1 + attempt * 2)
    return {}


def titles_for(topic: str) -> list[str]:
    low = topic.lower()
    if "napoleon" in low and not re.search(r"\b(hill|iii)\b", low):
        return NAPOLEON
    found = api({"action": "query", "list": "search", "srsearch": topic, "srlimit": 30})
    return [x["title"] for x in found.get("query", {}).get("search", [])]


def article(title: str):
    data = api({
        "action": "query", "prop": "extracts", "explaintext": 1,
        "exsectionformat": "wiki", "redirects": 1, "titles": title,
    })
    for page in data.get("query", {}).get("pages", {}).values():
        blocks, skipping = [], False
        for line in page.get("extract", "").split("\n"):
            head = re.match(r"^(=+)\s*(.*?)\s*=+$", line.strip())
            if head:
                name = clean(head.group(2))
                if len(head.group(1)) == 2:
                    skipping = name.lower() in SKIP
                if not skipping and name.lower() not in SKIP:
                    blocks.append(("h", name))
            elif not skipping and len(line.strip()) > 40:
                blocks.append(("p", clean(line)))
        return clean(page.get("title", title)), blocks
    return title, []


def style(name, size, lead, font="Times-Roman", **kw):
    return ParagraphStyle(name, fontName=font, fontSize=size, leading=lead, **kw)


BODY = style("body", 11.0, 16.5, alignment=4, spaceAfter=8, textColor=colors.HexColor("#1E293B"), allowWidows=0, allowOrphans=0)
CHAPTER = style("chapter", 18.5, 24, "Times-Bold", spaceBefore=10, spaceAfter=10, textColor=colors.HexColor("#0F172A"), keepWithNext=1)
SUB = style("sub", 13.0, 17.5, "Times-Bold", spaceBefore=10, spaceAfter=5, textColor=colors.HexColor("#1D4ED8"), keepWithNext=1)
COLOPHON = style("colophon", 9.0, 13.5, "Helvetica", textColor=colors.HexColor("#475569"), spaceBefore=10)


class Doc(BaseDocTemplate):
    def afterFlowable(self, f):
        if isinstance(f, Paragraph) and f.style.name == "chapter":
            self.notify("TOCEntry", (0, f.getPlainText(), self.page))


def draw_cover(canvas, doc):
    w, h = A4
    canvas.saveState()
    canvas.setFillColor(colors.HexColor("#0F172A"))
    canvas.rect(0, 0, w, h, stroke=0, fill=1)
    canvas.setFillColor(colors.HexColor("#2563EB"))
    canvas.rect(0, h - 10, w, 10, stroke=0, fill=1)
    canvas.setFillColor(colors.HexColor("#93C5FD"))
    canvas.setFont("Helvetica-Bold", 10)
    canvas.drawString(56, h - 56, "NEXORA RESEARCH EDITION")
    canvas.setStrokeColor(colors.HexColor("#334155"))
    canvas.setLineWidth(1)
    canvas.line(56, 72, w - 56, 72)
    canvas.setFillColor(colors.HexColor("#94A3B8"))
    canvas.setFont("Helvetica", 9)
    canvas.drawString(56, 52, datetime.now().strftime("%B %d, %Y"))
    canvas.drawRightString(w - 56, 52, "CC BY-SA 4.0 Sourced")
    canvas.restoreState()


def draw_body_page(canvas, doc):
    w, h = A4
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
    canvas.setLineWidth(0.6)
    canvas.line(56, 42, w - 56, 42)
    canvas.setFillColor(colors.HexColor("#64748B"))
    canvas.setFont("Helvetica", 8.5)
    canvas.drawString(56, 26, "NEXORA")
    canvas.drawRightString(w - 56, 26, f"Page {doc.page}")
    canvas.restoreState()


def render_deck(topic: str, subtitle: str, credit: str, blocks: list[tuple[str, str]], images: list[Image.Image]):
    buf = io.BytesIO()
    w, h = A4
    frame = Frame(56, 56, w - 112, h - 112, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc = Doc(buf, pagesize=A4, title=topic)
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[frame], onPage=draw_cover),
        PageTemplate(id="body", frames=[frame], onPage=draw_body_page),
    ])

    toc = TableOfContents()
    toc.levelStyles = [
        style("toc0", 11, 18, "Times-Roman", textColor=colors.HexColor("#0F172A")),
    ]
    toc.dotsMinLevel = 0

    cover_title = style("cover_title", 30, 38, "Times-Bold", alignment=0, textColor=colors.white, spaceAfter=14)
    cover_sub = style("cover_sub", 13, 19, "Helvetica", alignment=0, textColor=colors.HexColor("#CBD5E1"), spaceAfter=24)

    story = [
        NextPageTemplate("cover"),
        Spacer(1, 170),
        HRFlowable(width="24%", thickness=3, color=colors.HexColor("#60A5FA"), hAlign="LEFT", spaceAfter=18),
        Paragraph(escape(topic), cover_title),
        Paragraph(escape(subtitle), cover_sub),
        NextPageTemplate("body"),
        PageBreak(),
        Paragraph("Contents", style("toc_hdr", 20, 26, "Times-Bold", textColor=colors.HexColor("#0F172A"), spaceAfter=8)),
        HRFlowable(width="100%", thickness=1, color=colors.HexColor("#2563EB"), spaceAfter=14),
        toc,
        Spacer(1, 24),
        HRFlowable(width="100%", thickness=0.6, color=colors.HexColor("#CBD5E1"), spaceAfter=6),
        Paragraph(escape(credit), COLOPHON),
        PageBreak(),
    ]

    styles = {"c": CHAPTER, "h": SUB, "p": BODY}
    for kind, text in blocks:
        if kind == "c":
            story.append(HRFlowable(width="100%", thickness=0.8, color=colors.HexColor("#2563EB"), spaceBefore=8, spaceAfter=4))
        story.append(Paragraph(escape(text), styles[kind]))

    for img in images:
        data = io.BytesIO()
        img.save(data, format="PNG")
        scale = min((w - 112) / img.width, (h - 140) / img.height)
        story.append(Spacer(1, 10))
        story.append(RLImage(io.BytesIO(data.getvalue()), img.width * scale, img.height * scale))

    doc.multiBuild(story)
    return buf.getvalue(), doc.page


def trim(blocks):
    while blocks and blocks[-1][0] != "p":
        blocks = blocks[:-1]
    return blocks


def fit_deck(topic, subtitle, credit, blocks, images, target):
    pdf, pages = render_deck(topic, subtitle, credit, blocks, images)
    if pages <= target:
        return pdf, pages
    lo, hi, best = 1, len(blocks), None
    while lo <= hi:
        mid = (lo + hi) // 2
        out = render_deck(topic, subtitle, credit, trim(blocks[:mid]), images)
        if out[1] <= target:
            best, lo = out, mid + 1
        else:
            hi = mid - 1
    return best or (pdf, pages)


# ---------- Uploads ----------
IMG = (".png", ".jpg", ".jpeg", ".webp")
MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()


def extract_files(files):
    images, notes = [], []
    for f in files or []:
        name, low = f.name, f.name.lower()
        try:
            raw = f.getvalue()
            if low.endswith(IMG):
                images.append((name, Image.open(io.BytesIO(raw)).convert("RGB")))
            elif low.endswith(".pdf"):
                if pdfium is None:
                    notes.append(f"PDF renderer unavailable for {name}")
                    continue
                pdf = pdfium.PdfDocument(raw)
                for i in range(len(pdf)):
                    images.append((f"{name} [p{i + 1}]", pdf[i].render(scale=1.5).to_pil().convert("RGB")))
                pdf.close()
            elif low.endswith(".zip"):
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for inner in sorted(zf.namelist(), key=str.lower):
                        if inner.lower().endswith(IMG):
                            images.append((inner.split("/")[-1], Image.open(io.BytesIO(zf.read(inner))).convert("RGB")))
            else:
                notes.append(f"{name}: {raw.decode('utf-8', 'replace').strip()[:500]}")
        except Exception as exc:
            notes.append(f"Error ({name}): {exc}")
    return images, notes


# ---------- XLS ----------
def parse_date(text):
    patterns = [
        r"\b(?P<d>\d{1,2})\s+(?P<m>[A-Za-z]{3,9}),?\s+(?P<y>20\d\d)\b",
        r"(?<!\d)(?P<y>20\d\d)[-_]?(?P<m>\d\d)[-_]?(?P<d>\d\d)(?!\d)",
        r"\b(?P<d>\d{1,2})[/-](?P<m>\d{1,2})[/-](?P<y>20\d\d)\b",
    ]
    for pattern in patterns:
        for found in re.finditer(pattern, text or ""):
            month = found["m"]
            if not month.isdigit():
                key = month[:3].lower()
                if key not in MONTHS:
                    continue
                month = MONTHS.index(key) + 1
            try:
                return datetime(int(found["y"]), int(month), int(found["d"]))
            except ValueError:
                pass
    return None


def image_date(img, label):
    if pytesseract is not None:
        try:
            gray = ImageOps.grayscale(img)
            found = parse_date(pytesseract.image_to_string(gray, config="--psm 6"))
            if found:
                return found
        except Exception:
            pass
    return parse_date(label)


def build_upi_xlsx(files, max_w=180, max_h=320):
    images, _ = extract_files(files)
    groups = defaultdict(list)
    for label, img in images:
        groups[image_date(img, label)].append(img)
    dated = sorted(k for k in groups if k)
    order = dated + ([None] if None in groups else [])
    cols = max((len(v) for v in groups.values()), default=1)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UPI Transactions"
    side = Side(style="thin", color="CBD5E1")
    border = Border(left=side, right=side, top=side, bottom=side)
    center = Alignment(horizontal="center", vertical="center")
    ws.append(["#", "Date"] + [f"Screenshot {i + 1}" for i in range(cols)])
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
        cell.border, cell.alignment = border, center
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 16
    for c in range(3, 3 + cols):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 31

    for n, key in enumerate(order, 1):
        row = n + 1
        ws.append([n, key.strftime("%d/%m/%Y") if key else "Unverified"])
        ws.row_dimensions[row].height = round(max_h * 0.78) + 18
        for c, img in enumerate(groups[key], 3):
            thumb = img.copy()
            thumb.thumbnail((max_w, max_h))
            buf = io.BytesIO()
            thumb.save(buf, format="PNG")
            ws.add_image(XLImage(buf), f"{openpyxl.utils.get_column_letter(c)}{row}")
        for c in range(1, 3 + cols):
            ws.cell(row, c).border = border
            ws.cell(row, c).alignment = center
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), len(images), len(dated)


# ---------- Request parsing & DOC/PDF builders ----------
def parse_request(prompt: str):
    text = re.sub(r"\s+", " ", prompt).strip()
    found = re.search(r"\b(\d{1,3})\s*pages?\b", text, re.I)
    pages = int(found.group(1)) if found else None
    topic = re.sub(r"\b\d+\s*(pages?|sections?)\b", "", text, flags=re.I)
    topic = re.sub(r"^(please\s+)?(make|create|generate|build|write)\s+(me\s+)?", "", topic.strip(), flags=re.I)
    topic = re.sub(
        r"^((a|an)\s+)?((detailed|clean|short)\s+)?((pdf|docx?|report|brief|resume|letter)\s+)?((on|about|for|of)\s+)?",
        "", topic.strip(), flags=re.I,
    )
    topic = topic.strip(" \"'.,") or "General Report"
    return topic[0].upper() + topic[1:], 7, pages


def build_doc_bytes(prompt: str, files):
    topic, _, _ = parse_request(prompt)
    doc = Document()
    doc.add_heading(topic, 0)
    for note in extract_files(files)[1]:
        doc.add_paragraph(clean(note))
    sources = 0
    for name in titles_for(topic)[:6]:
        title, blocks = article(name)
        if not blocks:
            continue
        sources += 1
        doc.add_heading(title, 1)
        for kind, text in blocks[:15]:
            doc.add_heading(text, 2) if kind == "h" else doc.add_paragraph(text)
    if not sources:
        raise RuntimeError("No source text could be downloaded.")
    doc.add_paragraph("Source: English Wikipedia (CC BY-SA 4.0).")
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue(), sources


def build_pdf_bytes(prompt: str, files, template: str = "Report Deck"):
    topic, _, requested = parse_request(prompt)
    images = [img for _, img in extract_files(files)[0]]

    if template != "Report Deck":
        titles = titles_for(topic)
        title, blocks = article(titles[0]) if titles else (topic, [])
        paras = [t for k, t in blocks if k == "p"][:5]
        if not paras:
            raise RuntimeError("No source text could be downloaded.")
        out = io.BytesIO()
        frame = Frame(56, 56, A4[0] - 112, A4[1] - 112)
        doc = BaseDocTemplate(out, pagesize=A4)
        doc.addPageTemplates([PageTemplate(frames=[frame], onPage=draw_body_page)])
        story = [Paragraph(escape(topic), CHAPTER)]
        story += [Paragraph(escape(p), BODY) for p in paras]
        story.append(Paragraph(escape(f"Source: Wikipedia, {title} (CC BY-SA 4.0)."), COLOPHON))
        doc.build(story)
        return out.getvalue(), 1, None

    is_napoleon = "napoleon" in topic.lower() and not re.search(r"\b(hill|iii)\b", topic.lower())
    title_text = "Napoleon: Birth, Life, Achievements and Death" if is_napoleon else topic
    subtitle = "Campaigns, Statecraft, Institutions, and Historical Legacy" if is_napoleon else "Structured Research Compilation"
    target = min(requested or 10, MAX_PAGES)

    blocks, seen, sources, size = [], set(), [], 0
    for name in titles_for("Napoleon" if is_napoleon else topic):
        if size > target * 4000:
            break
        art_title, parts = article(name)
        parts = [b for b in parts if b[0] == "h" or b[1] not in seen]
        if art_title in seen or not any(k == "p" for k, _ in parts):
            continue
        seen.add(art_title)
        seen.update(t for k, t in parts if k == "p")
        sources.append(art_title)
        blocks += [("c", art_title)] + parts
        size += sum(len(t) for _, t in parts)

    if not sources:
        raise RuntimeError("No source text could be downloaded. Check the internet connection.")

    credit = "Text drawn from English Wikipedia (CC BY-SA 4.0): " + ", ".join(sources) + "."
    pdf, pages = fit_deck(title_text, subtitle, credit, blocks, images, target)

    note = None
    if requested and requested > MAX_PAGES:
        note = f"Limit is {MAX_PAGES} pages. Made {pages}."
    elif pages != target:
        note = f"Made {pages} pages (requested {target})."
    return pdf, len(sources), note


# ---------- Mobile Streamlit App ----------
st.set_page_config(page_title="NEXORA Mobile", page_icon="✦", layout="centered", initial_sidebar_state="collapsed")
state = st.session_state
state.setdefault("chats", {m: [] for m in MODES})
state.setdefault("uploads", {m: [] for m in MODES})

css = """
.block-container {max-width:430px !important; padding:0.5rem 0.75rem 6.75rem !important;}
header[data-testid="stHeader"], div[data-testid="stBottom"] > div {background:transparent !important;}
.stButton > button, .stDownloadButton > button {
  background:rgba(30,36,51,.88) !important; color:#F8FAFC !important;
  border-radius:14px !important; min-height:44px !important; width:100% !important;
}
div[data-testid="stChatMessage"] {padding:0.45rem 0.65rem !important; border-radius:14px !important;}
"""
if BG_PATH.exists():
    b64 = base64.b64encode(BG_PATH.read_bytes()).decode()
    css += (
        '.stApp {background:linear-gradient(rgba(9,13,22,.42),rgba(9,13,22,.62)),'
        f'url("data:image/jpeg;base64,{b64}") center/cover fixed !important;}}'
    )
st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)

top_l, top_r = st.columns([4, 1])
with top_l:
    st.markdown("### NEXORA")
with top_r:
    if st.button("Clear", key="clear_top"):
        state.chats[st.session_state.get("mode", "PDF")].clear()
        st.rerun()

mode = st.radio("Mode", MODES, horizontal=True, label_visibility="collapsed", key="mode")
template = st.selectbox("PDF Layout", TEMPLATES, key="pdf_tpl") if mode == "PDF" else None

with st.expander(f"Attach files ({len(state.uploads[mode])})", expanded=False):
    picked = st.file_uploader(
        "Screenshots, PDFs, ZIPs, or notes",
        type=UPLOAD_TYPES,
        accept_multiple_files=True,
        key=f"up_{mode}",
    )
    if picked is not None:
        state.uploads[mode] = list(picked)

messages = state.chats[mode]
if st.sidebar.button("Clear current chat"):
    messages.clear()
    st.rerun()

if not messages:
    st.caption(f"{mode} ready · tap Attach files or enter a topic below.")

for i, msg in enumerate(messages):
    with st.chat_message(msg["role"]):
        st.write(msg["text"])
        if msg.get("data"):
            st.download_button(
                f"Download {msg['name']}",
                msg["data"],
                msg["name"],
                msg["mime"],
                key=f"dl_{mode}_{i}",
            )

prompt = st.chat_input(f"Ask NEXORA ({mode})...", key=f"in_{mode}")
if prompt is not None:
    prompt = prompt.strip()
    files = state.uploads[mode]
    messages.append({"role": "user", "text": prompt or f"Uploaded {len(files)} file(s)"})
    reply = {"role": "assistant"}
    try:
        with st.spinner("Building..."):
            if mode == "XLS":
                data, count, dates = build_upi_xlsx(files)
                reply.update(
                    text=f"Packed {count} screenshots across {dates} dates.",
                    data=data if count else None,
                    name="upi_transactions.xlsx",
                    mime=MIME_PREFIX + "spreadsheetml.sheet",
                )
            elif not prompt:
                reply["text"] = "Type a topic, e.g. Napoleon 100 pages."
            elif mode == "DOC":
                data, count = build_doc_bytes(prompt, files)
                reply.update(
                    text=f"DOC ready ({count} sources).",
                    data=data,
                    name="nexora_brief.docx",
                    mime=MIME_PREFIX + "wordprocessingml.document",
                )
            else:
                data, count, note = build_pdf_bytes(prompt, files, template=template)
                reply.update(
                    text=f"{template} PDF ready ({count} sources). {note or ''}".strip(),
                    data=data,
                    name="nexora_report.pdf",
                    mime="application/pdf",
                )
    except Exception as exc:
        reply["text"] = f"Failed: {exc}"
    messages.append(reply)
    st.rerun()
