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
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    Image as RLImage,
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

# ---------- Report PDF ----------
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


def clean(s):
    s = unicodedata.normalize("NFC", s or "")
    for a, b in (
        ("\u2013", "-"), ("\u2014", " - "), ("\u2018", "'"), ("\u2019", "'"),
        ("\u201c", '"'), ("\u201d", '"'), ("\u2212", "-"),
    ):
        s = s.replace(a, b)
    s = s.encode("cp1252", "ignore").decode("cp1252")
    s = re.sub(r"\(\s*[;,]?\s*\)", "", s)
    return re.sub(r"\s+", " ", s).strip()


def api(params):
    url = "https://en.wikipedia.org/w/api.php?" + urllib.parse.urlencode({**params, "format": "json"})
    req = urllib.request.Request(url, headers={"User-Agent": "NEXORA/1.3 (pdf builder)"})
    for attempt in range(3):
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception:
            time.sleep(1 + attempt * 2)
    return {}


def titles_for(topic):
    low = topic.lower()
    if "napoleon" in low and not re.search(r"\b(hill|iii)\b", low):
        return NAPOLEON
    found = api({"action": "query", "list": "search", "srsearch": topic, "srlimit": 30})
    return [x["title"] for x in found.get("query", {}).get("search", [])]


def article(title):
    """Return (title, [(kind, text), ...]) with every paragraph kept."""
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


BODY = style("body", 11.5, 17, alignment=4, spaceAfter=8, allowWidows=0, allowOrphans=0)
CHAPTER = style("chapter", 18, 23, "Times-Bold", spaceBefore=18, spaceAfter=10, keepWithNext=1)
SUB = style("sub", 13, 17, "Times-Bold", spaceBefore=8, spaceAfter=6, keepWithNext=1)


class Doc(BaseDocTemplate):
    def afterFlowable(self, f):
        if isinstance(f, Paragraph) and f.style.name == "chapter":
            self.notify("TOCEntry", (0, f.getPlainText(), self.page))


def footer(canvas, doc):
    if doc.page > 1:
        canvas.setFont("Times-Roman", 9)
        canvas.drawCentredString(A4[0] / 2, 30, str(doc.page))


def render(topic, blocks, images):
    buf = io.BytesIO()
    w, h = A4
    doc = Doc(buf, pagesize=A4, title=topic)
    frame = Frame(56, 56, w - 112, h - 112, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="page", frames=[frame], onPage=footer)])
    toc = TableOfContents()
    toc.levelStyles = [style("toc", 11, 17)]
    story = [
        Spacer(1, 220),
        Paragraph(escape(topic), style("title", 30, 37, "Times-Bold", alignment=1)),
        PageBreak(),
        Paragraph("Contents", style("ch", 18, 30, "Times-Bold")),
        toc,
        PageBreak(),
    ]
    styles = {"c": CHAPTER, "h": SUB, "p": BODY}
    story += [Paragraph(escape(text), styles[kind]) for kind, text in blocks]
    for img in images:
        data = io.BytesIO()
        img.save(data, format="PNG")
        scale = min((w - 112) / img.width, (h - 140) / img.height)
        story.append(RLImage(io.BytesIO(data.getvalue()), img.width * scale, img.height * scale))
    doc.multiBuild(story)
    return buf.getvalue(), doc.page


def trim(blocks):
    while blocks and blocks[-1][0] != "p":
        blocks = blocks[:-1]
    return blocks


def fit(topic, blocks, images, target):
    """Find the most content that fits in the requested page count."""
    pdf, pages = render(topic, blocks, images)
    if pages <= target:
        return pdf, pages
    lo, hi, best = 1, len(blocks), None
    while lo <= hi:
        mid = (lo + hi) // 2
        out = render(topic, trim(blocks[:mid]), images)
        if out[1] <= target:
            best, lo = out, mid + 1
        else:
            hi = mid - 1
    return best or (pdf, pages)


def wrap(original, parse_request, extract_files):
    def build(prompt, files, template="Report Deck"):
        if template != "Report Deck":
            return original(prompt, files, template=template)
        topic, _, requested = parse_request(prompt)
        if "napoleon" in topic.lower() and not re.search(r"\b(hill|iii)\b", topic.lower()):
            topic = "Napoleon: Birth, Life, Achievements and Death"
        target = min(requested or 10, MAX_PAGES)
        images = [img for _, img in extract_files(files)[0]]
        blocks, seen, sources, size = [], set(), [], 0
        for name in titles_for(topic if "Napoleon:" not in topic else "Napoleon"):
            if size > target * 4000:
                break
            title, parts = article(name)
            parts = [b for b in parts if b[0] == "h" or b[1] not in seen]
            if title in seen or not any(k == "p" for k, _ in parts):
                continue
            seen.add(title)
            seen.update(t for k, t in parts if k == "p")
            sources.append(title)
            blocks += [("c", title)] + parts
            size += sum(len(t) for _, t in parts)
        if not sources:
            raise RuntimeError("No source text could be downloaded. Check the internet connection.")
        credit = "Text drawn from these English Wikipedia articles (CC BY-SA 4.0): " + ", ".join(sources) + "."
        pdf, pages = fit(topic, [("p", credit)] + blocks, images, target)
        note = None
        if pages != target:
            note = f"Made {pages} pages (requested {target})."
        if requested and requested > MAX_PAGES:
            note = f"Limit is {MAX_PAGES} pages. Made {pages}."
        return pdf, len(sources), note
    return build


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


# ---------- Request parsing ----------
def parse_request(prompt):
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


# ---------- DOC ----------
def build_doc_bytes(prompt, files):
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
            if kind == "h":
                doc.add_heading(text, 2)
            else:
                doc.add_paragraph(text)
    if not sources:
        raise RuntimeError("No source text could be downloaded.")
    doc.add_paragraph("Source: English Wikipedia (CC BY-SA 4.0).")
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue(), sources


# ---------- Resume / Letter PDF ----------
def build_simple_pdf(prompt, files, template="Letter"):
    topic, _, _ = parse_request(prompt)
    titles = titles_for(topic)
    title, blocks = article(titles[0]) if titles else (topic, [])
    paras = [t for k, t in blocks if k == "p"][:5]
    if not paras:
        raise RuntimeError("No source text could be downloaded.")
    content = [("c", topic)] + [("p", p) for p in paras] + [("p", f"Source: Wikipedia, {title} (CC BY-SA 4.0).")]
    out = io.BytesIO()
    frame = Frame(56, 56, A4[0] - 112, A4[1] - 112)
    doc = BaseDocTemplate(out, pagesize=A4)
    doc.addPageTemplates([PageTemplate(frames=[frame])])
    styles = {"c": CHAPTER, "p": BODY}
    doc.build([Paragraph(escape(t), styles[k]) for k, t in content])
    return out.getvalue(), 1, None


build_pdf_bytes = wrap(build_simple_pdf, parse_request, extract_files)


# ---------- App ----------
MODES = ("XLS", "DOC", "PDF")
TEMPLATES = ("Report Deck", "Resume", "Letter")
BG = Path(__file__).resolve().parent / "4f0149c8c6cd312cc01daaa908814d49.jpg.jpeg"
MIME = "application/vnd.openxmlformats-officedocument."

st.set_page_config(page_title="NEXORA", page_icon="✦", layout="centered", initial_sidebar_state="collapsed")
state = st.session_state
state.setdefault("chats", {m: [] for m in MODES})

css = """
.block-container {max-width:560px !important; padding:0.75rem 1rem 6.5rem !important;}
header[data-testid="stHeader"], div[data-testid="stBottom"] > div {background:transparent !important;}
.stButton > button, .stDownloadButton > button {background:rgba(30,36,51,.82) !important; color:#F8FAFC !important; border-radius:12px !important;}
"""
if BG.exists():
    data = base64.b64encode(BG.read_bytes()).decode()
    css += (
        '.stApp {background:linear-gradient(rgba(9,13,22,.34),rgba(9,13,22,.52)),'
        f'url("data:image/jpeg;base64,{data}") center/cover fixed !important;}}'
    )
st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)

st.title("NEXORA")
mode = st.radio("Mode", MODES, horizontal=True, key="mode")
template = st.selectbox("PDF Layout", TEMPLATES) if mode == "PDF" else None
messages = state.chats[mode]
if st.sidebar.button("Clear current chat"):
    messages.clear()

if not messages:
    st.info(f"{mode} mode is ready. Attach files or type a topic.")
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

sent = st.chat_input(
    f"Ask NEXORA ({mode})...",
    accept_file="multiple",
    file_type=["png", "jpg", "jpeg", "webp", "pdf", "zip", "csv", "txt", "md"],
    key=f"in_{mode}",
)
if sent:
    prompt, files = (sent.text or "").strip(), list(sent.files)
    messages.append({"role": "user", "text": prompt or "Uploaded files"})
    reply = {"role": "assistant"}
    try:
        with st.spinner("Working... large PDFs can take a few minutes."):
            if mode == "XLS":
                data, count, dates = build_upi_xlsx(files)
                reply.update(
                    text=f"Packed {count} screenshots across {dates} dates.",
                    data=data if count else None,
                    name="upi_transactions.xlsx",
                    mime=MIME + "spreadsheetml.sheet",
                )
            elif not prompt:
                reply["text"] = "Type a topic, for example: Napoleon 100 pages"
            elif mode == "DOC":
                data, count = build_doc_bytes(prompt, files)
                reply.update(
                    text=f"DOC ready ({count} sources).",
                    data=data,
                    name="nexora_brief.docx",
                    mime=MIME + "wordprocessingml.document",
                )
            else:
                data, count, note = build_pdf_bytes(prompt, files, template=template)
                reply.update(
                    text=f"{template} PDF ready ({count} sources). {note or ''}",
                    data=data,
                    name="nexora_report.pdf",
                    mime="application/pdf",
                )
    except Exception as exc:
        reply["text"] = f"Failed: {exc}"
    messages.append(reply)
    st.rerun()
