import io
from datetime import datetime
from urllib.parse import quote_plus
from xml.sax.saxutils import escape

import openpyxl
import requests
import streamlit as st
import trafilatura
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

MAX_BYTES = 3 * 1024 * 1024
TIMEOUT_SEC = 10
MAX_URLS = 10


def parse_urls(raw_text: str) -> tuple[list[str], list[str]]:
    valid, skipped, seen = [], [], set()
    for line in raw_text.splitlines():
        url = line.strip()
        if not url:
            continue
        if not url.startswith(("http://", "https://")):
            skipped.append(f"{url} (must start with http:// or https://)")
            continue
        if url in seen:
            continue
        seen.add(url)
        valid.append(url)
    if len(valid) > MAX_URLS:
        skipped.append(f"Capped to first {MAX_URLS} URLs.")
        valid = valid[:MAX_URLS]
    return valid, skipped


def extract_page(url: str) -> dict:
    try:
        resp = requests.get(
            url,
            timeout=TIMEOUT_SEC,
            headers={"User-Agent": "Mozilla/5.0 (compatible; Nexora/0.2)"},
            stream=True,
        )
        resp.raise_for_status()
        content_type = resp.headers.get("Content-Type", "")
        if "text/html" not in content_type.lower():
            return {"url": url, "ok": False, "error": f"Unsupported type: {content_type}"}
        raw = resp.raw.read(MAX_BYTES + 1, decode_content=True)
        if len(raw) > MAX_BYTES:
            return {"url": url, "ok": False, "error": "Page too large (> 3 MB)"}
        html = raw.decode(resp.encoding or "utf-8", errors="replace")
        text = trafilatura.extract(html, include_links=False, include_tables=False)
        if not text or len(text.split()) < 30:
            return {"url": url, "ok": False, "error": "Very little text found (blocked or JS-only)"}
        paragraphs = [p.strip() for p in text.splitlines() if p.strip()]
        return {"url": url, "ok": True, "text": text, "paragraphs": paragraphs, "words": len(text.split())}
    except Exception as e:
        return {"url": url, "ok": False, "error": str(e)}


def safe_excel(value: str) -> str:
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def build_docx(topic: str, sources: list[dict]) -> bytes:
    doc = Document()
    doc.add_heading(f"Nexora Report: {topic}", level=0)
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    doc.add_paragraph(f"Sources included: {len(sources)}")
    for i, s in enumerate(sources, 1):
        doc.add_heading(f"Source {i} ({s['words']} words)", level=1)
        doc.add_paragraph(f"URL: {s['url']}")
        for p in s["paragraphs"]:
            doc.add_paragraph(p)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_pdf(topic: str, sources: list[dict]) -> bytes:
    buf = io.BytesIO()
    pdf = SimpleDocTemplate(buf, pagesize=A4, title=f"Nexora - {topic}")
    styles = getSampleStyleSheet()
    story = [
        Paragraph(escape(f"Nexora Report: {topic}"), styles["Title"]),
        Paragraph(escape(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} | Sources: {len(sources)}"), styles["Normal"]),
        Spacer(1, 12),
    ]
    for i, s in enumerate(sources, 1):
        story.append(Paragraph(escape(f"Source {i} ({s['words']} words)"), styles["Heading2"]))
        story.append(Paragraph(escape(s["url"]), styles["Italic"]))
        story.append(Spacer(1, 6))
        for p in s["paragraphs"]:
            story.append(Paragraph(escape(p), styles["Normal"]))
            story.append(Spacer(1, 4))
        story.append(Spacer(1, 10))
    pdf.build(story)
    return buf.getvalue()


def build_xlsx(topic: str, sources: list[dict]) -> bytes:
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Topic", safe_excel(topic)])
    ws_sum.append(["Generated", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws_sum.append([])
    ws_sum.append(["Source #", "URL", "Word Count"])
    for i, s in enumerate(sources, 1):
        ws_sum.append([i, safe_excel(s["url"]), s["words"]])
    ws_sum.append(["Total", f"=COUNTA(B5:B{4 + len(sources)})", f"=SUM(C5:C{4 + len(sources)})"])
    ws_sum.column_dimensions["A"].width = 12
    ws_sum.column_dimensions["B"].width = 60
    ws_sum.column_dimensions["C"].width = 14

    ws_data = wb.create_sheet("Content")
    ws_data.append(["Source #", "URL", "Paragraph #", "Text"])
    for i, s in enumerate(sources, 1):
        for j, p in enumerate(s["paragraphs"], 1):
            ws_data.append([i, safe_excel(s["url"]), j, safe_excel(p)])
    ws_data.column_dimensions["B"].width = 40
    ws_data.column_dimensions["D"].width = 90

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# --- UI ---
st.set_page_config(page_title="Nexora", page_icon="📄", layout="centered")
st.title("Nexora")
st.caption("Research to Reality — Open-source PDF, Word & Excel generator")

topic = st.text_input("1. Research topic", placeholder="e.g. Solar energy in India")
if topic.strip():
    search_url = f"https://www.google.com/search?q={quote_plus(topic.strip())}"
    st.link_button("Open Google Search for this topic", search_url)

raw_urls = st.text_area(
    "2. Paste approved URLs (one per line, max 10)",
    placeholder="https://en.wikipedia.org/wiki/Solar_power_in_India",
    height=130,
)

if st.button("Extract & Prepare Documents", type="primary"):
    valid_urls, skipped = parse_urls(raw_urls)
    for msg in skipped:
        st.warning(f"Skipped: {msg}")
    if not valid_urls:
        st.error("Paste at least one valid URL starting with http:// or https://")
    else:
        results = []
        with st.status("Extracting approved webpages...", expanded=True) as status:
            for u in valid_urls:
                st.write(f"Reading: {u}")
                res = extract_page(u)
                results.append(res)
                if res["ok"]:
                    st.success(f"OK ({res['words']} words): {u}")
                else:
                    st.error(f"Failed ({res['error']}): {u}")
            status.update(label="Extraction complete!", state="complete")
        st.session_state["topic"] = topic.strip() or "Research Topic"
        st.session_state["ok_sources"] = [r for r in results if r["ok"]]

ok_sources = st.session_state.get("ok_sources", [])
if ok_sources:
    active_topic = st.session_state.get("topic", "Research Topic")
    st.subheader(f"3. Download documents ({len(ok_sources)} source(s) ready)")
    slug = "".join(c if c.isalnum() else "_" for c in active_topic.lower()).strip("_") or "nexora"

    col1, col2, col3 = st.columns(3)
    with col1:
        st.download_button(
            "Download Word (.docx)",
            data=build_docx(active_topic, ok_sources),
            file_name=f"{slug}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    with col2:
        st.download_button(
            "Download PDF (.pdf)",
            data=build_pdf(active_topic, ok_sources),
            file_name=f"{slug}.pdf",
            mime="application/pdf",
        )
    with col3:
        st.download_button(
            "Download Excel (.xlsx)",
            data=build_xlsx(active_topic, ok_sources),
            file_name=f"{slug}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
