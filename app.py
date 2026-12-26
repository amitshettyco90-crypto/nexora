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
    Paragraph,
    SimpleDocTemplate,
    Spacer,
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
HEADERS = {"User-Agent": "Nexora/0.8 (https://github.com/amitshettyco90-crypto/nexora)"}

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


def load_image_uri() -> str:
    candidates = [
        "b69b9a52-8626-40aa-8955-5f69b74c01dd.jpg",
        "assets/nexora_hero.png",
        "assets/nexora_bg.png",
        "7eb1de9d2ca2fef07c1c689fa7ccf543.jpg",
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


def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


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


def unpack_uploads(uploaded_files):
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
                    for info in z
