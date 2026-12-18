#!/usr/bin/env python3
"""
Academic PDF Renamer
====================
Reads each PDF in a folder (title, authors, year) and renames it to

    "FirstAuthor Year - Title.pdf"

Safe by design:
  * Preview first. Nothing is renamed until you press Apply (GUI) or pass --apply (CLI).
  * Every rename is written to an undo log, so a whole run can be reversed.
  * Names are Windows-safe and kept under the Windows path limit.
  * Notes you typed into old file names (for example Arabic words like "هام") can be kept.

Usage
-----
  GUI:  python pdf_renamer.py
  CLI:  python pdf_renamer.py "C:\\Papers"                 (preview only)
        python pdf_renamer.py "C:\\Papers" --apply         (rename)
        python pdf_renamer.py "C:\\Papers" -r --online      (subfolders + Crossref lookup)
        python pdf_renamer.py --undo "C:\\Papers\\.pdf_renamer_undo_20260101-120000.json"
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import json
import os
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
from collections import Counter
from dataclasses import dataclass, field, asdict
from pathlib import Path

__version__ = "1.1.0"

try:
    import pymupdf  # PyMuPDF >= 1.24
except ImportError:  # pragma: no cover
    try:
        import fitz as pymupdf  # older PyMuPDF
    except ImportError:
        pymupdf = None

# --------------------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------------------
DEFAULT_TEMPLATE = "{author} {year} - {title}"
MAX_PATH = 240            # stay below Windows MAX_PATH (260) with some headroom
MAX_TITLE_WORDS = 14
UNDO_PREFIX = ".pdf_renamer_undo_"

INVALID_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
ARABIC_RUN = re.compile(r"[\u0600-\u06FF][\u0600-\u06FF\s]*")
YEAR_RE = re.compile(r"(?<!\d)(19[5-9]\d|20[0-4]\d)(?!\d)")
DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>,;]+)", re.I)
STOPWORDS_END = {"to", "of", "the", "and", "for", "in", "on", "by", "with", "a", "an",
                 "from", "using", "at", "as", "its", "than", "versus", "vs", "under", "into", "via"}
SMALL_WORDS = {"a", "an", "and", "as", "at", "but", "by", "for", "from", "in", "into", "of",
               "on", "or", "the", "to", "vs", "via", "with"}

# Metadata / heading text that is clearly NOT a real title
BAD_TITLE = re.compile(
    r"(microsoft word|untitled|\.docx?$|\.pdf$|\.indd|^document\d*$|^doi|^pii|^s\d{4}|^\d+$|"
    r"^title$|^layout|^pone\.|^fmicb|^ijms|^manuscript|^paper$|^tmp|^c:\\|^arial|^print|"
    r"^slide|^presentation|^powerpoint|^chapter \d+$|^table of contents|^contents$|"
    r"^abstract$|^article$|^research article$|^original article$|^review$|^open access$|"
    r"^journal of|^proceedings|^vol\.|^volume|^www\.|^http|elsevier|springer|wiley|"
    r"^copyright|^received|^accepted|^downloaded|^citation|^research paper$|^short communication$|"
    r"^letter$|^original research$|^mini.?review$|^methods$|^protocol$|^note$|public access|"
    r"author manuscript|electronic theses|^for research use only|^product sheet|^supplementary)",
    re.I,
)
BAD_AUTHOR = re.compile(
    r"\b(microsoft|adobe|acrobat|word|user|admin|owner|elsevier|springer|wiley|editor|administrator|"
    r"unknown|anonymous|pdf|scanner|hp|canon|xerox|journal|press|publishing|ltd|inc|copyright|apowersoft|"
    r"nitro|ghostscript|latex|tex|arbortext|3b2|pdfsharp|itext|libreoffice|openoffice|cairo|pubmed|"
    r"medline|researchgate|nature publishing|frontiers|mdpi|plos)\b|^\W*$|\d{3,}",
    re.I,
)
AFFIL_WORDS = re.compile(
    r"(universit|institut|department|dept\.|faculty|college|school|laborator|centre|center|"
    r"hospital|research|ministry|academy|gmbh|inc\.|ltd|e-?mail|@|street|road|avenue|"
    r"abstract|keywords|received|accepted|introduction|correspond|doi|http|journal|volume|"
    r"\bvol\b|issn|copyright|©|published|article|review|editor|citation)",
    re.I,
)


# --------------------------------------------------------------------------------------
# Data model
# --------------------------------------------------------------------------------------
@dataclass
class PdfInfo:
    path: str
    title: str = ""
    author: str = ""          # first author's surname
    year: str = ""
    doi: str = ""
    source: str = ""          # where the info came from (metadata / text / crossref)
    note: str = ""            # user note kept from the old file name
    error: str = ""


@dataclass
class Plan:
    path: str                 # current full path
    new_name: str             # proposed file name (no folder)
    info: PdfInfo = field(default_factory=lambda: PdfInfo(""))
    status: str = "rename"    # rename | same | skip | error
    reason: str = ""

    @property
    def old_name(self) -> str:
        return os.path.basename(self.path)


# --------------------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------------------
def clean_spaces(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("\u00ad", "")).strip()


_TRANSLIT = str.maketrans({"ł": "l", "Ł": "L", "ø": "o", "Ø": "O", "ß": "ss", "đ": "d", "Đ": "D",
                           "ı": "i", "æ": "ae", "Æ": "Ae", "œ": "oe", "Œ": "Oe", "þ": "th", "ð": "d"})


def strip_accents(s: str) -> str:
    """Pietiäinen -> Pietiainen, Jałowiecki -> Jalowiecki (keeps file names portable)."""
    s = s.translate(_TRANSLIT)
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def looks_like_title(t: str) -> bool:
    t = clean_spaces(t)
    if len(t) < 12 or len(t) > 300:
        return False
    if BAD_TITLE.search(t):
        return False
    words = t.split()
    if len(words) < 3:
        return False
    letters = sum(ch.isalpha() for ch in t)
    if letters < 0.6 * len(t.replace(" ", "")):
        return False
    # file-name-like strings: lots of underscores / no spaces
    if t.count("_") >= 2 or re.fullmatch(r"[\w\-.]+", t):
        return False
    return True


def smart_title_case(t: str) -> str:
    """Title-case ALL-CAPS headings; leave normal headings alone (keeps gene/species names)."""
    letters = [c for c in t if c.isalpha()]
    if letters and sum(c.isupper() for c in letters) / len(letters) > 0.8:
        out = []
        for i, w in enumerate(t.lower().split()):
            out.append(w if (i and w in SMALL_WORDS) else w[:1].upper() + w[1:])
        return " ".join(out)
    return t


def surname_from(name: str) -> str:
    """'Barry R. Bochner' -> 'Bochner'; 'Bochner, B. R.' -> 'Bochner'; 'B.R. Bochner' -> 'Bochner'."""
    name = clean_spaces(re.sub(r"[\d\*†‡§¶#,]+$", "", name))
    name = re.sub(r"[\d\*†‡§¶#]+", " ", name)
    name = clean_spaces(re.sub(r",?\s+(Jr|Sr|II|III|IV)\.?$", "", clean_spaces(name)))
    if not name:
        return ""
    if "," in name:                     # "Surname, Given"
        cand = name.split(",")[0]
    else:
        parts = [p for p in name.split() if not re.fullmatch(r"[A-Z]\.?(-[A-Z]\.?)?|[A-Z]{1,3}", p)]
        if not parts:
            return ""
        # handle particles: "von Eiff", "de la Cruz", "Van Assche"
        cand = parts[-1]
        if len(parts) >= 2 and parts[-2].lower() in {"von", "van", "de", "da", "del", "der", "di", "la", "le", "du", "dos"}:
            cand = parts[-2] + " " + parts[-1]
    cand = clean_spaces(cand.strip(".-'’"))
    cand = re.sub(r"(?<=[a-z])ID$", "", cand)                       # ORCID icon text: "AnsariID"
    if not cand or len(cand) < 2 or not re.search(r"[A-Za-z\u00C0-\u024F]", cand):
        return ""
    if cand.isupper() and len(cand) > 3:
        cand = cand.title()
    return cand


def first_author_from_list(s: str) -> str:
    s = clean_spaces(s)
    if not s or BAD_AUTHOR.search(s) and not re.search(r"[A-Z][a-z]+ [A-Z][a-z]+", s):
        return ""
    first = re.split(r";| and | & |\band\b|,\s*(?=[A-Z][a-z]+\s+[A-Z])", s)[0]
    # "Bochner, Barry R." is one name -> keep comma form if only two parts
    if ";" not in s and s.count(",") == 1 and len(s.split()) <= 4:
        first = s
    return surname_from(first)


def year_from_pdf_date(d: str) -> str:
    m = re.match(r"D:(\d{4})", d or "")
    if m and 1950 <= int(m.group(1)) <= _dt.date.today().year + 1:
        return m.group(1)
    return ""


def safe_filename(s: str) -> str:
    s = INVALID_CHARS.sub(" ", s)
    s = s.replace("\u2013", "-").replace("\u2014", "-").replace("\u2019", "'")
    s = clean_spaces(s).strip(" .")
    return s


# --------------------------------------------------------------------------------------
# Extraction
# --------------------------------------------------------------------------------------
SPACING_MARKS = re.compile(r"\s?[\u00B4\u02DB\u00A8\u02C7\u02D8\u0060\u02DC\u02D9\u02DA\u00B8](?=\w)")
COMMON_WORDS = set("""
january february march april may june july august september october november december
jan feb mar apr jun jul aug sep sept oct nov dec date number testing analysis device method
methods system systems patent patents united states america office inventor inventors assignee
abstract introduction results discussion summary background keywords materials table figure
university department institute college school laboratory hospital center centre research
california berkeley dublin london paris new york usa uk china japan india germany italy france
spain egypt kuwait saudi arabia canada australia brazil poland netherlands
the and for with from that this which their using based study studies review article chapter
journal volume issue page pages edition editor editors book books press publication published
online open access copyright rights reserved license author authors correspondence email
microbiology microbial bacteria bacterial biology biological applied environmental clinical
phenotype phenotypic microarray microarrays biolog omnilog plates plate cells cell growth
pubmed medline scholar google crossref researchgate available retrieved citations reads
incubating labeling management protocols second third first application applications
equipment blvd boulevard reduction union environment instructions procedures procedure
service technical sciences science national international society foundation company
manuscript box way pack kit phosphotransferase public access nih hhs supplementary
""".split())


def _fix_text(t: str) -> str:
    return clean_spaces(SPACING_MARKS.sub("", t))


def _page_lines(page):
    """Return [(font_size, y, text)] lines of a page. Uses word boxes when a PDF stores text without spaces."""
    out = []
    try:
        d = page.get_text("dict")
        words = page.get_text("words")
    except Exception:
        return out
    for b in d.get("blocks", []):
        for l in b.get("lines", []):
            spans = [s for s in l.get("spans", []) if s.get("text", "").strip()]
            if not spans:
                continue
            big = max(s["size"] for s in spans)
            raw = clean_spaces("".join(sp["text"] for sp in spans))
            if len(raw) > 14 and raw.count(" ") < len(raw) / 14:
                # this PDF stores no spaces: rebuild the line from word boxes, then split "BarryR.Bochner"
                x0, y0, x1, y1 = l["bbox"]
                ws = [w for w in words if x0 - 1 <= (w[0] + w[2]) / 2 <= x1 + 1 and y0 - 1 <= (w[1] + w[3]) / 2 <= y1 + 1]
                ws.sort(key=lambda w: w[0])
                text = clean_spaces(" ".join(w[4] for w in ws)) if ws else raw
                text = re.sub(r"(?<=[a-z])(?=[A-Z])|(?<=\.)(?=[A-Z][a-z])", " ", text)
            else:
                parts = []
                for sp in spans:   # superscript affiliation marks become separators: "Wragg^a" -> "Wragg ,"
                    st = sp["text"].strip()
                    sup = (sp.get("flags", 0) & 1) or (sp["size"] < big * 0.8 and re.fullmatch(r"[\da-h,*†‡§¶#\s]{1,6}", st or "x"))
                    parts.append(" , " if sup and st else sp["text"])
                text = clean_spaces(re.sub(r"(\s*,\s*){2,}", " , ", "".join(parts))).strip(" ,")
            out.append((round(big, 1), l["bbox"][1], _fix_text(text)))
    return out


def title_from_layout(lines, page_height: float) -> tuple[str, int, float]:
    """Largest-font text in the top part of the page = title. Returns (title, last line index, font size)."""
    if not lines:
        return "", -1, 0
    cands = [(s, y, t, i) for i, (s, y, t) in enumerate(lines)
             if y < page_height * 0.75 and len(t) > 2 and not BAD_TITLE.search(t)]
    if not cands:
        return "", -1, 0
    sizes = sorted({c[0] for c in cands}, reverse=True)
    for size in sizes[:4]:
        group = [c for c in cands if abs(c[0] - size) < 0.6]
        first = group[0]
        title_parts, last_i, last_y = [first[2]], first[3], first[1]
        for c in group[1:]:
            if c[3] <= last_i + 2 and c[1] - last_y < size * 2.2:
                title_parts.append(c[2]); last_i = c[3]; last_y = c[1]
            else:
                break
        title = clean_spaces(" ".join(title_parts))
        if looks_like_title(title):
            return title, last_i, size
    return "", -1, 0


def plausible_surname(s: str) -> bool:
    s = s.strip()
    if not s or len(s) < 2 or len(s) > 30:
        return False
    if s.split()[-1].lower() in COMMON_WORDS or s.lower() in COMMON_WORDS:
        return False
    if BAD_AUTHOR.search(s):
        return False
    if not all(c.isalpha() or c in " '-\u2019" for c in s):
        return False
    return s.split()[-1][0].isupper()


PARTICLES = {"von", "van", "de", "da", "del", "der", "di", "la", "le", "du", "dos", "den", "ter", "al", "el", "bin", "ibn"}


def _name_chunk_ok(chunk: str) -> bool:
    toks = chunk.split()
    if not 2 <= len(toks) <= 5:
        return False
    has_full = False
    for w in toks:
        w2 = w.strip(".'’-")
        if not w2:
            return False
        if w2.lower() in PARTICLES:
            continue
        if re.fullmatch(r"[A-Z](?:\.?-?[A-Z])*\.?", w):         # initials: R. / R.B. / J-P.
            continue
        if not w2[0].isupper() or not any(c.islower() for c in w2) or not all(c.isalpha() or c in "-'’" for c in w2):
            return False
        if w2.lower() in COMMON_WORDS:
            return False
        has_full = True
    return has_full


def author_from_layout(lines, after_index: int, title: str = "") -> str:
    """The author line normally follows the title: 'Name A. Surname1*, Name B. Surname2 and ...'.
    Returns the first author's surname, or '' when unsure."""
    for s, y, t in lines[after_index + 1: after_index + 8]:
        if AFFIL_WORDS.search(t) or len(t) < 5:
            continue
        t2 = re.sub(r"\b([A-Z])\.(?=[A-Z])", r"\1. ", t)                           # C.D.Cruz -> C. D. Cruz
        t2 = re.sub(r"[\d\*†‡§¶#¤|]+", " , ", t2)                                    # superscript marks
        t2 = re.sub(r"\b([A-Z\u00C0-\u00DE\u0100-\u017F])([A-Z\u00C0-\u00DE\u0100-\u017F]{2,})\b",
                    lambda m: m.group(1) + m.group(2).lower(), t2)                  # BARRY -> Barry
        words = re.findall(r"[^\W\d_][\w'’\-]*", t2)
        if len(words) < 2:
            continue
        lowers = [w for w in words if w[0].islower() and w.lower() not in PARTICLES | {"and"} and len(w) > 1]
        if len(lowers) > max(1, len(words) * 0.15):
            continue                                                                  # a sentence, not names
        chunks = re.split(r"\s*(?:,|;|&|·|•|\||\band\b|\bund\b|\bet\b)\s*", t2, flags=re.I)
        for ch in chunks:
            ch = clean_spaces(re.sub(r"(?:^|\s)[a-h](?=\s|$)", " ", ch))             # stray affiliation letters
            if not ch:
                continue
            if _name_chunk_ok(ch):
                sur = surname_from(ch)
                if plausible_surname(sur) and sur.lower() not in title.lower():
                    return sur
            break                     # only the FIRST name on the line counts
    return ""


def metadata_author(ma: str, page_text: str) -> str:
    """Use the PDF's Author field only if that surname is printed in the document (filters user names)."""
    ma = clean_spaces(re.sub(r"(?<=[a-z])ID\b", "", ma or ""))
    if not ma or BAD_AUTHOR.search(ma):
        return ""
    if " " not in ma and "," not in ma:          # single token = usually a computer user name
        return ""
    sur = first_author_from_list(ma)
    if not plausible_surname(sur):
        return ""
    if strip_accents(sur).lower() not in strip_accents(page_text).lower().replace(" ", "") and sur.lower() not in page_text.lower():
        return ""
    return sur


PATENT_RE = re.compile(r"united\s+states\s+patent|patent\s+application\s+publication|european\s+patent|google\s+patents", re.I)


MONTH_DATE = r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s*\d{1,2},\s*((?:19|20)\d\d)"


def patent_info(text: str, fname: str) -> dict:
    """Pull number, first inventor, year and title from a patent's first page."""
    t = clean_spaces(text)
    num = ""
    m = re.search(r"\b(US|EP|WO)\s*(\d{4}\s?/?\s?\d{6,7}|[\d,]{7,11})\s*([AB]\d)?", fname, re.I) or \
        re.search(r"\b(US|EP|WO)\s*(\d{4}\s?/?\s?\d{6,7}|[\d,]{7,11})\s*([AB]\d)?", t)
    if m:
        num = m.group(1).upper() + re.sub(r"[,\s/]", "", m.group(2)) + (m.group(3) or "").upper()
    else:
        m = re.search(r"Patent\s+Number[:\s]+([\d,]{7,11})", t, re.I)
        if m:
            num = "US" + m.group(1).replace(",", "")
    year = ""
    m = re.search(r"(?:Date\s+of\s+Patent|Patented|Pub\.\s*Date|Publication\s+Date)[^.]{0,60}?" + MONTH_DATE, t, re.I) \
        or re.search(MONTH_DATE, t)
    if m:
        year = m.group(1)
    inv = ""
    m = re.search(r"Inventors?(?:\(s\))?\s*:\s*([A-Z][A-Za-z.\- ]{3,60}?)\s*[,;(]", t)
    if m:
        inv = surname_from(m.group(1))
    if not plausible_surname(inv):
        m = re.search(r"Patent\s*(?:Application\s+Publication\s*)?\(?19\)?\s+([A-Z][a-z]+)(?:\s+et\s+al\.?)?\b", t)
        inv = m.group(1) if m else ""
    if not plausible_surname(inv):
        m = re.search(r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+)+),\s+[A-Z][a-z]+.{0,40}?(?:assignor|Calif|N\.J\.|N\.Y\.)", t)
        inv = surname_from(m.group(1)) if m else ""
    title = ""
    m = re.search(r"\(?54\)?\s*([A-Z][A-Z0-9 ,.;:\-'/()]{8,250}?)\s*\(?7[1-6]\)?\s*(?:Inventor|Applicant|Assignee)", t)
    if not m:
        m = re.search(r"(?:\d,\d{3},\d{3}\s+)([A-Z][A-Z0-9 ,\-'/]{8,200}?)\s+(?=[A-Z][a-z])", t)
    if m:
        title = re.sub(r"\b\d+/\w+\b|\b[A-Z]?\d[\d /]*\b|European Pat\. Off\.?|WIPO\.?", " ", m.group(1))
        title = smart_title_case(clean_spaces(title).strip(" ,.;:"))
    return {"number": num, "year": year, "inventor": inv if plausible_surname(inv) else "", "title": title}


def researchgate_cover(page_text: str):
    """ResearchGate adds a cover page. Return (title, year) from it, or None."""
    if "researchgate.net/publication" not in page_text[:400]:
        return None
    lines = [clean_spaces(l) for l in page_text.splitlines() if l.strip()]
    title, year = [], ""
    for l in lines[1:8]:
        if re.match(r"(Article|Chapter|Conference ?Paper|Thesis|Book|Preprint|Technical ?Report|Poster|Presentation|Data|Method)\s*(in\b|in[A-Z]|·)", l):
            m = re.search(r"(19[5-9]\d|20[0-4]\d)", l)
            year = m.group(1) if m else ""
            break
        title.append(l)
    return clean_spaces(" ".join(title)), year


def year_from_text(text: str) -> str:
    this_year = _dt.date.today().year
    pats = [
        r"(?:©|\(c\)|copyright)\s*(?:by\s*)?(19[5-9]\d|20[0-4]\d)",
        r"published(?: online)?[:\s]+(?:\d{1,2}\s+)?(?:[A-Za-z]+\s+)?(?:\d{1,2},?\s+)?(19[5-9]\d|20[0-4]\d)",
        r"accepted[:\s]+(?:\d{1,2}\s+)?(?:[A-Za-z]+\s+)?(?:\d{1,2},?\s+)?(19[5-9]\d|20[0-4]\d)",
        r"received[:\s]+(?:\d{1,2}\s+)?(?:[A-Za-z]+\s+)?(?:\d{1,2},?\s+)?(19[5-9]\d|20[0-4]\d)",
        r"\b(?:vol\.?|volume)\s*\d+[^\n]{0,40}?\((19[5-9]\d|20[0-4]\d)\)",
        r"\((19[5-9]\d|20[0-4]\d)\)\s*\d+[:,]",
    ]
    for p in pats:
        m = re.search(p, text, re.I)
        if m and int(m.group(1)) <= this_year + 1:
            return m.group(1)
    years = [y for y in YEAR_RE.findall(text[:3000]) if int(y) <= this_year + 1]
    if years:
        return Counter(years).most_common(1)[0][0]
    return ""


def crossref_lookup(doi: str, timeout: float = 8.0) -> dict:
    """Ask Crossref for the official title / authors / year of a DOI (needs internet)."""
    url = "https://api.crossref.org/works/" + urllib.parse.quote(doi)
    req = urllib.request.Request(url, headers={"User-Agent": f"academic-pdf-renamer/{__version__} (mailto:none)"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        msg = json.load(r)["message"]
    title = clean_spaces((msg.get("title") or [""])[0])
    author = ""
    for a in msg.get("author", []):
        if a.get("sequence") == "first" or not author:
            author = a.get("family") or a.get("name") or ""
            if a.get("sequence") == "first":
                break
    year = ""
    for k in ("published-print", "published-online", "issued", "created"):
        parts = (msg.get(k) or {}).get("date-parts") or []
        if parts and parts[0] and parts[0][0]:
            year = str(parts[0][0]); break
    return {"title": title, "author": author, "year": year}


def doi_from_filename(fname: str) -> str:
    """'10.1093@bioinformatics@btn210.pdf' or '10.1128@JB.188.2.687-693.2006.pdf' -> DOI."""
    m = re.search(r"(10\.\d{4,9})@(.+?)(?:\.pdf)?$", fname, re.I)
    if m:
        return (m.group(1) + "/" + m.group(2).replace("@", "/")).rstrip(".")
    return ""


def extract_info(path: str, online: bool = False, keep_notes: bool = True) -> PdfInfo:
    info = PdfInfo(path=path)
    fname = os.path.basename(path)
    if keep_notes:
        notes = [clean_spaces(n) for n in ARABIC_RUN.findall(os.path.splitext(fname)[0]) if clean_spaces(n)]
        info.note = " ".join(notes)
    if pymupdf is None:
        info.error = "PyMuPDF is not installed (pip install pymupdf)"
        return info
    try:
        doc = pymupdf.open(path)
    except Exception as e:
        info.error = f"cannot open: {e}"
        return info
    try:
        if doc.needs_pass:
            info.error = "password protected"
            return info
        meta = doc.metadata or {}
        pages = [doc[i].get_text() for i in range(min(3, len(doc)))]
        text = "\n".join(pages[:2])
        main = 0                                   # page that holds the real first page
        rg = researchgate_cover(pages[0]) if pages else None
        if rg and len(doc) > 1:
            main = 1
            text = "\n".join(pages[1:3])
        lines = _page_lines(doc[main]) if len(doc) else []
        page_h = doc[main].rect.height if len(doc) else 800

        m = DOI_RE.search(meta.get("subject", "") + " " + "\n".join(pages)[:8000])
        info.doi = m.group(1).rstrip(".)]") if m else doi_from_filename(fname)

        # Patents have their own layout
        if PATENT_RE.search(pages[0][:1500] if pages else ""):
            pi = patent_info(pages[0], fname)
            if pi["number"]:
                mtp = clean_spaces(meta.get("title", ""))
                if not looks_like_title(mtp) or re.search(r"\d{6,}", mtp):
                    mtp = ""
                info.title = clean_spaces(pi["number"] + " " + (pi["title"] or mtp))
                info.author = pi["inventor"]
                info.year = pi["year"]
                info.source = "patent"
                return info

        # Title: metadata vs. biggest text on the page
        mt = _fix_text(meta.get("title", ""))
        lt, last_i, _size = title_from_layout(lines, page_h)
        if rg and rg[0] and looks_like_title(rg[0]):
            info.title, info.source = rg[0], "researchgate"
        elif looks_like_title(mt) and not (lt and len(lt) > len(mt) * 1.8):
            # trust metadata only if its words are printed on the page
            mw = set(re.findall(r"[a-z]{4,}", mt.lower()))
            pw = set(re.findall(r"[a-z]{4,}", text.lower()))
            if not mw or len(mw & pw) / len(mw) >= 0.6 or not lt:
                info.title, info.source = mt, "metadata"
            else:
                info.title, info.source = lt, "text"
        elif lt:
            info.title, info.source = lt, "text"

        # Author: metadata (if printed in the paper), then the line under the title
        a = author_from_layout(lines, last_i, info.title) if last_i >= 0 else ""
        if not a:
            a = metadata_author(meta.get("author", ""), text)
        if a and len(a) > 4 and a[-1] in "abcdefghi":
            # "Liua", "Lamya": an affiliation letter glued to the name. Keep the shorter form if the text uses it.
            short = a[:-1]
            n_short = len(re.findall(rf"\b{re.escape(short)}\b", text))
            n_full = len(re.findall(rf"\b{re.escape(a)}\b", text))
            if n_short > n_full or (n_short and n_short >= n_full and a[-1] in "abcd"):
                a = short
        info.author = a

        # Year
        info.year = ((rg[1] if rg and rg[1] else "")
                     or year_from_text(text)
                     or (YEAR_RE.search(fname).group(1) if YEAR_RE.search(fname) else "")
                     or year_from_pdf_date(meta.get("creationDate", "")))

        if online and info.doi:
            try:
                cr = crossref_lookup(info.doi)
                if cr["title"]:
                    info.title = cr["title"]
                if cr["author"]:
                    info.author = cr["author"]
                if cr["year"]:
                    info.year = cr["year"]
                info.source = "crossref"
            except Exception:
                info.source = (info.source + "+crossref-failed").strip("+")
    except Exception as e:
        info.error = f"read error: {e}"
    finally:
        doc.close()
    return info


# --------------------------------------------------------------------------------------
# Naming
# --------------------------------------------------------------------------------------
def shorten_title(title: str, max_chars: int) -> str:
    title = unicodedata.normalize("NFKC", title)                  # "ﬁ" -> "fi", full-width -> normal
    title = re.sub(r"&(?:#x?[0-9a-f]+|[a-z]+);", " ", title, flags=re.I)   # stray HTML entities
    title = re.sub(r"[™®©\u20dd\uf6db]", "", title)
    title = clean_spaces(re.sub(r"[\[\]{}]", "", title))
    title = re.sub(r"\s*[:;]\s*", " ", title)  # colons are invalid on Windows
    words = title.split()[:MAX_TITLE_WORDS]
    while words and len(" ".join(words)) > max_chars:
        words.pop()
    while len(words) > 4 and words[-1].lower().strip(",.") in STOPWORDS_END:
        words.pop()
    return " ".join(words).rstrip(" ,.-")


def build_name(info: PdfInfo, folder: str, template: str = DEFAULT_TEMPLATE,
               max_path: int = MAX_PATH) -> str:
    author = strip_accents(info.author)
    year = info.year or "n.d."
    if not author:                      # no author found: "Year - Title"
        template = template.replace("{author} ", "").replace("{author}", "")
    title = info.title if info.source == "patent" else smart_title_case(info.title)
    note = (" " + info.note) if info.note else ""
    ext = ".pdf"
    head = template.format(author=author, year=year, title="").strip()
    room = max_path - len(folder) - 1 - len(head) - len(note) - len(ext) - 2
    room = max(20, min(room, 110))
    name = template.format(author=author, year=year, title=shorten_title(title, room))
    return safe_filename(name + note) + ext


def plan_folder(folder: str, recursive: bool = False, online: bool = False,
                keep_notes: bool = True, template: str = DEFAULT_TEMPLATE,
                skip_done: bool = True, progress=None) -> list[Plan]:
    folder = os.path.abspath(folder)
    files = []
    if recursive:
        for root, _dirs, names in os.walk(folder):
            files += [os.path.join(root, n) for n in names if n.lower().endswith(".pdf")]
    else:
        files = [os.path.join(folder, n) for n in os.listdir(folder) if n.lower().endswith(".pdf")]
    files.sort()
    plans: list[Plan] = []
    taken: dict[str, set] = {}
    done_re = re.compile(r"^(?:[^\s].* )?(?:(?:19|20)\d\d|n\.d\.) - .+\.pdf$", re.I)
    for k, p in enumerate(files):
        if progress:
            progress(k, len(files), p)
        d = os.path.dirname(p)
        used = taken.setdefault(d, {n.lower() for n in os.listdir(d)})
        if skip_done and done_re.match(os.path.basename(p)):
            plans.append(Plan(p, os.path.basename(p), PdfInfo(p), "same", "already in Author Year - Title form"))
            continue
        info = extract_info(p, online=online, keep_notes=keep_notes)
        if info.error and not info.title:
            plans.append(Plan(p, os.path.basename(p), info, "error", info.error)); continue
        if not info.title:
            plans.append(Plan(p, os.path.basename(p), info, "skip", "no title found")); continue
        new = build_name(info, d, template)
        if new.lower() == os.path.basename(p).lower():
            plans.append(Plan(p, new, info, "same", "")); continue
        # avoid clashes with existing files or earlier plans
        base, ext = os.path.splitext(new)
        n = 2
        while new.lower() in used:
            new = f"{base} ({n}){ext}"; n += 1
        used.discard(os.path.basename(p).lower())
        used.add(new.lower())
        plans.append(Plan(p, new, info, "rename", ""))
    if progress:
        progress(len(files), len(files), "")
    return plans


# --------------------------------------------------------------------------------------
# Apply / undo
# --------------------------------------------------------------------------------------
def apply_plans(plans: list[Plan], log_dir: str) -> tuple[str, int, list[str]]:
    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    log_path = os.path.join(log_dir, f"{UNDO_PREFIX}{stamp}.json")
    done, errors = [], []
    for pl in plans:
        if pl.status != "rename":
            continue
        dst = os.path.join(os.path.dirname(pl.path), pl.new_name)
        try:
            if os.path.exists(dst):
                raise FileExistsError(f"target exists: {pl.new_name}")
            os.rename(pl.path, dst)
            done.append({"from": pl.path, "to": dst})
        except Exception as e:
            errors.append(f"{pl.old_name}: {e}")
        # write the log after every file, so a crash never loses undo information
        with open(log_path, "w", encoding="utf-8") as f:
            json.dump({"version": __version__, "created": stamp, "renames": done}, f, ensure_ascii=False, indent=1)
    return log_path, len(done), errors


def undo(log_path: str) -> tuple[int, list[str]]:
    with open(log_path, encoding="utf-8") as f:
        data = json.load(f)
    n, errors = 0, []
    for r in reversed(data.get("renames", [])):
        try:
            if os.path.exists(r["from"]):
                raise FileExistsError(f"original name is taken again: {os.path.basename(r['from'])}")
            os.rename(r["to"], r["from"]); n += 1
        except Exception as e:
            errors.append(f"{os.path.basename(r['to'])}: {e}")
    if not errors:
        os.replace(log_path, log_path + ".undone")
    return n, errors


def save_csv(plans: list[Plan], path: str) -> None:
    with open(path, "w", newline="", encoding="utf-8-sig") as f:   # utf-8-sig opens cleanly in Excel
        w = csv.writer(f)
        w.writerow(["status", "folder", "old name", "new name", "title", "first author", "year", "doi", "source", "note"])
        for p in plans:
            w.writerow([p.status, os.path.dirname(p.path), p.old_name, p.new_name, p.info.title,
                        p.info.author, p.info.year, p.info.doi, p.info.source, p.reason])


# --------------------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------------------
def cli(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Rename PDFs to 'Author Year - Title.pdf' using their content.")
    ap.add_argument("folder", nargs="?", help="folder with PDF files")
    ap.add_argument("-r", "--recursive", action="store_true", help="include subfolders")
    ap.add_argument("--apply", action="store_true", help="really rename (default is preview only)")
    ap.add_argument("--online", action="store_true", help="use Crossref (internet) to confirm title/author/year via DOI")
    ap.add_argument("--no-notes", action="store_true", help="do not keep Arabic notes from old file names")
    ap.add_argument("--redo", action="store_true", help="also re-process files already named 'Author Year - Title'")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE, help='name pattern, default "{author} {year} - {title}"')
    ap.add_argument("--csv", help="save the preview table to this CSV file")
    ap.add_argument("--undo", metavar="LOG", help="undo a previous run using its log file")
    ap.add_argument("--version", action="version", version=__version__)
    a = ap.parse_args(argv)

    if a.undo:
        n, errs = undo(a.undo)
        print(f"Restored {n} file names.")
        for e in errs:
            print("  !", e)
        return 1 if errs else 0
    if not a.folder:
        ap.print_help(); return 2
    if not os.path.isdir(a.folder):
        print("Folder not found:", a.folder); return 2

    def prog(i, n, p):
        if n:
            sys.stdout.write(f"\rReading {i}/{n} ..."); sys.stdout.flush()
    plans = plan_folder(a.folder, a.recursive, a.online, not a.no_notes, a.template, not a.redo, prog)
    print()
    c = Counter(p.status for p in plans)
    for p in plans:
        if p.status == "rename":
            print(f"  {p.old_name}\n    -> {p.new_name}")
        elif p.status in ("skip", "error"):
            print(f"  [{p.status}] {p.old_name}: {p.reason}")
    print(f"\n{c['rename']} to rename, {c['same']} unchanged, {c['skip']} skipped, {c['error']} errors")
    if a.csv:
        save_csv(plans, a.csv); print("Preview saved to", a.csv)
    if a.apply and c["rename"]:
        log, n, errs = apply_plans(plans, os.path.abspath(a.folder))
        print(f"Renamed {n} files. Undo log: {log}")
        for e in errs:
            print("  !", e)
    elif c["rename"]:
        print("Preview only. Add --apply to rename.")
    return 0


# --------------------------------------------------------------------------------------
# GUI (tkinter, ships with Python on Windows)
# --------------------------------------------------------------------------------------
def gui() -> None:
    import threading
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title(f"Academic PDF Renamer {__version__}")
    root.geometry("1150x640")
    state = {"plans": [], "folder": "", "last_log": ""}

    top = ttk.Frame(root, padding=8); top.pack(fill="x")
    folder_var = tk.StringVar()
    ttk.Label(top, text="Folder:").pack(side="left")
    ent = ttk.Entry(top, textvariable=folder_var, width=70); ent.pack(side="left", padx=4, fill="x", expand=True)
    ent.bind("<Return>", lambda _e: preview())

    def browse():
        d = filedialog.askdirectory()
        if d:
            folder_var.set(os.path.normpath(d))
            preview()  # read the PDFs straight away
    ttk.Button(top, text="Browse…", command=browse).pack(side="left")

    opts = ttk.Frame(root, padding=(8, 0)); opts.pack(fill="x")
    rec_var, onl_var, note_var, redo_var = tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar(value=True), tk.BooleanVar()
    ttk.Checkbutton(opts, text="Include subfolders", variable=rec_var).pack(side="left")
    ttk.Checkbutton(opts, text="Check online (Crossref, via DOI)", variable=onl_var).pack(side="left", padx=10)
    ttk.Checkbutton(opts, text="Keep Arabic notes from old names", variable=note_var).pack(side="left")
    ttk.Checkbutton(opts, text="Redo already-renamed files", variable=redo_var).pack(side="left", padx=10)

    bottom = ttk.Frame(root, padding=8); bottom.pack(side="bottom", fill="x")
    status = tk.StringVar(value="Choose a folder with Browse… and its PDFs are read automatically.")
    pbar = ttk.Progressbar(bottom, length=200)

    cols = ("use", "old", "new", "year", "author", "source")
    tree = ttk.Treeview(root, columns=cols, show="headings", selectmode="extended")
    for c, w, t in [("use", 50, "Use"), ("old", 330, "Current name"), ("new", 460, "New name (double-click to edit)"),
                    ("year", 55, "Year"), ("author", 120, "Author"), ("source", 90, "From")]:
        tree.heading(c, text=t); tree.column(c, width=w, anchor="w")
    sb = ttk.Scrollbar(root, orient="vertical", command=tree.yview); tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=6); sb.pack(side="left", fill="y", pady=6)
    tree.tag_configure("skip", foreground="#888"); tree.tag_configure("error", foreground="#c00")


    def refresh():
        tree.delete(*tree.get_children())
        for i, p in enumerate(state["plans"]):
            use = "✔" if p.status == "rename" else ""
            tree.insert("", "end", iid=str(i), values=(use, p.old_name, p.new_name if p.status == "rename" else (p.reason or "unchanged"),
                                                       p.info.year, p.info.author, p.info.source), tags=(p.status,))
        c = Counter(p.status for p in state["plans"])
        status.set(f"{c['rename']} to rename · {c['same']} unchanged · {c['skip']} skipped · {c['error']} errors")

    def preview():
        f = folder_var.get().strip()
        if not os.path.isdir(f):
            messagebox.showwarning("Folder", "Please choose an existing folder."); return
        if btn_prev.instate(["disabled"]):
            return  # already reading
        state["plans"] = []; refresh()
        state["folder"] = f
        pbar.pack(side="right"); btn_prev.state(["disabled"])

        def prog(i, n, p):
            root.after(0, lambda: (pbar.configure(maximum=max(n, 1), value=i), status.set(f"Reading {i}/{n}: {os.path.basename(p)}")))

        def work():
            try:
                plans = plan_folder(f, rec_var.get(), onl_var.get(), note_var.get(), DEFAULT_TEMPLATE, not redo_var.get(), prog)
                state["plans"] = plans
                root.after(0, refresh)
            except Exception as e:
                root.after(0, lambda: messagebox.showerror("Error", str(e)))
            finally:
                root.after(0, lambda: (pbar.pack_forget(), btn_prev.state(["!disabled"])))
        threading.Thread(target=work, daemon=True).start()

    def toggle(_e=None):
        for iid in tree.selection():
            p = state["plans"][int(iid)]
            if p.status == "rename":
                p.status = "skip"; p.reason = "unticked"
            elif p.status == "skip" and p.reason == "unticked":
                p.status = "rename"; p.reason = ""
        refresh()

    def edit(event):
        iid = tree.identify_row(event.y)
        if not iid:
            return
        p = state["plans"][int(iid)]
        x, y, w, h = tree.bbox(iid, "new")
        e = ttk.Entry(tree); e.insert(0, p.new_name); e.place(x=x, y=y, width=w, height=h); e.focus()

        def done(_=None):
            v = safe_filename(e.get())
            if v:
                if not v.lower().endswith(".pdf"):
                    v += ".pdf"
                p.new_name, p.status, p.reason = v, "rename", ""
            e.destroy(); refresh()
        e.bind("<Return>", done); e.bind("<FocusOut>", done); e.bind("<Escape>", lambda _: e.destroy())

    def apply():
        todo = [p for p in state["plans"] if p.status == "rename"]
        if not todo:
            return
        if not messagebox.askyesno("Rename", f"Rename {len(todo)} files?\nYou can undo this afterwards."):
            return
        log, n, errs = apply_plans(state["plans"], state["folder"])
        state["last_log"] = log
        msg = f"Renamed {n} files.\nUndo log saved in the folder:\n{os.path.basename(log)}"
        if errs:
            msg += "\n\nProblems:\n" + "\n".join(errs[:15])
        messagebox.showinfo("Done", msg)
        state["plans"] = []; refresh(); status.set(f"Renamed {n} files. Press Undo to reverse.")

    def do_undo():
        log = state["last_log"] or filedialog.askopenfilename(
            initialdir=state["folder"] or None, title="Choose an undo log",
            filetypes=[("Undo log", f"{UNDO_PREFIX}*.json"), ("JSON", "*.json")])
        if not log:
            return
        n, errs = undo(log)
        state["last_log"] = ""
        messagebox.showinfo("Undo", f"Restored {n} names." + ("\n\n" + "\n".join(errs[:15]) if errs else ""))

    def export():
        if not state["plans"]:
            return
        p = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if p:
            save_csv(state["plans"], p)

    tree.bind("<Double-1>", edit); tree.bind("<space>", toggle)
    btn_prev = ttk.Button(bottom, text="1. Preview again", command=preview); btn_prev.pack(side="left")
    ttk.Button(bottom, text="Tick/untick selected (Space)", command=toggle).pack(side="left", padx=4)
    ttk.Button(bottom, text="2. Rename", command=apply).pack(side="left", padx=4)
    ttk.Button(bottom, text="Undo last run", command=do_undo).pack(side="left", padx=4)
    ttk.Button(bottom, text="Save preview as CSV", command=export).pack(side="left", padx=4)
    ttk.Label(bottom, textvariable=status).pack(side="left", padx=12)
    root.mainloop()


if __name__ == "__main__":
    if len(sys.argv) > 1:
        sys.exit(cli())
    gui()
