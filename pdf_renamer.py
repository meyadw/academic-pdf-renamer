#!/usr/bin/env python3
"""
Academic PDF Renamer
====================
Reads each PDF (and PDFs inside ZIP files) and renames it from its content:

    research papers   "FirstAuthor Year - Title.pdf"
    standard methods  "BS ISO 16000-20-2014 - Title.pdf", "ASTM D5464-2016 - Title.pdf"
    patents           "US 1234567 B2 Inventor Year.pdf"

Optional: sort files into type folders (Research Articles, Reviews, Standard Methods, ...),
move exact duplicate files to a _Duplicates folder, and save an Excel catalogue.

Safe by design:
  * Preview first. Nothing changes until you press Rename (GUI) or pass --apply (CLI).
  * Every change is written to an undo log, so a whole run can be reversed.
  * Files are never overwritten; names are Windows-safe and kept under the path limit.
  * Notes you typed into old file names (for example Arabic words like "هام") can be kept.

Usage
-----
  GUI:  python pdf_renamer.py
  CLI:  python pdf_renamer.py "C:\\Papers"                       (preview only)
        python pdf_renamer.py "C:\\Papers" --apply               (rename)
        python pdf_renamer.py "C:\\Papers" -r --zips --sort --dups --apply
        python pdf_renamer.py --undo "C:\\Papers\\.pdf_renamer_undo_20260101-120000.json"
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import difflib
import hashlib
import json
import os
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
import zipfile
from collections import Counter
from dataclasses import dataclass, field

__version__ = "2.0.0"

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
MAX_STD_TITLE_WORDS = 22
UNDO_PREFIX = ".pdf_renamer_undo_"
DUP_FOLDER = "_Duplicates"
CHECK_BELOW = 70          # confidence under this is highlighted "check"
GITHUB_URL = "https://github.com/meyadw/academic-pdf-renamer"

CATEGORIES = ["Research Articles", "Reviews", "Standard Methods", "Books & Chapters",
              "Theses", "Patents", "Product Sheets & Manuals", "Unsorted"]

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
    source: str = ""          # where the info came from (metadata / text / crossref / patent / standard)
    note: str = ""            # user note kept from the old file name
    error: str = ""
    std: str = ""             # standard designation, e.g. "BS ISO 16000-20-2014"
    kind: str = ""            # one of CATEGORIES
    journal: str = ""
    year_src: str = ""        # text / filename / file-date / crossref
    confidence: int = 0
    pages: int = 0


@dataclass
class Options:
    recursive: bool = False
    online: bool = False
    keep_notes: bool = True
    template: str = DEFAULT_TEMPLATE
    skip_done: bool = True
    zips: bool = True              # look inside ZIP files
    categorize: bool = False       # move files into type folders
    duplicates: bool = True        # move exact duplicates to _Duplicates
    delete_zips: bool = False      # after unpacking a ZIP with several PDFs, send the ZIP to the Recycle Bin
    extra_bodies: list = field(default_factory=list)   # user's extra standard bodies, e.g. ["KWS", "CLSI"]


@dataclass
class Plan:
    path: str                 # current full path (for a ZIP member: the ZIP file)
    new_name: str             # proposed file name (no folder)
    info: PdfInfo = field(default_factory=lambda: PdfInfo(""))
    status: str = "rename"    # rename | same | skip | error | duplicate
    reason: str = ""
    kind: str = "pdf"         # pdf | zip (ZIP with one PDF, renamed as a whole) | member (PDF unpacked from a ZIP)
    member: str = ""          # name inside the ZIP (kind == "member")
    target_dir: str = ""      # folder the file ends up in ("" = where it is now)
    category: str = ""        # type folder chosen (when sorting is on)
    sha: str = ""
    final_path: str = ""      # filled in after Rename
    dup: bool = False         # exact copy of another file

    @property
    def old_name(self) -> str:
        if self.kind == "member":
            return f"{os.path.basename(self.path)} \u203a {os.path.basename(self.member)}"
        return os.path.basename(self.path)

    @property
    def check(self) -> bool:
        return self.status == "rename" and self.info.confidence < CHECK_BELOW

    def dest_dir(self) -> str:
        return self.target_dir or os.path.dirname(self.path)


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
            if len(raw) > 14 and (raw.count(" ") == 0 or (len(raw) > 30 and raw.count(" ") < len(raw) / 14)):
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
        if size == sizes[0] and len(title.split()) == 2 and re.search(r"[\u2122\u00ae]|\b[A-Z]{1,4}\d", title) \
                and len(sizes) > 1 and size >= sizes[1] * 1.3 and not BAD_TITLE.search(title):
            return re.sub(r"[\u2122\u00ae]", "", title).strip(), last_i, size     # product sheet: "GN2 MicroPlate™"
        if looks_like_title(title):
            if GENERIC_HEADING.match(title):
                # "Instructions for Use" alone says little: put the product name printed above it in front
                above = [c for c in cands if c[0] > size + 0.5 and c[1] < first[1] and 2 < len(c[2]) <= 40]
                if above:
                    prod = re.sub(r"(?<=[a-z])TM\b|[\u2122\u00ae]", "", max(above, key=lambda c: c[0])[2]).strip()
                    if prod:
                        return f"{prod} - {title}", last_i, size
            return title, last_i, size
    return "", -1, 0


GENERIC_HEADING = re.compile(r"^(?:instructions\s+for\s+use|user'?s?\s+(?:guide|manual)|operating\s+manual|"
                             r"product\s+(?:information|insert|data\s+sheet)|technical\s+(?:bulletin|data\s+sheet)|"
                             r"data\s+sheet|quick\s+start\s+guide|package\s+insert)$", re.I)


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


# --------------------------------------------------------------------------------------
# Standard methods (ISO, BS, EN, DIN, ASTM, AOAC, APHA, GSO, SASO, ... + the user's own bodies)
# --------------------------------------------------------------------------------------
STD_BODIES = ["BS", "EN", "ISO", "IEC", "DIN", "NF", "UNE", "UNI", "GSO", "SASO", "KWS", "QS", "UAE.S",
              "OS", "AS", "NZS", "JIS", "GB", "CSA", "ANSI", "IS", "SANS", "SS", "CEN", "PD", "DD",
              "CLSI", "NMKL", "ASHRAE", "API", "IP", "ISO/IEC", "AS/NZS"]
STD_SUBTYPES = r"(?:/(?:TS|TR|PAS|IEC|IS|DIS|FDIS|ISP))?"
STD_CUES = re.compile(
    r"international\s+standard|british\s+standard|european\s+standard|gulf\s+standard|saudi\s+standard|"
    r"kuwait\w*\s+standard|national\s+standard|standard\s+test\s+method|standard\s+practice|"
    r"standard\s+specification|standard\s+guide|standard\s+methods?\b|official\s+method|technical\s+specification|"
    r"technical\s+report|deutsche\s+norm|norme\s+fran|reference\s+number|\bICS\s+\d|bsi\s+standards|"
    r"national\s+foreword|designation\s*:|this\s+(?:international\s+|european\s+|british\s+)?standard|"
    r"(?:first|second|third|fourth|fifth)\s+edition|reapproved|approved\s+\w+\s+\d|corrigendum|"
    r"normative\s+references|terms\s+and\s+definitions|GCC\s+standardization|standards?\s+organi[sz]ation",
    re.I)
_STD_CACHE: dict = {}
DASHES = "\\-\u2010\u2011\u2012\u2013\u2212"


def _two_digit_year(yy: str) -> str:
    n = int(yy)
    return str(2000 + n if n <= (_dt.date.today().year % 100) + 1 else 1900 + n)


def std_patterns(extra=()) -> dict:
    """Compile the regexes for standard designations. `extra` = user's own bodies, e.g. ["KWS", "CLSI"]."""
    key = tuple(sorted({e.strip().upper() for e in extra if e and e.strip()}))
    if key in _STD_CACHE:
        return _STD_CACHE[key]
    bodies = sorted(set(STD_BODIES) | set(key), key=len, reverse=True)
    tok = "(?:" + "|".join(re.escape(b) for b in bodies) + ")" + STD_SUBTYPES
    sp = r"[ \u00a0]"
    general = re.compile(
        rf"(?<![A-Za-z0-9/.])({tok}(?:{sp}+{tok}){{0,3}}){sp}*(?:No\.?{sp}*)?"
        rf"(\d{{1,6}}(?:[{DASHES}]\d{{1,3}}(?!\d))*(?:\.\d{{1,3}})?)(?![\d.]\d)"
        rf"(?:{sp}*[:{DASHES} ]{sp}*((?:19|20)\d{{2}})(?!\d))?")
    astm = re.compile(
        rf"(?:ASTM(?:{sp}+International)?{sp}*|Designation{sp}*:{sp}*)"
        rf"([A-G]{sp}?\d{{1,5}}(?:/[A-G]?\d{{1,5}}M?)?M?)(?![\d])"
        rf"(?:{sp}*[{DASHES}]{sp}*(\d{{4}}|\d{{2}})([a-z])?(?![\d]))?")
    aoac = re.compile(rf"AOAC(?:{sp}+(?:Official|OMA))?(?:{sp}+Methods?)?(?:{sp}+(?:No\.?|SM))?{sp}*(\d{{3,4}}\.\d{{2,3}})(?!\d)")
    apha = re.compile(
        rf"(?:APHA{sp}+)?(?:\bSM|Standard{sp}+Methods?)(?:{sp}+(?:No\.?|Method))?{sp}*(\d{{4}})(?:{sp}*([A-J])(?![A-Za-z]))?"
        rf"(?:{sp}*[:{DASHES}]{sp}*((?:19|20)\d{{2}})(?!\d))?")
    epa = re.compile(rf"(?:U\.?S\.?{sp}+)?EPA{sp}+Method{sp}+(\d{{1,4}}(?:\.\d{{1,2}})?[A-Z]?)(?![\d])")
    pats = {"general": general, "astm": astm, "aoac": aoac, "apha": apha, "epa": epa}
    _STD_CACHE[key] = pats
    return pats


def find_standards(text: str, extra=()) -> list[dict]:
    """All standard designations in a text: [{display, key, year, pos}]"""
    pats = std_patterns(extra)
    out = []
    for m in pats["astm"].finditer(text):
        num = re.sub(r"\s", "", m.group(1))
        yy, letter = m.group(2) or "", m.group(3) or ""
        year = (yy if len(yy) == 4 else _two_digit_year(yy)) if yy else ""
        out.append({"key": "ASTM " + num, "prefix": "ASTM", "num": num, "year": year, "suffix": letter,
                    "pos": m.start(), "span": m.span()})
    for m in pats["aoac"].finditer(text):
        out.append({"key": "AOAC " + m.group(1), "prefix": "AOAC", "num": m.group(1), "year": "", "suffix": "",
                    "pos": m.start(), "span": m.span()})
    for m in pats["apha"].finditer(text):
        num = m.group(1) + (" " + m.group(2) if m.group(2) else "")
        out.append({"key": "APHA SM " + num, "prefix": "APHA SM", "num": num, "year": m.group(3) or "", "suffix": "",
                    "pos": m.start(), "span": m.span()})
    for m in pats["epa"].finditer(text):
        out.append({"key": "EPA Method " + m.group(1), "prefix": "EPA Method", "num": m.group(1), "year": "",
                    "suffix": "", "pos": m.start(), "span": m.span()})
    taken = [d["span"] for d in out]
    for m in pats["general"].finditer(text):
        if any(a <= m.start() < b for a, b in taken):
            continue
        prefix = clean_spaces(m.group(1).replace("\u00a0", " "))
        if prefix in ("IS", "AS", "OS", "IP", "SS", "PD", "DD", "API") and len(m.group(2)) < 3:
            continue                      # "IS 2", "AS 10": too likely to be ordinary words
        num = re.sub(f"[{DASHES}]", "-", m.group(2))
        main_body = prefix.split()[-1].split("/")[0]
        out.append({"key": main_body + " " + num, "prefix": prefix, "num": num, "year": m.group(3) or "",
                    "suffix": "", "pos": m.start(), "span": m.span()})
    return out


def std_display(prefix: str, num: str, year: str, suffix: str = "") -> str:
    if prefix in ("AOAC", "EPA Method"):
        return f"{prefix} {num}"
    s = f"{prefix} {num}" + (f"-{year}{suffix}" if year else "")
    return clean_spaces(s.replace("/", " "))


_STD_JUNK = re.compile(
    r"^(?:international|british|european|gulf|saudi|kuwait\w*|national|deutsche)\s+(?:standard|norm)s?\b|"
    r"edition|reference\s+number|^ics\b|descriptors|price\b|copyright|©|licen[cs]ed|order\s+no|"
    r"bsi\s+standards|publication$|national\s+foreword|^designation|\b\d{4}-\d{2}-\d{2}\b|"
    r"^this\s+standard|^(?:english|french|german)\s+version|^version|corrigendum|amendment|"
    r"^supersed|^replaces|^iso/tc|^cen/tc|^technical\s+committee|^page\s+\d|^contents|"
    r"^partie\s+\d|^teil\s+\d|^norme|^status|^approved|^reapproved|^under\s+the\s+jurisdiction", re.I)


def standard_title(lines, page_h: float, extra=()) -> str:
    """The biggest text on the first page that is not the number, the body's name or a date."""
    pats = std_patterns(extra)
    cands = []
    for i, (size, y, t) in enumerate(lines):
        if y > page_h * 0.85 or len(t) < 2:
            continue
        rest = t
        for p in pats.values():
            rest = p.sub(" ", rest)
        rest = clean_spaces(re.sub(r"[:\-\u2013\u2014|]+", " ", rest))
        if not rest or _STD_JUNK.search(t) or _STD_JUNK.search(rest):
            continue
        if sum(c.isalpha() for c in rest) < 0.6 * len(rest.replace(" ", "")):
            continue
        cands.append((size, y, t, i, len(rest.split()) >= 2 and len(rest) >= 6))
    if not cands:
        return ""
    for size in sorted({c[0] for c in cands if c[4]}, reverse=True)[:3]:
        group = [c for c in cands if abs(c[0] - size) < 0.6]
        start = next(j for j, c in enumerate(group) if c[4])
        group = group[start:]
        parts, last_i, last_y = [group[0][2]], group[0][3], group[0][1]
        for c in group[1:]:
            if c[3] <= last_i + 2 and c[1] - last_y < size * 2.4:
                parts.append(c[2]); last_i, last_y = c[3], c[1]
            else:
                break
        title = clean_spaces(" ".join(parts))
        for p in pats.values():          # drop a leading "ISO 16000-20:2014" from the title
            m = p.match(title)
            if m:
                title = title[m.end():]
        title = re.sub(r"\s*[\u2014\u2013]\s*", " - ", title)
        title = re.sub(r"(?<=[a-z])\d{1,2}$", "", title).strip(" -:,.")
        if len(title.split()) >= 2 and len(title) >= 8:
            return title
    return ""


def standard_info(pages: list[str], lines, page_h: float, fname: str, meta_title: str = "",
                  has_article_signs: bool = False, extra=()) -> dict | None:
    """Recognise a standard method. Returns {std, title, year} or None."""
    if not pages:
        return None
    stem = os.path.splitext(fname)[0].replace("_", " ")
    p1 = pages[0]
    found = []
    for d in find_standards(stem, extra):
        d["w"], d["where"] = 3.0, "file"; found.append(d)
    for d in find_standards(p1, extra):
        top = d["pos"] < max(600, len(p1) // 5)
        d["w"], d["where"] = (3.0 if top else 1.0), ("top" if top else "page1"); found.append(d)
    for pg in pages[1:3]:
        for d in find_standards(pg, extra):
            d["w"], d["where"] = 0.5, "later"; found.append(d)
    if not found:
        return None
    score: dict = {}
    for d in found:
        score[d["key"]] = score.get(d["key"], 0) + d["w"]
    best_key = max(score, key=lambda k: (score[k], -min(d["pos"] for d in found if d["key"] == k)))
    group = [d for d in found if d["key"] == best_key]
    in_file = any(d["where"] == "file" for d in group)
    on_top = any(d["where"] == "top" for d in group)
    cue = bool(STD_CUES.search(p1[:4000]))
    designation = bool(re.search(r"Designation\s*:", p1[:1500])) and best_key.startswith("ASTM")
    if not (in_file or designation or (on_top and cue) or (cue and score[best_key] >= 4)):
        return None
    if has_article_signs and not (in_file or designation):
        return None                        # a research paper that cites a standard
    # longest prefix seen near the top / in the file name ("BS EN ISO" beats "ISO")
    pref_src = [d for d in group if d["where"] in ("file", "top")] or group
    prefix = max((d["prefix"] for d in pref_src), key=len)
    years = [d["year"] for d in group if d["year"]]
    year = Counter(years).most_common(1)[0][0] if years else ""
    suffix = next((d["suffix"] for d in group if d["suffix"]), "")
    if not year and not best_key.startswith(("AOAC", "EPA")):
        m = re.search(r"(?:edition|©\s*\w*|copyright\s+\w*)\s*((?:19|20)\d{2})", p1, re.I)
        year = m.group(1) if m else ""
    num = group[0]["num"]
    std = std_display(prefix, num, year, suffix)
    title = standard_title(lines, page_h, extra)
    if not title and meta_title and looks_like_title(meta_title):
        title = meta_title
    if not title:                          # file name "BS ISO 16000-20-2014 Indoor air ..." -> keep the rest
        rest = stem
        for d in find_standards(stem, extra):
            rest = rest.replace(stem[d["span"][0]:d["span"][1]], " ")
        rest = clean_spaces(rest.strip(" -_.,"))
        title = rest if len(rest.split()) >= 2 else ""
    if year and not best_key.startswith(("AOAC", "EPA")):
        y = year
    elif best_key.startswith("AOAC"):
        y = num.split(".")[0]
        y = y if len(y) == 4 else "19" + y[-2:]
    else:
        y = year_from_text(p1)
    return {"std": std, "title": title, "year": y}


# --------------------------------------------------------------------------------------
# Document type (for the type folders)
# --------------------------------------------------------------------------------------
_THESIS = re.compile(r"(?:thesis|dissertation)\s+(?:is\s+)?(?:submitted|presented)|in\s+partial\s+fulfil+ment|"
                     r"requirements\s+for\s+the\s+degree|degree\s+of\s+(?:doctor|master|bachelor)|title\s+of\s+(?:dissertation|thesis)|"
                     r"doctor\s+of\s+philosophy|submitted\s+to\s+the\s+(?:faculty|graduate|school|department)", re.I)
_THESIS_WEAK = re.compile(r"\b(?:ph\.?\s?d\.?|doctoral|master'?s?|m\.?\s?sc\.?|msc|phd)\s+(?:thesis|dissertation)\b", re.I)
_BOOK = re.compile(r"\bISBN\b|\(eds?\.?\)|^\s*chapter\s+\d+\b", re.I | re.M)
_REVIEW_LINE = re.compile(r"(?m)^\s*(?:mini[\s-]?|systematic\s+|critical\s+|invited\s+)?reviews?(?:\s+article|\s+paper)?\s*$", re.I)
_REVIEW_TXT = re.compile(r"\b(?:review\s+article|mini[\s-]?review|systematic\s+review|meta[\s-]?analysis|"
                         r"literature\s+review|critical\s+review|state[\s-]of[\s-]the[\s-]art\s+review|this\s+review\b|"
                         r"we\s+review\b|in\s+this\s+review|the\s+present\s+review)", re.I)
_REVIEW_TITLE = re.compile(r"\b(?:review|overview|a\s+survey\s+of|recent\s+advances|recent\s+progress|"
                           r"current\s+status|perspectives?\s+on|state\s+of\s+the\s+art)\b", re.I)
_PRODUCT = re.compile(r"\b(?:product\s+(?:information|data|sheet|description|insert)|technical\s+data\s+sheet|"
                      r"instructions?\s+for\s+use|user'?s?\s+(?:guide|manual)|operating\s+manual|operator'?s?\s+manual|"
                      r"cat(?:alog(?:ue)?)?\.?\s*(?:no|number|#)\.?|safety\s+data\s+sheet|package\s+insert|"
                      r"kit\s+contents|storage\s+(?:and\s+stability|conditions)|for\s+research\s+use\s+only|"
                      r"quick\s+start|installation\s+guide|application\s+note|technical\s+(?:bulletin|note)|"
                      r"procedures?\s+for|protocol|training\s+guide|catalog(?:ue)?)\b", re.I)
_ARTICLE = re.compile(r"\b(?:abstract|introduction|materials\s+and\s+methods|methods|results|discussion|"
                      r"references|keywords|received|accepted|published\s+online|corresponding\s+author)\b", re.I)
CROSSREF_KIND = {"journal-article": "Research Articles", "proceedings-article": "Research Articles",
                 "posted-content": "Research Articles", "book": "Books & Chapters", "book-chapter": "Books & Chapters",
                 "monograph": "Books & Chapters", "edited-book": "Books & Chapters", "reference-book": "Books & Chapters",
                 "book-part": "Books & Chapters", "book-section": "Books & Chapters", "reference-entry": "Books & Chapters",
                 "dissertation": "Theses", "standard": "Standard Methods"}


def classify(info: PdfInfo, text: str) -> str:
    """Pick a type folder from clues in the first pages."""
    if info.source == "patent":
        return "Patents"
    if info.std:
        return "Standard Methods"
    head = text[:6000]
    if _THESIS.search(head[:4000]) or _THESIS_WEAK.search(head[:800]):
        return "Theses"
    if (_BOOK.search(head[:4000]) and not re.search(r"\bISSN\b", head[:3000])) or info.pages >= 120:
        return "Books & Chapters"
    if _REVIEW_LINE.search(head[:2500]) or _REVIEW_TXT.search(head[:5000]) or _REVIEW_TITLE.search(info.title):
        return "Reviews"
    n_article = len({m.group(0).lower() for m in _ARTICLE.finditer(head)})
    if _PRODUCT.search(head) and not info.doi and n_article < 3:
        return "Product Sheets & Manuals"
    if info.doi or n_article >= 2:
        return "Research Articles"
    return "Unsorted"


def confidence(info: PdfInfo) -> int:
    """0-100: how sure the app is about the proposed name."""
    if info.source.startswith("crossref") and "failed" not in info.source:
        return 98
    c = 100
    if info.source in ("standard", "patent"):
        if not info.title:
            c -= 25
        if not info.year:
            c -= 15
        return max(0, c)
    words = info.title.split()
    if len(words) < 3 or len(words) > 30:
        c -= 20
    if not info.author:
        c -= 25 if info.kind in ("Research Articles", "Reviews", "Theses", "Books & Chapters") else 10
    if not info.year:
        c -= 25
    elif info.year_src == "file-date":
        c -= 20
    elif info.year_src == "filename":
        c -= 5
    if info.source == "text" and not info.doi:
        c -= 5
    if info.kind == "Unsorted":
        c -= 15
    digits = sum(ch.isdigit() for ch in info.title)
    if digits > 0.25 * max(1, len(info.title)):
        c -= 15
    return max(0, min(100, c))


def _norm_title(t: str) -> str:
    return " ".join(re.findall(r"[a-z0-9]+", strip_accents(t).lower()))


def crossref_search(title: str, author: str = "", timeout: float = 10.0) -> dict:
    """Find a paper on Crossref by its title (for PDFs without a DOI). Returns {} if no close match."""
    q = {"query.bibliographic": title[:300], "rows": "5",
         "select": "DOI,title,author,issued,published-print,published-online,container-title,type"}
    if author:
        q["query.author"] = author
    url = "https://api.crossref.org/works?" + urllib.parse.urlencode(q)
    req = urllib.request.Request(url, headers={"User-Agent": f"academic-pdf-renamer/{__version__} ({GITHUB_URL})"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        items = json.load(r)["message"].get("items", [])
    want = _norm_title(title)
    for it in items:
        got = _norm_title((it.get("title") or [""])[0])
        if not got:
            continue
        ratio = difflib.SequenceMatcher(None, want, got).ratio()
        if ratio >= 0.9 or (ratio >= 0.8 and author and any(
                _norm_title(a.get("family", "")) == _norm_title(author) for a in it.get("author", []))):
            return _crossref_fields(it)
    return {}


def _crossref_fields(msg: dict) -> dict:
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
    return {"title": title, "author": author, "year": year, "doi": msg.get("DOI", ""),
            "journal": clean_spaces((msg.get("container-title") or [""])[0]), "type": msg.get("type", "")}


def crossref_lookup(doi: str, timeout: float = 8.0) -> dict:
    """Ask Crossref for the official title / authors / year of a DOI (needs internet)."""
    url = "https://api.crossref.org/works/" + urllib.parse.quote(doi)
    req = urllib.request.Request(url, headers={"User-Agent": f"academic-pdf-renamer/{__version__} ({GITHUB_URL})"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return _crossref_fields(json.load(r)["message"])


def doi_from_filename(fname: str) -> str:
    """'10.1093@bioinformatics@btn210.pdf' or '10.1128@JB.188.2.687-693.2006.pdf' -> DOI."""
    m = re.search(r"(10\.\d{4,9})@(.+?)(?:\.pdf)?$", fname, re.I)
    if m:
        return (m.group(1) + "/" + m.group(2).replace("@", "/")).rstrip(".")
    return ""


def extract_info(path: str, online: bool = False, keep_notes: bool = True, data: bytes | None = None,
                 fname: str | None = None, extra=()) -> PdfInfo:
    """Read title / first author / year (or standard number / patent number) from a PDF.
    `data` + `fname` read a PDF held in memory (a file inside a ZIP)."""
    info = PdfInfo(path=path)
    fname = fname or os.path.basename(path)
    if keep_notes:
        notes = [clean_spaces(n) for n in ARABIC_RUN.findall(os.path.splitext(fname)[0]) if clean_spaces(n)]
        info.note = " ".join(notes)
    if pymupdf is None:
        info.error = "PyMuPDF is not installed (pip install pymupdf)"
        return info
    try:
        doc = pymupdf.open(stream=data, filetype="pdf") if data is not None else pymupdf.open(path)
    except Exception as e:
        info.error = f"cannot open: {e}"
        return info
    text = ""
    try:
        if doc.needs_pass:
            info.error = "password protected"
            return info
        meta = doc.metadata or {}
        info.pages = len(doc)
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

        # Standard methods: "BS ISO 16000-20:2014", "ASTM D5464 - 16", "AOAC Official Method 2011.03" ...
        article_signs = bool(info.doi) and len({w.lower() for w in re.findall(
            r"\b(?:abstract|introduction|references|keywords|received|accepted)\b", text[:6000], re.I)}) >= 2
        si = standard_info(pages if main == 0 else pages[1:], lines, page_h, fname,
                           _fix_text(meta.get("title", "")), article_signs, extra)
        if si:
            info.std, info.title, info.year, info.source = si["std"], si["title"], si["year"], "standard"
            info.year_src = "text"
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
        y = rg[1] if rg and rg[1] else year_from_text(text)
        info.year_src = "text" if y else ""
        if not y and YEAR_RE.search(fname):
            y, info.year_src = YEAR_RE.search(fname).group(1), "filename"
        if not y:
            y = year_from_pdf_date(meta.get("creationDate", ""))
            info.year_src = "file-date" if y else ""
        info.year = y

        if online and info.title:
            cr = {}
            try:
                if info.doi:
                    cr = crossref_lookup(info.doi)
                if not cr.get("title"):
                    cr = crossref_search(info.title, info.author)
                if cr.get("title"):
                    info.title = cr["title"]
                    info.author = cr["author"] or info.author
                    if cr["year"]:
                        info.year, info.year_src = cr["year"], "crossref"
                    info.doi = cr.get("doi") or info.doi
                    info.journal = cr.get("journal", "")
                    info.source = "crossref"
                    if CROSSREF_KIND.get(cr.get("type", "")):
                        info.kind = CROSSREF_KIND[cr["type"]]
                else:
                    info.source = (info.source + "+not-on-crossref").strip("+")
            except Exception:
                info.source = (info.source + "+crossref-failed").strip("+")
    except Exception as e:
        info.error = f"read error: {e}"
    finally:
        doc.close()
        if not info.error:
            if not info.kind or info.kind == "Research Articles":
                k = classify(info, text)
                info.kind = k if not info.kind or k == "Reviews" else info.kind
            info.confidence = confidence(info)
    return info


# --------------------------------------------------------------------------------------
# Naming
# --------------------------------------------------------------------------------------
def shorten_title(title: str, max_chars: int, max_words: int = MAX_TITLE_WORDS) -> str:
    title = unicodedata.normalize("NFKC", title)                  # "ﬁ" -> "fi", full-width -> normal
    title = re.sub(r"&(?:#x?[0-9a-f]+|[a-z]+);", " ", title, flags=re.I)   # stray HTML entities
    title = re.sub(r"[™®©\u20dd\uf6db]", "", title)
    title = clean_spaces(re.sub(r"[\[\]{}]", "", title))
    title = re.sub(r"\s*[:;]\s*", " ", title)  # colons are invalid on Windows
    words = title.split()[:max_words]
    while words and len(" ".join(words)) > max_chars:
        words.pop()
    while len(words) > 4 and words[-1].lower().strip(",.") in STOPWORDS_END:
        words.pop()
    return " ".join(words).rstrip(" ,.-")


def build_name(info: PdfInfo, folder: str, template: str = DEFAULT_TEMPLATE,
               max_path: int = MAX_PATH, ext: str = ".pdf") -> str:
    note = (" " + info.note) if info.note else ""
    if info.std:                        # "BS ISO 16000-20-2014 - Indoor air - Part 20 ..."
        head = safe_filename(info.std)
        room = max(20, min(max_path - len(folder) - 1 - len(head) - 3 - len(note) - len(ext), 150))
        title = shorten_title(info.title, room, MAX_STD_TITLE_WORDS) if info.title else ""
        return safe_filename(head + (" - " + title if title else "") + note) + ext
    author = strip_accents(info.author)
    year = info.year or "n.d."
    if not author:                      # no author found: "Year - Title"
        template = template.replace("{author} ", "").replace("{author}", "")
    title = info.title if info.source == "patent" else smart_title_case(info.title)
    head = template.format(author=author, year=year, title="").strip()
    room = max_path - len(folder) - 1 - len(head) - len(note) - len(ext) - 2
    room = max(20, min(room, 110))
    name = template.format(author=author, year=year, title=shorten_title(title, room))
    return safe_filename(name + note) + ext


DONE_RE = re.compile(r"^(?:[^\s].* )?(?:(?:19|20)\d\d|n\.d\.) - .+\.(?:pdf|zip)$|"
                     r"^.+[\- ](?:19|20)\d\d[a-z]? - .+\.(?:pdf|zip)$", re.I)


def _sha256(path: str = "", data: bytes | None = None) -> str:
    h = hashlib.sha256()
    if data is not None:
        h.update(data)
    else:
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
    return h.hexdigest()


def _zip_pdf_members(z: zipfile.ZipFile) -> list:
    return [i for i in z.infolist() if not i.is_dir() and i.filename.lower().endswith(".pdf")
            and "__MACOSX" not in i.filename and not os.path.basename(i.filename).startswith("._")]


def _keeper_rank(pl: "Plan"):
    """Which copy of a duplicate to keep: a loose file, already renamed, near the top, no '(2)' / 'copy', oldest."""
    name = os.path.basename(pl.member or pl.path)
    try:
        mtime = os.path.getmtime(pl.path)
    except OSError:
        mtime = 0
    return (pl.kind == "member", not DONE_RE.match(name), pl.path.count(os.sep),
            bool(re.search(r"\(\d+\)|\bcopy\b|- copy|نسخة", name, re.I)), mtime, name.lower())


def plan_folder(folder: str, recursive: bool = False, online: bool = False,
                keep_notes: bool = True, template: str = DEFAULT_TEMPLATE,
                skip_done: bool = True, progress=None, opts: Options | None = None) -> list[Plan]:
    if opts is None:
        opts = Options(recursive=recursive, online=online, keep_notes=keep_notes, template=template,
                       skip_done=skip_done, zips=False, categorize=False, duplicates=False)
    folder = os.path.abspath(folder)
    pdfs, zips = [], []
    if opts.recursive:
        for root, dirs, names in os.walk(folder):
            dirs[:] = [d for d in dirs if d != DUP_FOLDER and not d.startswith(".")]
            pdfs += [os.path.join(root, n) for n in names if n.lower().endswith(".pdf")]
            zips += [os.path.join(root, n) for n in names if n.lower().endswith(".zip")]
    else:
        names = os.listdir(folder)
        pdfs = [os.path.join(folder, n) for n in names if n.lower().endswith(".pdf")]
        zips = [os.path.join(folder, n) for n in names if n.lower().endswith(".zip")]
    pdfs.sort()
    zips = sorted(zips) if opts.zips else []
    total = len(pdfs) + len(zips)
    plans: list[Plan] = []
    k = 0

    def tick(p):
        nonlocal k
        if progress:
            progress(k, total, p)
        k += 1

    # 1. read every PDF
    for p in pdfs:
        tick(p)
        sha = ""
        if opts.duplicates:
            try:
                sha = _sha256(p)
            except OSError:
                pass
        name = os.path.basename(p)
        if opts.skip_done and DONE_RE.match(name) and not opts.categorize:
            plans.append(Plan(p, name, PdfInfo(p), "same", "already renamed", sha=sha)); continue
        info = extract_info(p, online=opts.online, keep_notes=opts.keep_notes, extra=opts.extra_bodies)
        if opts.skip_done and DONE_RE.match(name):
            plans.append(Plan(p, name, info, "same", "already renamed", sha=sha)); continue
        if info.error and not info.title:
            plans.append(Plan(p, name, info, "error", info.error, sha=sha)); continue
        if not info.title and not info.std:
            plans.append(Plan(p, name, info, "skip", "no title found", sha=sha)); continue
        plans.append(Plan(p, build_name(info, os.path.dirname(p), opts.template), info, "rename", sha=sha))

    # 2. ZIP files: one PDF inside -> rename the ZIP; several -> unpack into a folder and rename them there
    for zp in zips:
        tick(zp)
        zname = os.path.basename(zp)
        try:
            with zipfile.ZipFile(zp) as z:
                members = _zip_pdf_members(z)
                if not members:
                    plans.append(Plan(zp, zname, PdfInfo(zp), "skip", "no PDF inside this ZIP", kind="zip")); continue
                if len(members) == 1:
                    m = members[0]
                    if m.file_size > 300 * 2**20:
                        plans.append(Plan(zp, zname, PdfInfo(zp), "skip", "PDF inside is too large", kind="zip")); continue
                    data = z.read(m)
                    info = extract_info(zp, opts.online, opts.keep_notes, data, os.path.basename(m.filename), opts.extra_bodies)
                    sha = _sha256(data=data) if opts.duplicates else ""
                    if opts.skip_done and DONE_RE.match(zname):
                        plans.append(Plan(zp, zname, info, "same", "already renamed", kind="zip", sha=sha))
                    elif not info.title and not info.std:
                        plans.append(Plan(zp, zname, info, "skip", info.error or "no title found", kind="zip", sha=sha))
                    else:
                        new = build_name(info, os.path.dirname(zp), opts.template, ext=".zip")
                        plans.append(Plan(zp, new, info, "rename", kind="zip", sha=sha))
                    continue
                unpack = os.path.join(os.path.dirname(zp), safe_filename(os.path.splitext(zname)[0]) or "unzipped")
                for m in members:
                    mname = os.path.basename(m.filename)
                    if m.file_size > 300 * 2**20:
                        plans.append(Plan(zp, mname, PdfInfo(zp), "skip", "too large", kind="member",
                                          member=m.filename, target_dir=unpack)); continue
                    data = z.read(m)
                    info = extract_info(zp, opts.online, opts.keep_notes, data, mname, opts.extra_bodies)
                    sha = _sha256(data=data) if opts.duplicates else ""
                    if not info.title and not info.std:
                        st, new, why = "skip", mname, info.error or "no title found (unpacked with its own name)"
                    else:
                        st, new, why = "rename", build_name(info, unpack, opts.template), "unpack from ZIP"
                    plans.append(Plan(zp, new, info, st, why, kind="member", member=m.filename,
                                      target_dir=unpack, sha=sha))
        except (zipfile.BadZipFile, OSError, RuntimeError) as e:
            plans.append(Plan(zp, zname, PdfInfo(zp), "error", f"cannot open ZIP: {e}", kind="zip"))
    if progress:
        progress(total, total, "")

    # 3. exact duplicates (same bytes) -> _Duplicates
    if opts.duplicates:
        groups: dict = {}
        for pl in plans:
            if pl.sha and pl.status != "error":
                groups.setdefault(pl.sha, []).append(pl)
        for same in groups.values():
            if len(same) < 2:
                continue
            same.sort(key=_keeper_rank)
            keep = same[0]
            for pl in same[1:]:
                if pl.kind == "member":           # never unpack a second copy
                    pl.status, pl.reason = "skip", f"already there as {keep.old_name} (not unpacked again)"
                    pl.target_dir, pl.dup = "", True
                    continue
                pl.status, pl.reason, pl.dup = "duplicate", f"same content as {keep.old_name}", True
                pl.target_dir = os.path.join(folder, DUP_FOLDER)
                pl.new_name = os.path.basename(pl.member) if pl.kind == "member" else os.path.basename(pl.path)

    # 4. type folders
    if opts.categorize:
        for pl in plans:
            if pl.status in ("error", "duplicate"):
                continue
            base = os.path.dirname(pl.path)
            if os.path.basename(base) in CATEGORIES:
                base = os.path.dirname(base)
            cat = pl.info.kind or "Unsorted"
            if pl.status == "skip" and pl.reason == "no title found":
                cat = "Unsorted"
            pl.category = cat
            pl.target_dir = os.path.join(base, cat)
            if pl.status in ("same", "skip") and pl.kind != "member":
                if os.path.normcase(pl.target_dir) != os.path.normcase(os.path.dirname(pl.path)):
                    pl.status, pl.reason = "rename", f"move to {cat}"

    # 5. make every target name unique (existing files + earlier plans)
    resolve_names(plans)
    for pl in plans:
        if pl.status == "rename" and pl.kind != "member" and pl.new_name == os.path.basename(pl.path) \
                and os.path.normcase(pl.dest_dir()) == os.path.normcase(os.path.dirname(pl.path)):
            pl.status = "same"
    return plans


def resolve_names(plans: list[Plan]) -> None:
    """Add ' (2)', ' (3)' ... where two files would get the same name in the same folder."""
    used: dict = {}

    def names_in(d):
        key = os.path.normcase(d)
        if key not in used:
            try:
                used[key] = {n.lower() for n in os.listdir(d)}
            except OSError:
                used[key] = set()
        return used[key]

    # files that stay where they are keep their names
    for pl in plans:
        if pl.kind != "member" and (pl.status not in ("rename", "duplicate")):
            names_in(os.path.dirname(pl.path))
    for pl in plans:
        if pl.status not in ("rename", "duplicate"):
            continue
        d = pl.dest_dir()
        taken = names_in(d)
        if pl.kind != "member" and os.path.normcase(d) == os.path.normcase(os.path.dirname(pl.path)):
            taken.discard(os.path.basename(pl.path).lower())
        base, ext = os.path.splitext(pl.new_name)
        base = re.sub(r" \(\d+\)$", "", base) if pl.new_name.lower() in taken else base
        new, n = pl.new_name, 2
        while new.lower() in taken:
            new = f"{base} ({n}){ext}"; n += 1
        pl.new_name = new
        taken.add(new.lower())


# --------------------------------------------------------------------------------------
# Apply / undo
# --------------------------------------------------------------------------------------
def send_to_recycle_bin(path: str) -> str:
    """Windows: Recycle Bin (restore it from there); returns "".
    Elsewhere: move into a '_Deleted ZIPs' folder next to it; returns the new path."""
    path = os.path.abspath(path)
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes

        class SHFILEOPSTRUCTW(ctypes.Structure):
            _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT), ("pFrom", wintypes.LPCWSTR),
                        ("pTo", wintypes.LPCWSTR), ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                        ("hNameMappings", ctypes.c_void_p), ("lpszProgressTitle", wintypes.LPCWSTR)]
        FO_DELETE, FOF_SILENT, FOF_NOCONFIRMATION, FOF_ALLOWUNDO, FOF_NOERRORUI = 3, 0x4, 0x10, 0x40, 0x400
        op = SHFILEOPSTRUCTW(None, FO_DELETE, path + "\0", None,
                             FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI, False, None, None)
        rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
        if rc or op.fAnyOperationsAborted or os.path.exists(path):
            raise OSError(f"could not move to the Recycle Bin (code {rc})")
        return ""
    d = os.path.join(os.path.dirname(path), "_Deleted ZIPs")
    os.makedirs(d, exist_ok=True)
    dst = _free_path(os.path.join(d, os.path.basename(path)))
    os.rename(path, dst)
    return dst


def _free_path(p: str) -> str:
    if not os.path.exists(p):
        return p
    base, ext = os.path.splitext(p)
    n = 2
    while os.path.exists(f"{base} ({n}){ext}"):
        n += 1
    return f"{base} ({n}){ext}"


def _safe_member_path(root: str, name: str) -> str | None:
    """Where a ZIP member goes inside `root`; None for unsafe names ('../x', 'C:/x')."""
    parts = [safe_filename(p) for p in re.split(r"[\\/]+", name) if p not in ("", ".", "..")]
    parts = [p for p in parts if p]
    if not parts or "__MACOSX" in parts:
        return None
    dst = os.path.abspath(os.path.join(root, *parts))
    return dst if dst.startswith(os.path.abspath(root) + os.sep) else None


def apply_plans(plans: list[Plan], log_dir: str, opts: Options | None = None) -> tuple[str, int, list[str]]:
    """Carry out the plan. Every step goes into an undo log, written after each step."""
    opts = opts or Options()
    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    log_path = os.path.join(log_dir, f"{UNDO_PREFIX}{stamp}.json")
    ops, errors = [], []
    n = 0

    def save_log():
        with open(log_path, "w", encoding="utf-8") as f:
            json.dump({"version": __version__, "created": stamp, "ops": ops}, f, ensure_ascii=False, indent=1)

    def ensure_dir(d):
        missing = []
        while d and not os.path.isdir(d):
            missing.append(d); d = os.path.dirname(d)
        for m in reversed(missing):
            os.mkdir(m)
            ops.append({"op": "mkdir", "path": m})

    for pl in plans:
        if pl.kind == "member":
            continue
        if pl.status not in ("rename", "duplicate"):
            pl.final_path = pl.path if pl.status != "error" else ""
            continue
        dst = os.path.join(pl.dest_dir(), pl.new_name)
        try:
            if os.path.exists(dst):
                if pl.status != "duplicate":
                    raise FileExistsError(f"target exists: {pl.new_name}")
                dst = _free_path(dst)
            ensure_dir(os.path.dirname(dst))
            os.rename(pl.path, dst)
            ops.append({"op": "move", "from": pl.path, "to": dst})
            pl.final_path = dst
            n += 1
        except Exception as e:
            errors.append(f"{pl.old_name}: {e}")
        save_log()

    # ZIPs with several PDFs: unpack, renaming the PDFs on the way out
    by_zip: dict = {}
    for pl in plans:
        if pl.kind == "member":
            by_zip.setdefault(pl.path, []).append(pl)
    for zp, members in by_zip.items():
        if not any(m.status == "rename" for m in members):
            continue
        unpack = os.path.join(os.path.dirname(zp), safe_filename(os.path.splitext(os.path.basename(zp))[0]) or "unzipped")
        plan_of = {m.member: m for m in members}
        zip_errors = 0
        try:
            with zipfile.ZipFile(zp) as z:
                for zi in z.infolist():
                    if zi.is_dir():
                        continue
                    mp = plan_of.get(zi.filename)
                    if mp and (mp.status == "duplicate" or mp.dup):
                        continue
                    if mp and mp.status == "rename":
                        dst = os.path.join(mp.dest_dir(), mp.new_name)
                    else:
                        dst = _safe_member_path(unpack, zi.filename)
                        if not dst:
                            continue
                    try:
                        dst = _free_path(dst)
                        ensure_dir(os.path.dirname(dst))
                        with z.open(zi) as src, open(dst, "xb") as out:
                            while True:
                                chunk = src.read(1 << 20)
                                if not chunk:
                                    break
                                out.write(chunk)
                        ops.append({"op": "extract", "zip": zp, "member": zi.filename, "to": dst})
                        if mp:
                            mp.final_path = dst
                            n += mp.status == "rename"
                    except Exception as e:
                        zip_errors += 1
                        errors.append(f"{os.path.basename(zp)} \u203a {zi.filename}: {e}")
                    save_log()
        except Exception as e:
            zip_errors += 1
            errors.append(f"{os.path.basename(zp)}: {e}")
        if opts.delete_zips and not zip_errors:
            try:
                moved = send_to_recycle_bin(zp)
                ops.append({"op": "move", "from": zp, "to": moved} if moved else {"op": "recycle", "path": zp})
            except Exception as e:
                errors.append(f"{os.path.basename(zp)}: kept, {e}")
            save_log()
    if not ops:
        save_log()
    return log_path, n, errors


def undo(log_path: str) -> tuple[int, list[str]]:
    with open(log_path, encoding="utf-8") as f:
        data = json.load(f)
    ops = data.get("ops")
    if ops is None:                                    # logs from version 1.x
        ops = [{"op": "move", "from": r["from"], "to": r["to"]} for r in data.get("renames", [])]
    n, errors = 0, []
    recycled = {o["path"] for o in ops if o.get("op") == "recycle"}
    for o in reversed(ops):
        kind = o.get("op")
        try:
            if kind == "move":
                if os.path.exists(o["from"]):
                    raise FileExistsError(f"original name is taken again: {os.path.basename(o['from'])}")
                os.rename(o["to"], o["from"]); n += 1
            elif kind == "extract":
                if o["zip"] in recycled and not os.path.exists(o["zip"]):
                    continue                           # the ZIP is in the Recycle Bin: keep the unpacked copy
                if os.path.exists(o["to"]):
                    os.remove(o["to"]); n += 1
            elif kind == "recycle":
                if not os.path.exists(o["path"]):
                    errors.append(f"{os.path.basename(o['path'])} was sent to the Recycle Bin; restore it from there "
                                  f"(its unpacked files were kept)")
            elif kind == "mkdir":
                try:
                    os.rmdir(o["path"])               # only if empty
                except OSError:
                    pass
        except Exception as e:
            errors.append(f"{os.path.basename(o.get('to') or o.get('path', ''))}: {e}")
    if not errors or all("Recycle Bin" in e for e in errors):
        os.replace(log_path, log_path + ".undone")
    return n, errors


def latest_undo_log(folder: str) -> str:
    try:
        logs = sorted(f for f in os.listdir(folder) if f.startswith(UNDO_PREFIX) and f.endswith(".json"))
    except OSError:
        return ""
    return os.path.join(folder, logs[-1]) if logs else ""


# --------------------------------------------------------------------------------------
# Reports: CSV and Excel catalogue
# --------------------------------------------------------------------------------------
CATALOGUE_COLS = ["Type", "File name", "Title", "First author", "Year", "Journal", "DOI", "Standard no.",
                  "Folder", "Old name", "Status", "Check?", "Confidence", "Found from"]


def catalogue_rows(plans: list[Plan]) -> list[list]:
    rows = []
    for p in plans:
        final = p.final_path or (os.path.join(p.dest_dir(), p.new_name) if p.status in ("rename", "duplicate") else p.path)
        typ = "Duplicate" if p.status == "duplicate" else (p.category or p.info.kind or "")
        rows.append([typ, os.path.basename(final), p.info.title, p.info.author, p.info.year, p.info.journal,
                     p.info.doi, p.info.std, os.path.dirname(final), p.old_name, p.status,
                     "check" if p.check else "", p.info.confidence or "", p.info.source])
    return rows


def save_csv(plans: list[Plan], path: str) -> None:
    with open(path, "w", newline="", encoding="utf-8-sig") as f:   # utf-8-sig opens cleanly in Excel
        w = csv.writer(f)
        w.writerow(CATALOGUE_COLS + ["Reason"])
        for p, row in zip(plans, catalogue_rows(plans)):
            w.writerow(row + [p.reason])


def save_catalogue(plans: list[Plan], path: str) -> None:
    """Excel list of the whole library: one row per file, links to the file and to its DOI page."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise RuntimeError("Excel export needs openpyxl (pip install openpyxl). Use 'Save preview as CSV' instead.")
    wb = Workbook()
    ws = wb.active
    ws.title = "Library"
    ws.append(CATALOGUE_COLS)
    head_fill = PatternFill("solid", fgColor="1F4E79")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = head_fill
        c.alignment = Alignment(vertical="center")
    check_fill = PatternFill("solid", fgColor="FFF2CC")
    rows = catalogue_rows(plans)
    rows.sort(key=lambda r: (CATEGORIES.index(r[0]) if r[0] in CATEGORIES else 99, r[1].lower()))
    for r in rows:
        ws.append(r)
        i = ws.max_row
        full = os.path.join(r[8], r[1])
        if r[1] and os.path.exists(full):
            ws.cell(i, 2).hyperlink = "file:///" + full.replace("\\", "/")
            ws.cell(i, 2).font = Font(color="0563C1", underline="single")
        if r[6]:
            ws.cell(i, 7).hyperlink = "https://doi.org/" + r[6]
            ws.cell(i, 7).font = Font(color="0563C1", underline="single")
        if r[11]:
            for c in ws[i]:
                c.fill = check_fill
    widths = [20, 60, 70, 16, 7, 30, 26, 24, 50, 45, 10, 8, 11, 14]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    s2 = wb.create_sheet("Summary")
    s2.append(["Type", "Files"])
    for c in s2[1]:
        c.font = Font(bold=True)
    cnt = Counter(r[0] for r in rows)
    for cat in CATEGORIES + ["Duplicate", ""]:
        if cnt.get(cat):
            s2.append([cat or "(not sorted)", cnt[cat]])
    s2.append(["Total", len(rows)])
    s2["A" + str(s2.max_row)].font = Font(bold=True)
    s2.column_dimensions["A"].width = 26
    s2.append([])
    s2.append([f"Made by Academic PDF Renamer {__version__} on {_dt.date.today().isoformat()}"])
    wb.save(path)


# --------------------------------------------------------------------------------------
# Settings (remembered between runs)
# --------------------------------------------------------------------------------------
def settings_path() -> str:
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "Academic PDF Renamer", "settings.json")


def load_settings() -> dict:
    try:
        with open(settings_path(), encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(d: dict) -> None:
    try:
        os.makedirs(os.path.dirname(settings_path()), exist_ok=True)
        with open(settings_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
    except OSError:
        pass


# --------------------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------------------
def cli(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Rename research PDFs (and standards, patents, PDFs in ZIPs) from their content.")
    ap.add_argument("folder", nargs="?", help="folder with PDF files")
    ap.add_argument("-r", "--recursive", action="store_true", help="include subfolders")
    ap.add_argument("--apply", action="store_true", help="really rename (default is preview only)")
    ap.add_argument("--online", action="store_true", help="use Crossref (internet) to confirm title/author/year")
    ap.add_argument("--zips", action="store_true", help="also handle ZIP files that contain PDFs")
    ap.add_argument("--delete-zips", action="store_true", help="after unpacking a ZIP with several PDFs, send it to the Recycle Bin")
    ap.add_argument("--sort", action="store_true", help="move files into type folders (Research Articles, Reviews, ...)")
    ap.add_argument("--dups", action="store_true", help=f"move exact duplicate files to a {DUP_FOLDER} folder")
    ap.add_argument("--bodies", default="", help='extra standard bodies, comma separated, e.g. "KWS,CLSI"')
    ap.add_argument("--no-notes", action="store_true", help="do not keep Arabic notes from old file names")
    ap.add_argument("--redo", action="store_true", help="also re-process files already renamed")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE, help='name pattern, default "{author} {year} - {title}"')
    ap.add_argument("--csv", help="save the preview table to this CSV file")
    ap.add_argument("--catalogue", metavar="XLSX", help="save an Excel catalogue of the files")
    ap.add_argument("--undo", metavar="LOG", help="undo a previous run using its log file")
    ap.add_argument("--version", action="version", version=__version__)
    a = ap.parse_args(argv)

    if a.undo:
        n, errs = undo(a.undo)
        print(f"Restored {n} files.")
        for e in errs:
            print("  !", e)
        return 1 if errs else 0
    if not a.folder:
        ap.print_help(); return 2
    if not os.path.isdir(a.folder):
        print("Folder not found:", a.folder); return 2
    opts = Options(recursive=a.recursive, online=a.online, keep_notes=not a.no_notes, template=a.template,
                   skip_done=not a.redo, zips=a.zips, categorize=a.sort, duplicates=a.dups,
                   delete_zips=a.delete_zips, extra_bodies=[b for b in re.split(r"[,;\s]+", a.bodies) if b])

    def prog(i, n, p):
        if n:
            sys.stdout.write(f"\rReading {i}/{n} ..."); sys.stdout.flush()
    plans = plan_folder(a.folder, progress=prog, opts=opts)
    print()
    c = Counter(p.status for p in plans)
    for p in plans:
        if p.status in ("rename", "duplicate"):
            where = f"  [{os.path.relpath(p.dest_dir(), a.folder)}]" if p.target_dir else ""
            flag = "  (check)" if p.check else ""
            print(f"  {p.old_name}\n    -> {p.new_name}{where}{flag}")
        elif p.status in ("skip", "error"):
            print(f"  [{p.status}] {p.old_name}: {p.reason}")
    print(f"\n{c['rename']} to rename/move, {c['duplicate']} duplicates, {c['same']} unchanged, "
          f"{c['skip']} skipped, {c['error']} errors")
    if a.csv:
        save_csv(plans, a.csv); print("Preview saved to", a.csv)
    if a.apply and (c["rename"] or c["duplicate"]):
        log, n, errs = apply_plans(plans, os.path.abspath(a.folder), opts)
        print(f"Done: {n} files. Undo log: {log}")
        for e in errs:
            print("  !", e)
    elif c["rename"] or c["duplicate"]:
        print("Preview only. Add --apply to rename.")
    if a.catalogue:
        save_catalogue(plans, a.catalogue); print("Catalogue saved to", a.catalogue)
    return 0


# --------------------------------------------------------------------------------------
# GUI lives in app_gui.py
# --------------------------------------------------------------------------------------
def gui() -> None:
    import app_gui
    app_gui.gui()


if __name__ == "__main__":
    if len(sys.argv) > 1:
        sys.exit(cli())
    gui()
