"""Small synthetic PDFs that imitate real first pages (used by the tests)."""
import os
import zipfile
import pymupdf


def make_pdf(path, lines, meta_title=""):
    """lines = [(font_size, text), ...] written top to bottom on one A4 page."""
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    y = 60
    for size, text in lines:
        for chunk in _wrap(text, size):
            page.insert_text((50, y), chunk, fontsize=size, fontname="helv")
            y += size * 1.4
        y += size * 0.4
    page2 = doc.new_page(width=595, height=842)
    page2.insert_text((50, 60), "Normative references: ISO 7218, ISO 6887-1:2017, ISO 11133:2014.", fontsize=9)
    if meta_title:
        doc.set_metadata({"title": meta_title})
    data = doc.tobytes()
    doc.close()
    if path:
        with open(path, "wb") as f:
            f.write(data)
    return data


def _wrap(text, size, width=495):
    max_chars = max(10, int(width / (size * 0.5)))
    words, out, cur = text.split(), [], ""
    for w in words:
        if len(cur) + len(w) + 1 > max_chars:
            out.append(cur); cur = w
        else:
            cur = (cur + " " + w).strip()
    return out + ([cur] if cur else [])


SAMPLES = {
    "iso.pdf": [(12, "INTERNATIONAL STANDARD"), (14, "ISO 16000-20"), (10, "First edition 2014-12-01"),
                (20, "Indoor air  -  Part 20: Detection and counting of moulds  -  Determination of total spore count"),
                (11, "Air int\u00e9rieur  -  Partie 20: D\u00e9tection et d\u00e9nombrement des moisissures"),
                (9, "Reference number ISO 16000-20:2014(E)"), (9, "\u00a9 ISO 2014")],
    "bs.pdf": [(16, "BS ISO 16000-20:2014"), (12, "BSI Standards Publication"),
               (20, "Indoor air Part 20: Detection and counting of moulds  -  Determination of total spore count"),
               (9, "National foreword. This British Standard is the UK implementation of ISO 16000-20:2014.")],
    "bsen.pdf": [(16, "BS EN ISO 6579-1:2017"), (12, "BSI Standards Publication"),
                 (20, "Microbiology of the food chain  -  Horizontal method for the detection, enumeration and serotyping of Salmonella"),
                 (9, "National foreword. This British Standard is the UK implementation of EN ISO 6579-1:2017.")],
    "astm.pdf": [(9, "Designation: D5464 - 16"), (16, "Standard Test Method for pH Measurement of Water of Low Conductivity1"),
                 (9, "This standard is issued under the fixed designation D5464; the number immediately following "
                     "the designation indicates the year of original adoption.")],
    "aoac.pdf": [(14, "AOAC Official Method 2011.03"),
                 (16, "Detection of Listeria monocytogenes in Foods by Real-Time PCR"),
                 (9, "First Action 2011")],
    "apha.pdf": [(14, "9223 ENZYME SUBSTRATE COLIFORM TEST"), (11, "Standard Methods 9223 B-2016"),
                 (16, "Enzyme Substrate Test for Total Coliforms and Escherichia coli"),
                 (9, "Standard Methods for the Examination of Water and Wastewater. Approved by Standard Methods Committee, 2016.")],
    "gso.pdf": [(12, "GSO ISO 4833-1:2013"), (12, "Gulf Standard"),
                (18, "Microbiology of the food chain - Horizontal method for the enumeration of microorganisms - "
                     "Part 1: Colony count at 30 degrees C by the pour plate technique"),
                (9, "GCC Standardization Organization (GSO)")],
    "kws.pdf": [(12, "KWS 1234:2019"), (12, "Kuwaiti Standard"),
                (18, "Bottled drinking water - Microbiological requirements"), (9, "Public Authority for Industry")],
    "review.pdf": [(10, "REVIEW ARTICLE"), (18, "Phenotype MicroArrays for bacterial physiology and taxonomy"),
                   (11, "Barry R. Bochner, Laura Ames"), (9, "Abstract We review the use of phenotype arrays."),
                   (9, "Keywords: phenomics. https://doi.org/10.1093/femsre/fuy001 Received 3 March 2018")],
    "article_cites_iso.pdf": [(18, "Survival of Salmonella in tahini detected with the ISO 6579-1 method"),
                              (11, "Ahmed Al-Ali, Sara Hussain"),
                              (9, "Abstract Samples were tested according to ISO 6579-1:2017 and ISO 16000-20:2014. "
                                  "Introduction Food safety ... doi: 10.1016/j.fm.2020.103456 Received 2 May 2020")],
    "thesis.pdf": [(18, "Microbial community profiling of desert soils using Biolog EcoPlates"),
                   (12, "Fatima Al-Sabah"),
                   (11, "A thesis submitted in partial fulfillment of the requirements for the degree of Master of Science"),
                   (10, "Kuwait University 2019")],
    "chapter.pdf": [(10, "Chapter 7"), (18, "Phenotypic characterization of environmental bacteria"),
                    (11, "John Smith"), (9, "In: Methods in Microbiology (eds. A. Jones, B. Brown). ISBN 978-0-12-345678-9, 2015")],
}


def build(folder):
    """Write all samples into `folder`; returns the folder."""
    os.makedirs(folder, exist_ok=True)
    for name, lines in SAMPLES.items():
        make_pdf(os.path.join(folder, name), lines)
    return folder


def make_zip(path, members):
    """members = {name_inside: pdf_bytes or str text file}"""
    with zipfile.ZipFile(path, "w") as z:
        for n, d in members.items():
            z.writestr(n, d)
