import os, sys, zipfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pytest
import pdf_renamer as R
import samples


def names(folder):
    out = set()
    for root, dirs, files in os.walk(folder):
        for f in files:
            if not f.startswith(R.UNDO_PREFIX):
                out.add(os.path.relpath(os.path.join(root, f), folder).replace("\\", "/"))
    return out


# ---------- standards ----------
def test_standard_numbers_from_text():
    f = R.find_standards
    assert R.std_display(**{k: f("Designation: D5464 \u2212 16")[0][k] for k in ("prefix", "num", "year", "suffix")}) == "ASTM D5464-2016"
    d = f("ISO/IEC 17025:2017 General requirements")[0]
    assert R.std_display(d["prefix"], d["num"], d["year"]) == "ISO IEC 17025-2017"
    d = f("BS EN ISO 11290-1 2017")[0]
    assert (d["prefix"], d["num"], d["year"]) == ("BS EN ISO", "11290-1", "2017")
    d = f("AOAC Official Method 966.24")[0]
    assert R.std_display(d["prefix"], d["num"], d["year"]) == "AOAC 966.24"
    assert f("XYZ 123:2020") == [] or all(x["prefix"] != "XYZ" for x in f("XYZ 123:2020"))
    d = f("XYZ 123:2020", extra=["xyz"])[0]                      # user-added body
    assert R.std_display(d["prefix"], d["num"], d["year"]) == "XYZ 123-2020"


def test_standard_title_dashes():
    lines = [(12, 50, "INTERNATIONAL STANDARD"), (14, 70, "ISO 16000-20"), (10, 90, "First edition 2014-12-01"),
             (20, 120, "Indoor air \u2014 Part 20: Detection and counting of moulds \u2014"),
             (20, 145, "Determination of total spore count")]
    assert R.standard_title(lines, 842) == "Indoor air - Part 20: Detection and counting of moulds - Determination of total spore count"


EXPECT = {
    "iso.pdf": "ISO 16000-20-2014 - Indoor air - Part 20 Detection and counting of moulds - Determination of total spore count.pdf",
    "bs.pdf": "BS ISO 16000-20-2014 - Indoor air Part 20 Detection and counting of moulds - Determination of total spore count.pdf",
    "astm.pdf": "ASTM D5464-2016 - Standard Test Method for pH Measurement of Water of Low Conductivity.pdf",
    "aoac.pdf": "AOAC 2011.03 - Detection of Listeria monocytogenes in Foods by Real-Time PCR.pdf",
    "apha.pdf": "APHA SM 9223 B-2016 - Enzyme Substrate Test for Total Coliforms and Escherichia coli.pdf",
    "kws.pdf": "KWS 1234-2019 - Bottled drinking water - Microbiological requirements.pdf",
}
KINDS = {"iso.pdf": "Standard Methods", "review.pdf": "Reviews", "thesis.pdf": "Theses",
         "chapter.pdf": "Books & Chapters", "article_cites_iso.pdf": "Research Articles", "gso.pdf": "Standard Methods"}


def test_samples(tmp_path):
    d = samples.build(str(tmp_path))
    for f, want in EXPECT.items():
        info = R.extract_info(os.path.join(d, f))
        assert R.build_name(info, d) == want, f
    for f, want in KINDS.items():
        assert R.extract_info(os.path.join(d, f)).kind == want, f
    cites = R.extract_info(os.path.join(d, "article_cites_iso.pdf"))
    assert not cites.std and cites.author == "Al-Ali"


def test_standard_from_filename(tmp_path):
    p = tmp_path / "BS_EN_ISO_11290-1_2017.pdf"
    samples.make_pdf(str(p), [(18, "Microbiology of the food chain - Listeria monocytogenes - Part 1 Detection method")])
    info = R.extract_info(str(p))
    assert info.std == "BS EN ISO 11290-1-2017"


# ---------- ZIP, duplicates, type folders, undo ----------
@pytest.fixture
def library(tmp_path):
    d = tmp_path / "lib"; d.mkdir()
    rev = samples.make_pdf(str(d / "review.pdf"), samples.SAMPLES["review.pdf"])
    (d / "review (2).pdf").write_bytes(rev)                       # exact duplicate
    samples.make_pdf(str(d / "doc1.pdf"), samples.SAMPLES["astm.pdf"])
    one = samples.make_pdf(None, samples.SAMPLES["thesis.pdf"])
    samples.make_zip(str(d / "download.zip"), {"x/thesis_final.pdf": one})
    many = {"a.pdf": samples.make_pdf(None, samples.SAMPLES["iso.pdf"]),
            "b.pdf": samples.make_pdf(None, samples.SAMPLES["chapter.pdf"]),
            "copy_of_review.pdf": rev,                            # duplicate of a loose file
            "readme.txt": "hello"}
    samples.make_zip(str(d / "pack.zip"), many)
    return d


def test_zip_dups_sort_and_undo(library, tmp_path, monkeypatch):
    def to_folder(path):                                          # stand-in for the Recycle Bin, so undo can check
        dst = os.path.join(os.path.dirname(path), "_Deleted ZIPs", os.path.basename(path))
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        os.rename(path, dst)
        return dst
    monkeypatch.setattr(R, "send_to_recycle_bin", to_folder)
    before = names(str(library))
    opts = R.Options(zips=True, categorize=True, duplicates=True, delete_zips=True)
    plans = R.plan_folder(str(library), opts=opts)
    st = {p.old_name: p.status for p in plans}
    assert st["review (2).pdf"] == "duplicate"
    assert st["pack.zip \u203a copy_of_review.pdf"] == "skip"
    log, n, errs = R.apply_plans(plans, str(library), opts)
    assert not errs, errs
    after = names(str(library))
    assert "Reviews/Bochner 2018 - Phenotype MicroArrays for bacterial physiology and taxonomy.pdf" in after
    assert "_Duplicates/review (2).pdf" in after
    assert "Theses/Al-Sabah 2019 - Microbial community profiling of desert soils using Biolog EcoPlates.zip" in after
    assert "Standard Methods/ASTM D5464-2016 - Standard Test Method for pH Measurement of Water of Low Conductivity.pdf" in after
    assert any(a.startswith("Standard Methods/ISO 16000-20-2014") for a in after)
    assert "Books & Chapters/Smith 2015 - Phenotypic characterization of environmental bacteria.pdf" in after
    assert "pack/readme.txt" in after                             # non-PDF files unpacked into a folder
    assert not any("copy_of_review" in a for a in after)          # duplicate not unpacked
    assert "pack.zip" not in after                                # original ZIP removed (option on)
    xlsx = tmp_path / "cat.xlsx"
    R.save_catalogue(plans, str(xlsx))
    import openpyxl
    ws = openpyxl.load_workbook(xlsx)["Library"]
    assert ws.max_row == len(plans) + 1
    n2, errs2 = R.undo(log)
    assert not errs2, errs2
    assert names(str(library)) == before
    assert not any(os.path.isdir(os.path.join(library, c)) for c in R.CATEGORIES)


def test_keep_zip_by_default(library):
    opts = R.Options(zips=True, duplicates=False)
    plans = R.plan_folder(str(library), opts=opts)
    R.apply_plans(plans, str(library), opts)
    after = names(str(library))
    assert "pack.zip" in after and "pack/readme.txt" in after
    assert any(a.startswith("pack/ISO 16000-20-2014") for a in after)


def test_second_run_changes_nothing(library):
    opts = R.Options(zips=True, categorize=True, duplicates=True)
    plans = R.plan_folder(str(library), opts=opts)
    R.apply_plans(plans, str(library), opts)
    opts.recursive = True
    again = R.plan_folder(str(library), opts=opts)
    assert [p.old_name for p in again if p.status in ("rename", "duplicate")] == []


@pytest.mark.skipif(os.name != "nt", reason="Recycle Bin exists on Windows only")
def test_recycle_bin_windows(tmp_path):
    f = tmp_path / "trash_me.zip"; f.write_bytes(b"x")
    assert R.send_to_recycle_bin(str(f)) == "" and not f.exists()


def test_crossref_title_search(monkeypatch):
    import io, json
    reply = {"message": {"items": [
        {"title": ["Something else entirely"], "author": [{"family": "Nobody", "sequence": "first"}]},
        {"title": ["Phenotype MicroArrays for High-Throughput Phenotypic Testing and Assay of Gene Function"],
         "author": [{"family": "Bochner", "sequence": "first"}], "issued": {"date-parts": [[2001]]},
         "DOI": "10.1101/gr.186501", "container-title": ["Genome Research"], "type": "journal-article"}]}}
    seen = {}

    def fake_urlopen(req, timeout=0):
        seen["url"] = req.full_url
        return io.BytesIO(json.dumps(reply).encode())
    monkeypatch.setattr(R.urllib.request, "urlopen", fake_urlopen)
    got = R.crossref_search("Phenotype Microarrays for high throughput phenotypic testing and assay of gene function")
    assert got["author"] == "Bochner" and got["year"] == "2001" and got["journal"] == "Genome Research"
    assert "query.bibliographic" in seen["url"]
    assert R.crossref_search("A completely different paper about soil fungi in deserts") == {}


def test_confidence_flags_weak_rows():
    good = R.PdfInfo("x", title="Phenomics of microorganisms in soil", author="Smith", year="2010",
                     year_src="text", kind="Research Articles", source="metadata")
    weak = R.PdfInfo("x", title="Report", year="2010", year_src="file-date", kind="Unsorted", source="text")
    assert R.confidence(good) >= R.CHECK_BELOW > R.confidence(weak)
