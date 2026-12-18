import os, sys, json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pdf_renamer as R


def lines(*author_lines):
    return [(14, 0, "A Title Line For Testing Purposes")] + [(9, 10 + i, t) for i, t in enumerate(author_lines)]


def test_surnames():
    assert R.surname_from("Barry R. Bochner") == "Bochner"
    assert R.surname_from("Bochner, Barry R.") == "Bochner"
    assert R.surname_from("Christof von Eiff") == "von Eiff"
    assert R.surname_from("C. D. Cruz") == "Cruz"


def test_author_lines():
    cases = {
        "BARRY R. BOCHNER,* HUI-CHUAN HUANG, AND BRUCE N. AMES": "Bochner",
        "Łukasz Jałowiecki , & Joanna Chojniak": "Jałowiecki",
        "Rikky W. Purbojati,a Daniela I. Drautz-Moses,a": "Purbojati",
        "K. Oszust1 • M. Frac1 • J. Lipiec1": "Oszust",
        "MASASHI GAMO* AND TADASHI SHOJI": "Gamo",
        "C.D.Cruz , P. Esteve and P. Tammela": "Cruz",
    }
    for line, want in cases.items():
        assert R.author_from_layout(lines(line), 0) == want, line


def test_sentence_is_not_author():
    assert R.author_from_layout(lines("A simple technique has been devised that allows plate selection"), 0) == ""


def test_safe_name_and_length():
    info = R.PdfInfo(path="x.pdf", title="A: very/long *title* " + "word " * 60, author="Pietiäinen", year="2009", note="هام")
    folder = "C:\\" + "f" * 150
    name = R.build_name(info, folder)
    assert not any(c in name for c in '\\/:*?"<>|')
    assert name.startswith("Pietiainen 2009 - ")
    assert name.endswith("هام.pdf")
    assert len(folder) + 1 + len(name) <= R.MAX_PATH


def test_no_author_gives_year_title():
    info = R.PdfInfo(path="x.pdf", title="Phenomics of Microorganisms", year="2016")
    assert R.build_name(info, "C:\\x") == "2016 - Phenomics of Microorganisms.pdf"


def test_doi_from_filename():
    assert R.doi_from_filename("10.1093@bioinformatics@btn210.pdf") == "10.1093/bioinformatics/btn210"


def test_apply_and_undo(tmp_path):
    a = tmp_path / "a.pdf"; a.write_bytes(b"%PDF-1.4")
    b = tmp_path / "Smith 2020 - Old.pdf"; b.write_bytes(b"%PDF-1.4")
    plans = [R.Plan(str(a), "Smith 2020 - Old.pdf", R.PdfInfo(str(a)), "rename")]
    # target exists -> must refuse, never overwrite
    log, n, errs = R.apply_plans(plans, str(tmp_path))
    assert n == 0 and errs and a.exists() and b.exists()
    plans = [R.Plan(str(a), "Jones 2021 - New.pdf", R.PdfInfo(str(a)), "rename")]
    log, n, errs = R.apply_plans(plans, str(tmp_path))
    assert n == 1 and (tmp_path / "Jones 2021 - New.pdf").exists()
    n, errs = R.undo(log)
    assert n == 1 and a.exists() and not errs
