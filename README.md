# Academic PDF Renamer

Rename a folder of research PDFs from names like `document (3).pdf` or `1-s2.0-S0167701214001882-main.pdf`
into readable names built from the paper itself:

```
Bochner 2001 - Phenotype MicroArrays for High-Throughput Phenotypic Testing and Assay of Gene Function.pdf
```

It opens each PDF, reads the **title**, **first author** and **year**, and proposes a new name.
Nothing is changed until you approve, and every run can be undone.


## Features

- **Preview first.** You see a table of current name → new name and untick or edit any row before renaming.
- **Undo.** Each run writes an undo log (`.pdf_renamer_undo_<date>.json`) in the folder. One click restores the old names.
- **Smart reading.** Uses PDF metadata, the largest text on page 1 (the title), the author line under it, and dates such as © / Published / Received.
  Handles ResearchGate cover pages, PDFs without spaces in their text, superscript affiliation marks, and US/EP patents (number + inventor + year).
- **Online check (optional).** With *Check online*, papers that have a DOI get their official title, first author and year from Crossref.
- **Keeps your notes.** Arabic words you typed into old names (for example `هام`, `فكرة`) stay at the end of the new name.
- **Safe names.** No characters Windows forbids, accents simplified (`Pietiäinen` → `Pietiainen`), and full paths kept under the Windows 260-character limit.
- **Never overwrites.** If a name already exists, it adds `(2)`, `(3)`, and so on.
- Skips files already named in the `Author Year - Title` pattern, so you can run it again safely.

## Install

### Option A: Windows app (no Python needed)
Download `Academic-PDF-Renamer.exe` from the **Releases** page (built automatically by GitHub Actions) and double-click it.

### Option B: with Python 3.9+
```bash
pip install -r requirements.txt
python pdf_renamer.py            # opens the window
```
On Windows you can also double-click **`Start PDF Renamer.bat`**.

## How to use (window)

1. **Browse…** and choose the folder. Tick *Include subfolders* if you want.
2. The PDFs are read automatically (press **1. Preview again** after changing options). Check the table:
   - double-click a new name to edit it,
   - select rows and press **Space** to skip them.
3. Press **2. Rename**.
4. If something looks wrong, press **Undo last run**.

## Command line

```bash
python pdf_renamer.py "C:\Papers"                  # preview only
python pdf_renamer.py "C:\Papers" --csv plan.csv   # save the preview for Excel
python pdf_renamer.py "C:\Papers" --apply          # rename
python pdf_renamer.py "C:\Papers" -r --online      # include subfolders, confirm with Crossref
python pdf_renamer.py --undo "C:\Papers\.pdf_renamer_undo_20261218-194456.json"
```

| Option | Meaning |
|---|---|
| `-r`, `--recursive` | include subfolders |
| `--apply` | really rename (default is preview) |
| `--online` | look up DOIs on Crossref (needs internet) |
| `--no-notes` | don't keep Arabic notes from old names |
| `--redo` | also re-process files already in `Author Year - Title` form |
| `--template` | name pattern, default `{author} {year} - {title}` |
| `--csv FILE` | save the preview table |
| `--undo LOG` | reverse a previous run |

## How accurate is it?

Tested offline (no Crossref) on 419 real microbiology PDFs, compared with names checked by hand:

| Field | Correct |
|---|---|
| Title | 85 % |
| Year | 80 % (most misses are one year off: received vs. published) |
| First author | 71 % (when unsure it leaves the author out instead of guessing) |

Product sheets, scanned images without text, and books are the hardest cases. That is why the preview step exists.
`--online` should raise accuracy for the ~60 % of papers that print a DOI, but online mode was not part of this test.

## Build the .exe yourself

```bash
pip install pyinstaller pymupdf
pyinstaller --onefile --windowed --name Academic-PDF-Renamer pdf_renamer.py
```

Every push to `main` (or a tag such as `v1.0.0`) runs `.github/workflows/build-windows.yml`: it runs the tests, builds the exe and attaches it to the release for the version in `pdf_renamer.py`.

## Tests

```bash
pip install pytest
pytest -q
```

## License

MIT
