# Academic PDF Renamer

Rename a folder of research PDFs, standard methods and patents from names like `document (3).pdf`
or `1-s2.0-S0167701214001882-main.pdf` into readable names built from the document itself:

```
Bochner 2001 - Phenotype MicroArrays for High-Throughput Phenotypic Testing and Assay of Gene Function.pdf
BS ISO 16000-20-2014 - Indoor air - Part 20 Detection and counting of moulds - Determination of total spore count.pdf
ASTM D5464-2016 - Standard Test Method for pH Measurement of Water of Low Conductivity.pdf
```

It opens each PDF (also PDFs inside ZIP files), reads the **title**, **first author** and **year**
(or the **standard number** / **patent number**), and proposes a new name.
Nothing is changed until you approve, and every run can be undone.

## Features

- **Preview first.** A table of current name → new name. Edit any name, change any type, or skip rows before renaming.
- **Yellow = please check.** Rows the app is unsure about are highlighted; *Show only rows to check* hides the rest.
- **Undo.** Each run writes an undo log (`.pdf_renamer_undo_<date>.json`) in the folder. One click restores everything,
  including files moved into folders and ZIPs that were unpacked.
- **Standard methods.** ISO, IEC, BS, EN, DIN, ASTM, AOAC, APHA Standard Methods, EPA, GSO, SASO, KWS and many more,
  plus any bodies you add yourself, are named `Number-Year - Title` (see below).
- **ZIP files.** One PDF inside: the ZIP gets the paper's name. Several PDFs: unpacked into a folder named after
  the ZIP and each PDF renamed. Keep the original ZIP or send it to the Recycle Bin.
- **Type folders (optional).** Sort into *Research Articles, Reviews, Standard Methods, Books & Chapters, Theses,
  Patents, Product Sheets & Manuals, Unsorted*.
- **Exact duplicates.** Files with the same content (byte for byte, whatever their names) are moved to a
  `_Duplicates` folder; one copy is kept. Nothing is deleted.
- **Excel catalogue.** One spreadsheet of the whole library: type, file name (click to open), title, first author,
  year, journal, DOI (click to open online), standard number and folder, with a summary sheet.
- **Online check (optional).** Confirms title, first author, year and journal on Crossref, by DOI or,
  when there is no DOI, by searching the title.
- **Help built in.** Quick guide on first start, a tips panel, tooltips on every option, and a Help menu.
- **Remembers your settings** (last folder, options, window size).
- **Keeps your notes.** Arabic words you typed into old names (for example `هام`, `فكرة`) stay at the end of the new name.
- **Safe names.** No characters Windows forbids, accents simplified (`Pietiäinen` → `Pietiainen`), full paths kept under
  the Windows 260-character limit, and existing files are never overwritten (`(2)`, `(3)` … are added).
- Skips files already renamed, so you can run it again safely.

## Install

### Option A: Windows app (no Python needed)
Download `Academic-PDF-Renamer.exe` from the **Releases** page (built automatically by GitHub Actions) and double-click it.
Windows may say *"Windows protected your PC"* the first time, because the app is free and not code-signed:
click **More info → Run anyway**.

### Option B: with Python 3.9+
```bash
pip install -r requirements.txt
python pdf_renamer.py            # opens the window
```
On Windows you can also double-click **`Start PDF Renamer.bat`**.

## How to use (window)

1. **Browse…** and choose the folder. The PDFs are read automatically.
2. Check the table:
   - yellow rows first (or tick *Show only rows to check*),
   - double-click a new name to edit it, double-click the type to change it,
   - select rows and press **Space** to skip them, right-click to open a PDF.
3. Press **2. Rename**.
4. If something looks wrong, press **Undo last run**.

Changed an option? Press **1. Preview again** (F5). **Help ▸ Quick guide** (F1) explains everything inside the app.

## How names are built

| Document | Name |
|---|---|
| Article, review, thesis, book | `FirstAuthor Year - Title.pdf` (no author: `Year - Title.pdf`) |
| ISO / BS / EN / DIN / GSO … | `BS ISO 16000-20-2014 - Title.pdf`, `GSO ISO 4833-1-2013 - Title.pdf` |
| ASTM | `ASTM D5464-2016 - Title.pdf` (ASTM's `-16` written as 2016) |
| AOAC | `AOAC 2011.03 - Title.pdf` (the year is part of the number) |
| APHA Standard Methods | `APHA SM 9223 B-2016 - Title.pdf` |
| US EPA | `EPA Method 1623.1 - Title.pdf` |
| Patent | `US 1234567 B2 Title …` with inventor and year |
| ZIP with one PDF | the paper's name, `.zip` |

**Your own standard bodies:** type them in *Extra standard bodies*, separated by commas (e.g. `KS, CODEX, OIV`).
A standard is recognised when its number is on the first page together with words such as *International Standard*,
*Standard Test Method*, *Official Method*, *Designation:*, *ICS*, *edition* … or when the number is in the file name.
A research paper that only *cites* a standard stays a research paper.

## Command line

```bash
python pdf_renamer.py "C:\Papers"                          # preview only
python pdf_renamer.py "C:\Papers" --apply                  # rename
python pdf_renamer.py "C:\Papers" -r --zips --sort --dups --apply
python pdf_renamer.py "C:\Papers" --bodies "KS,CODEX" --catalogue library.xlsx
python pdf_renamer.py --undo "C:\Papers\.pdf_renamer_undo_20261220-194647.json"
```

| Option | Meaning |
|---|---|
| `-r`, `--recursive` | include subfolders |
| `--apply` | really rename (default is preview) |
| `--zips` | also handle ZIP files that contain PDFs |
| `--delete-zips` | after unpacking a ZIP with several PDFs, send it to the Recycle Bin |
| `--sort` | move files into type folders |
| `--dups` | move exact duplicates to `_Duplicates` |
| `--bodies` | extra standard bodies, comma separated |
| `--online` | confirm on Crossref (needs internet) |
| `--catalogue FILE.xlsx` | save an Excel catalogue |
| `--csv FILE` | save the preview table |
| `--no-notes` | don't keep Arabic notes from old names |
| `--redo` | also re-process files already renamed |
| `--template` | name pattern, default `{author} {year} - {title}` |
| `--undo LOG` | reverse a previous run |

## How accurate is it?

Tested offline (no Crossref) on 419 real microbiology PDFs, compared with names checked by hand:

| Field | Correct |
|---|---|
| Title | 86 % |
| Year | 80 % (most misses are one year off: received vs. published) |
| First author | 71 % (when unsure it leaves the author out instead of guessing) |

Rows below the app's confidence threshold are shown in yellow so you can check them first.
`--online` should raise accuracy for papers listed on Crossref, but online mode was not part of this test.
Standard-method naming was tested on sample first pages imitating ISO, BS, BS EN ISO, ASTM, AOAC, APHA, GSO and KWS documents.

## Build the .exe yourself

```bash
pip install pyinstaller -r requirements.txt
pyinstaller --onefile --windowed --name Academic-PDF-Renamer pdf_renamer.py
```

Every push to `main` (or a tag such as `v2.0.0`) runs `.github/workflows/build-windows.yml`: it runs the tests,
builds the exe and attaches it to the release for the version in `pdf_renamer.py`.

## Tests

```bash
pip install pytest
pytest -q
```

## License

MIT
