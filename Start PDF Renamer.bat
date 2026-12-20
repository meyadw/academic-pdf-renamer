@echo off
REM Double-click to open Academic PDF Renamer (needs Python 3.9+ from python.org)
cd /d "%~dp0"
python -c "import pymupdf, openpyxl" 2>nul || (
  echo Installing PyMuPDF and openpyxl (one time only)...
  python -m pip install --user pymupdf openpyxl
)
start "" pythonw pdf_renamer.py
