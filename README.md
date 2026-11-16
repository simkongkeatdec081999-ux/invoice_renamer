# PDF Renamer by Invoice No

Upload scanned CO / GSP PDFs -> reads `INVOICE NO:` inside each PDF -> download ZIP named e.g. `SC260398.pdf`.

## Setup (Windows, one time)
1. Install Python 3.10+.
2. Install **Tesseract OCR** (UB Mannheim build) to `C:\Program Files\Tesseract-OCR\`
   (path is set at top of `extractor.py` if installed elsewhere).
3. Double-click `run.bat` (creates .venv, installs packages, opens the app).

## Rules
- Invoice no is used exactly as printed (e.g. `C265537`, `SC260398`, `C265981-1` - the `-1` suffix is kept).
- Each page is read several ways and the reads are compared; "ok" = at least 2 reads agree on a valid format (`C`/`SC` + 6 digits, optional `-1`). Anything less is "review".
- Same invoice in several PDFs -> `SC260398.pdf`, `SC260398_2.pdf` ...
- Not found / unusual format -> flagged "review"; edit in the table before download.
- Speed: clear scans ~1 s of reading each (plus PDF rendering). Hard scans fall back to a slower, more careful read (10-25 s). Up to 4 PDFs are read at once; identical files are read once.
- Test: `python test_extractor.py sample1.pdf sample2.pdf`

## Run on a Streamlit server (Streamlit Community Cloud)
1. Push this repo to GitHub (`packages.txt` installs Tesseract on the server automatically).
2. share.streamlit.io -> **Create app** -> pick the repo, branch `main`, main file `app.py`.
3. Advanced settings -> Python 3.12 -> Deploy.
4. Settings -> Sharing -> make the app **private** (invoice PDFs are customer documents).

## Build the .exe (Windows)
- Local: `pip install -r requirements.txt pyinstaller` then `python build_exe.py` ->
  `dist\InvoiceRenamer\InvoiceRenamer.exe` (Tesseract is bundled; zip the whole folder to share).
- GitHub: Actions tab -> **Build Windows EXE** -> Run workflow, download `InvoiceRenamer-windows.zip`.
  Pushing a tag like `v1.0.0` also attaches the zip to a GitHub Release.
