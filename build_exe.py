"""Build a Windows .exe:   python build_exe.py   (add --onefile for a single file; slower to start).

Needs: pip install -r requirements.txt pyinstaller   and Tesseract OCR installed on the build PC
(UB Mannheim build, default folder C:\\Program Files\\Tesseract-OCR). Tesseract is copied into the .exe
folder, so the PCs that run the .exe do NOT need to install anything.
Output: dist/InvoiceRenamer/InvoiceRenamer.exe  (zip the whole folder to share it)
"""
import os
import shutil
import sys

import PyInstaller.__main__

ROOT = os.path.dirname(os.path.abspath(__file__))
TESS_SRC = r"C:\Program Files\Tesseract-OCR"
TESS_VENDOR = os.path.join(ROOT, "vendor", "Tesseract-OCR")
KEEP_LANGS = {"eng.traineddata", "osd.traineddata"}


def prepare_tesseract():
    if not os.path.exists(os.path.join(TESS_VENDOR, "tesseract.exe")):
        if not os.path.exists(os.path.join(TESS_SRC, "tesseract.exe")):
            sys.exit(f"Tesseract not found at {TESS_SRC}. Install it first (UB Mannheim build).")
        shutil.copytree(TESS_SRC, TESS_VENDOR, dirs_exist_ok=True)
    tessdata = os.path.join(TESS_VENDOR, "tessdata")
    for f in os.listdir(tessdata):                      # keep the bundle small: English only
        if f.endswith(".traineddata") and f not in KEEP_LANGS:
            os.remove(os.path.join(tessdata, f))


def main():
    prepare_tesseract()
    sep = os.pathsep
    args = [
        os.path.join(ROOT, "launcher.py"),
        "--name", "InvoiceRenamer",
        "--noconfirm", "--clean",
        "--onefile" if "--onefile" in sys.argv else "--onedir",
        "--collect-all", "streamlit",
        "--recursive-copy-metadata", "streamlit",
        "--collect-all", "pymupdf",
        "--hidden-import", "pytesseract",
        "--add-data", f"{os.path.join(ROOT, 'app.py')}{sep}.",
        "--add-data", f"{os.path.join(ROOT, 'extractor.py')}{sep}.",
        "--add-data", f"{os.path.join(ROOT, '.streamlit')}{sep}.streamlit",
        "--add-data", f"{TESS_VENDOR}{sep}tesseract",
    ]
    PyInstaller.__main__.run(args)


if __name__ == "__main__":
    main()
