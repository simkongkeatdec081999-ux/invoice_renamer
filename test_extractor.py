"""Quick check against sample PDFs (uses pdftoppm if PyMuPDF is not installed)."""
import glob, subprocess, tempfile, os, sys
from PIL import Image
from extractor import extract_invoice_no

def render(pdf_bytes):
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "a.pdf"); open(p, "wb").write(pdf_bytes)
        subprocess.run(["pdftoppm", "-r", "300", "-png", p, os.path.join(d, "pg")], check=True)
        for i, f in enumerate(sorted(glob.glob(os.path.join(d, "pg*.png"))), 1):
            yield i, Image.open(f).copy(), ""

if __name__ == "__main__":
  for f in sys.argv[1:]:
    print(os.path.basename(f), extract_invoice_no(open(f, "rb").read(), render))
