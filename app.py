"""PDF Renamer - upload CO/GSP PDFs, get them back named by the INVOICE NO inside."""
import base64
import hashlib
import io
import os
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import streamlit as st

from extractor import VERSION, extract_invoice_no, safe_name, unique_names

st.set_page_config(page_title="PDF Renamer by Invoice No", page_icon="📄", layout="wide")
st.title("📄 PDF Renamer by Invoice No")
st.caption(f"Upload PDFs → invoice number is read from inside each PDF → download renamed files.  ·  reader version {VERSION}")
if st.button("🔄 Re-read all PDFs"):
    for k in ("sig", "rows", "blobs", "editor"):
        st.session_state.pop(k, None)
    st.rerun()

files = st.file_uploader("Upload PDF files", type="pdf", accept_multiple_files=True)
if not files:
    st.stop()

# ---- read invoice numbers (cached per upload set) ----
sig = (VERSION,) + tuple((f.name, f.size) for f in files)   # new version -> old cached results are discarded
if st.session_state.get("sig") != sig:
    blobs = {f.name: f.getvalue() for f in files}
    results = {}
    # identical files (same content) are read only once
    by_hash = {}
    for name, data in blobs.items():
        by_hash.setdefault(hashlib.sha1(data).hexdigest(), []).append(name)
    workers = max(1, min(4, os.cpu_count() or 1))          # several PDFs at once (Tesseract runs as separate processes)
    bar = st.progress(0.0, text="Reading invoice numbers...")
    done = 0
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(extract_invoice_no, blobs[names[0]]): names for names in by_hash.values()}
        for fut in as_completed(futures):
            for name in futures[fut]:
                results[name] = fut.result()
                done += 1
            bar.progress(done / len(files), text=f"{done}/{len(files)} read  ({workers} at a time)")
    bar.empty()
    rows = []
    for f in files:                                         # keep the original upload order
        r = results[f.name]
        pic = ("data:image/png;base64," + base64.b64encode(r.line_png).decode()) if r.line_png else None
        rows.append({"Original file": f.name, "Invoice No": r.invoice_no, "Status": r.status,
                     "Other reads": r.options, "Invoice line (check)": pic, "Page": r.page or None})
    st.session_state.update(sig=sig, rows=pd.DataFrame(rows), blobs=blobs)

df = st.session_state["rows"]
st.write("Check the **Invoice No** against the picture of the invoice line. Edit any wrong or missing value; "
         "the new file name updates. Rows marked *review* / *not found* must be checked by eye.")
edited = st.data_editor(
    df, hide_index=True, use_container_width=True,
    disabled=["Original file", "Status", "Other reads", "Invoice line (check)", "Page"], key="editor",
    column_config={"Invoice line (check)": st.column_config.ImageColumn("Invoice line (check)", width="large")},
    row_height=70,
)

# ---- build new names ----
base = [safe_name(v) if v and v.strip() else None for v in edited["Invoice No"]]
named = unique_names([b for b in base if b])
it = iter(named)
final = [next(it) if b else orig for b, orig in zip(base, edited["Original file"])]

out = edited.copy()
out["New file name"] = final
out["Status"] = ["edited" if (e or "") != (o or "") else s
                 for e, o, s in zip(edited["Invoice No"], df["Invoice No"], df["Status"])]
st.dataframe(out[["Original file", "New file name", "Status"]], hide_index=True, use_container_width=True)

missing = int((out["Status"].isin(["not found"])).sum() + (out["Status"] == "review").sum())
if missing:
    st.warning(f"{missing} file(s) need a check (status 'review' / 'not found'). "
               "Files with no invoice number keep their original name.")

# ---- download ----
blobs = st.session_state["blobs"]
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
    for orig, new in zip(out["Original file"], out["New file name"]):
        z.writestr(new, blobs[orig])
st.download_button("⬇️ Download renamed PDFs (ZIP)", buf.getvalue(),
                   file_name="renamed_pdfs.zip", mime="application/zip", type="primary")
