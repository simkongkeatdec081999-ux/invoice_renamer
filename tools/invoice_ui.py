"""Tool 1 - PDF Renamer: upload CO/GSP PDFs (single or combined), get one PDF per invoice named by the INVOICE NO inside."""
import base64
import hashlib
import io
import os
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import streamlit as st

from extractor import VERSION, Part, extract_invoice_no, safe_name, split_pdf, unique_names
from tools.common import wide

_KEYS = ("inv_sig", "inv_rows", "inv_blobs", "inv_whole", "inv_editor")


def _read(data: bytes, split: bool) -> list:
    """-> list of Part. split=False keeps the old behaviour (whole file = one part)."""
    if split:
        return split_pdf(data)
    r = extract_invoice_no(data)
    return [Part([r.page or 1], r, data)]


def _pages(p: Part) -> str:
    return str(p.pages[0]) if len(p.pages) == 1 else f"{p.pages[0]}-{p.pages[-1]}"


def render():
    st.subheader("📄 PDF Renamer by Invoice No")
    st.caption(f"Upload PDFs → invoice number is read from inside each PDF → download renamed files.  ·  reader version {VERSION}")
    c1, c2 = st.columns([1, 3])
    with c1:
        if st.button("🔄 Re-read all PDFs", key="inv_reread"):
            for k in _KEYS:
                st.session_state.pop(k, None)
            st.rerun()
    with c2:
        split = st.checkbox("Split combined PDFs (one file per invoice no)", value=True, key="inv_split",
                            help="A PDF holding several invoices is cut into one PDF per invoice number. "
                                 "Consecutive pages with the same number stay together.")

    files = st.file_uploader("Upload PDF files", type="pdf", accept_multiple_files=True, key="inv_files")
    if not files:
        return                                   # (not st.stop(): that would also stop the other tab)

    # ---- read invoice numbers (cached per upload set) ----
    sig = (VERSION, split) + tuple((f.name, f.size) for f in files)   # new version -> old cached results are discarded
    if st.session_state.get("inv_sig") != sig:
        data_by_name = {f.name: f.getvalue() for f in files}
        results = {}
        by_hash = {}                                            # identical files (same content) are read only once
        for name, data in data_by_name.items():
            by_hash.setdefault(hashlib.sha1(data).hexdigest(), []).append(name)
        workers = max(1, min(4, os.cpu_count() or 1))           # several PDFs / pages at once (Tesseract = separate processes)
        bar = st.progress(0.0, text="Reading invoice numbers...")
        groups = list(by_hash.values())
        if split:
            # files one after another; the PAGES of each file are read in parallel inside split_pdf
            for gi, names in enumerate(groups):
                def tick(done, total, gi=gi, nm=names[0]):
                    bar.progress((gi + done / max(total, 1)) / len(groups),
                                 text=f"{nm}: page {done}/{total}  (file {gi + 1}/{len(groups)}, {workers} at a time)")
                parts = split_pdf(data_by_name[names[0]], workers=workers, progress=tick)
                for name in names:
                    results[name] = parts
        else:
            done = 0
            with ThreadPoolExecutor(max_workers=workers) as pool:
                futures = {pool.submit(_read, data_by_name[names[0]], False): names for names in groups}
                for fut in as_completed(futures):
                    for name in futures[fut]:
                        results[name] = fut.result()
                        done += 1
                    bar.progress(done / len(files), text=f"{done}/{len(files)} read  ({workers} at a time)")
        bar.empty()

        rows, blobs, whole = [], [], []
        for f in files:                                         # keep the original upload order
            parts = results[f.name]
            for p in parts:
                r = p.result
                pic = ("data:image/png;base64," + base64.b64encode(r.line_png).decode()) if r.line_png else None
                rows.append({"Original file": f.name, "Pages": _pages(p), "Invoice No": r.invoice_no,
                             "Status": r.status, "Other reads": r.options, "Invoice line (check)": pic})
                blobs.append(p.pdf)
                whole.append(len(parts) == 1)                   # file was not split -> unread keeps its original name
        st.session_state.update(inv_sig=sig, inv_rows=pd.DataFrame(rows), inv_blobs=blobs, inv_whole=whole)

    df = st.session_state["inv_rows"]
    blobs = st.session_state["inv_blobs"]
    whole = st.session_state["inv_whole"]
    n_src = df["Original file"].nunique()
    if len(df) > n_src:
        st.info(f"{n_src} uploaded file(s) → {len(df)} separate PDFs.")
    st.write("Check the **Invoice No** against the picture of the invoice line. Edit any wrong or missing value; "
             "the new file name updates. Rows marked *review* / *not found* must be checked by eye.")
    edited = st.data_editor(
        df, hide_index=True, **wide(),
        disabled=["Original file", "Pages", "Status", "Other reads", "Invoice line (check)"], key="inv_editor",
        column_config={"Invoice line (check)": st.column_config.ImageColumn("Invoice line (check)", width="large")},
        row_height=70,
    )

    # ---- build new names ----
    base = [safe_name(v) if v and v.strip() else None for v in edited["Invoice No"]]
    named = unique_names([b for b in base if b])
    it = iter(named)
    final = []
    for b, orig, pg, w in zip(base, edited["Original file"], edited["Pages"], whole):
        if b:
            final.append(next(it))
        elif w:
            final.append(orig)                                  # unsplit file, no number: keep its name
        else:
            final.append(f"{os.path.splitext(orig)[0]}_p{pg}.pdf")   # split page, no number: <file>_p5.pdf

    out = edited.copy()
    out["New file name"] = final
    out["Status"] = ["edited" if (e or "") != (o or "") else s
                     for e, o, s in zip(edited["Invoice No"], df["Invoice No"], df["Status"])]
    st.dataframe(out[["Original file", "Pages", "New file name", "Status"]], hide_index=True, **wide())

    missing = int((out["Status"] == "not found").sum() + (out["Status"] == "review").sum())
    if missing:
        st.warning(f"{missing} file(s) need a check (status 'review' / 'not found'). "
                   "PDFs with no invoice number keep their original name (split pages get _p<page>).")

    # ---- download ----
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for new, blob in zip(out["New file name"], blobs):
            z.writestr(new, blob)
    st.download_button("⬇️ Download renamed PDFs (ZIP)", buf.getvalue(),
                       file_name="renamed_pdfs.zip", mime="application/zip", type="primary", key="inv_download")
