"""Streamlit tab: rename invoice PDFs by the Invoice Number inside (C266489_INV.pdf -> C266489.pdf)."""
import io
import re
import zipfile

import pandas as pd
import streamlit as st

from tools.inv_rename import extract_invoice_number


def _safe(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def render():
    st.subheader("🏷️ Invoice PDF Renamer")
    st.caption("Upload invoice PDFs such as `C266489_INV.pdf`. The Invoice Number is read from inside "
               "each PDF and the file is renamed to `C266489.pdf`.")

    files = st.file_uploader("Invoice PDFs", type=["pdf"], accept_multiple_files=True, key="invren_files")
    if not files:
        st.info("Upload one or more PDFs to start.")
        return

    cache = st.session_state.setdefault("invren_cache", {})
    for f in files:
        key = (f.name, f.size)
        if key not in cache:
            cache[key] = extract_invoice_number(f.getvalue(), f.name)

    rows = []
    for f in files:
        inv, src = cache[(f.name, f.size)]
        rows.append({"Original": f.name, "New name": f"{inv}.pdf" if inv else "",
                     "Source": {"label": "Invoice Number field", "vote": "text match",
                                "filename": "file name only", "": "NOT FOUND"}[src]})
    df = pd.DataFrame(rows)

    missing = int((df["New name"] == "").sum())
    weak = int((df["Source"] == "file name only").sum())
    c1, c2, c3 = st.columns(3)
    c1.metric("Files", len(df))
    c2.metric("Renamed", len(df) - missing)
    c3.metric("Need checking", missing + weak)

    st.write("Edit a **New name** if needed (double-click a cell):")
    edited = st.data_editor(df, key="invren_editor", hide_index=True, use_container_width=True,
                            disabled=["Original", "Source"])

    by_name = {f.name: f for f in files}
    used, final = set(), []
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        for _, r in edited.iterrows():
            new = _safe(str(r["New name"])) or r["Original"]
            if not new.lower().endswith(".pdf"):
                new += ".pdf"
            stem, k = new[:-4], 2
            while new.lower() in used:           # duplicate invoice numbers
                new = f"{stem}_{k}.pdf"
                k += 1
            used.add(new.lower())
            final.append(new)
            z.writestr(new, by_name[r["Original"]].getvalue())

    if any(n != e for n, e in zip(final, edited["New name"])):
        st.warning("Duplicate invoice numbers found - a _2, _3 ... suffix was added.")
    st.download_button("⬇️ Download renamed PDFs (ZIP)", zbuf.getvalue(), "renamed_invoices.zip",
                       "application/zip", key="invren_zip")
