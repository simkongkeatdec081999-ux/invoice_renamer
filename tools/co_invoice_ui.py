"""Streamlit tab: CO Invoice No extractor (CO Reference Form / GSP PDFs)."""
import io
import re
import zipfile

import pandas as pd
import streamlit as st

from tools.co_invoice import extract_co_invoice


def _safe(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def render():
    st.subheader("🧾 CO Invoice No Extractor")
    st.caption("Upload CO Reference Form / GSP PDFs (scanned is fine). "
               "Reads the INVOICE NO, Reference No. and Invoice Date from each file.")

    files = st.file_uploader("PDF files", type=["pdf"], accept_multiple_files=True, key="co_inv_files")
    if not files:
        st.info("Upload one or more PDFs to start.")
        return

    # cache results per (name,size) so editing the table / re-running does not redo OCR
    cache = st.session_state.setdefault("co_inv_cache", {})
    todo = [f for f in files if (f.name, f.size) not in cache]
    if todo:
        bar = st.progress(0.0, text="Reading PDFs...")
        for i, f in enumerate(todo, 1):
            try:
                cache[(f.name, f.size)] = extract_co_invoice(f.getvalue(), f.name)
            except Exception as e:  # keep going on a bad file
                from tools.co_invoice import COResult
                cache[(f.name, f.size)] = COResult(file=f.name, note=f"Error: {e}")
            bar.progress(i / len(todo), text=f"Reading PDFs... {i}/{len(todo)}")
        bar.empty()

    rows = []
    for f in files:
        r = cache[(f.name, f.size)]
        rows.append({"File": r.file, "Invoice No": r.invoice_no, "Reference No": r.reference_no,
                     "Invoice Date": r.invoice_date, "Confidence": r.confidence, "Note": r.note})
    df = pd.DataFrame(rows)

    n_ok = int((df["Invoice No"] != "").sum())
    n_chk = int(df["Confidence"].isin(["low", "medium", "none"]).sum())
    c1, c2, c3 = st.columns(3)
    c1.metric("Files", len(df))
    c2.metric("Invoice No found", n_ok)
    c3.metric("Need checking", n_chk)

    st.write("Check / correct the **Invoice No** if needed (double-click a cell):")
    edited = st.data_editor(
        df, key="co_inv_editor", hide_index=True, use_container_width=True,
        disabled=["File", "Reference No", "Invoice Date", "Confidence", "Note"],
    )

    # downloads
    out_df = edited.drop(columns=["Confidence", "Note"])
    xbuf = io.BytesIO()
    with pd.ExcelWriter(xbuf, engine="openpyxl") as xw:
        out_df.to_excel(xw, index=False, sheet_name="CO Invoice")
        ws = xw.sheets["CO Invoice"]
        for col, w in zip("ABCD", (34, 16, 20, 14)):
            ws.column_dimensions[col].width = w

    by_name = {f.name: f for f in files}
    zbuf = io.BytesIO()
    used = set()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        for _, row in edited.iterrows():
            inv = _safe(str(row["Invoice No"]))
            new = f"{inv}.pdf" if inv else row["File"]
            k = 2
            while new.lower() in used:
                new = f"{inv}_{k}.pdf"
                k += 1
            used.add(new.lower())
            z.writestr(new, by_name[row["File"]].getvalue())

    d1, d2, d3 = st.columns(3)
    d1.download_button("⬇️ Excel", xbuf.getvalue(), "co_invoice_numbers.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="co_xlsx")
    d2.download_button("⬇️ CSV", out_df.to_csv(index=False).encode("utf-8-sig"),
                       "co_invoice_numbers.csv", "text/csv", key="co_csv")
    d3.download_button("⬇️ PDFs renamed (ZIP)", zbuf.getvalue(), "co_renamed.zip",
                       "application/zip", key="co_zip")
