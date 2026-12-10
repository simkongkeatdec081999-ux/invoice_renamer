"""Tab 7 - FCR Splitter UI.

Combined Forwarder's Cargo Receipt PDF(s) + ETD loading-plan Excel file(s)
  -> one FCR PDF per invoice (original layout, totals checked against the ETD).
Upload as many PDFs and Excel files as you like; they are all processed in one run.
"""
import io
import os
import tempfile
import zipfile

import pandas as pd
import streamlit as st

from . import fcr_split

K = "fcr_"          # widget / session-state key prefix (keeps this tab separate from the others)


def process(pdfs, etds, force=False):
    """Run the splitter on uploaded files.
    pdfs / etds: lists of (name, bytes). Returns dict(rows, files, logs, zip)."""
    with tempfile.TemporaryDirectory() as tmp:
        out_dir = os.path.join(tmp, "out")
        pdf_paths, etd_paths = [], []
        for i, (name, data) in enumerate(pdfs):
            path = os.path.join(tmp, f"fcr{i}.pdf")
            with open(path, "wb") as f:
                f.write(data)
            pdf_paths.append(path)
        for i, (name, data) in enumerate(etds):
            path = os.path.join(tmp, f"etd{i}" + (os.path.splitext(name)[1].lower() or ".xlsx"))
            with open(path, "wb") as f:
                f.write(data)
            etd_paths.append(path)
        logs = []
        results = fcr_split.run_many(pdf_paths, etd_paths, out_dir, force=force, log=logs.append,
                                     pdf_names=[n for n, _ in pdfs], etd_names=[n for n, _ in etds])
        files, rows = {}, []
        for pdf, inv, status, ct, kg, cb, path in results:
            fname = os.path.basename(path) if path and os.path.isfile(path) else ""
            rows.append({"PDF": pdf, "Invoice": inv, "Status": status, "Cartons": ct,
                         "KGS": kg, "CBM": cb, "File": fname})
            if fname:
                with open(path, "rb") as f:
                    files[fname] = f.read()
        report = os.path.join(out_dir, "split_report.csv")
        report_bytes = open(report, "rb").read() if os.path.isfile(report) else b""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
        if report_bytes:
            z.writestr("split_report.csv", report_bytes)
    return {"rows": rows, "files": files, "logs": logs, "zip": buf.getvalue()}


def render():
    st.subheader("📑 FCR Splitter")
    st.caption("Combined FCR PDF(s) + ETD Excel file(s) → one FCR PDF per invoice, same layout as the original. "
               "Cartons / KGS / CBM are checked against the ETD before a file is written. "
               "You can upload several PDFs and several Excel files at once.")

    c1, c2 = st.columns(2)
    pdf_ups = c1.file_uploader("Combined FCR PDF(s)", type=["pdf"], accept_multiple_files=True, key=K + "pdf")
    etd_ups = c2.file_uploader("ETD loading plan (Excel, one or more)", type=["xlsx", "xlsm"],
                               accept_multiple_files=True, key=K + "etd")
    force = st.checkbox("Write PDFs even if the figures do not match the ETD", key=K + "force")

    if st.button("Split FCR", type="primary", key=K + "run", disabled=not (pdf_ups and etd_ups)):
        try:
            with st.spinner(f"Splitting {len(pdf_ups)} PDF(s) against {len(etd_ups)} ETD file(s)..."):
                st.session_state[K + "result"] = process(
                    [(u.name, u.getvalue()) for u in pdf_ups],
                    [(u.name, u.getvalue()) for u in etd_ups], force)
        except Exception as ex:                      # no usable ETD, etc.
            st.session_state.pop(K + "result", None)
            st.error(f"Could not split these files: {ex}")

    res = st.session_state.get(K + "result")
    if not res:
        return

    rows = res["rows"]
    inv_rows = [r for r in rows if r["Invoice"]]
    bad = [r for r in rows if r["Status"] not in ("OK", "DUPLICATE FILE")]
    m1, m2, m3 = st.columns(3)
    m1.metric("Invoices", len(inv_rows))
    m2.metric("Written", len(res["files"]))
    m3.metric("Problems", len(bad))
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    if bad:
        st.warning("Some invoices did not match the ETD, are missing, or a file could not be read. "
                   "Check the log below.")
    if any(r["Status"] == "DUPLICATE FILE" for r in rows):
        st.info("Identical PDF uploads were processed only once.")

    if res["files"]:
        st.download_button("⬇️ Download all (ZIP)", res["zip"], file_name="FCR_split.zip",
                           mime="application/zip", key=K + "zip")
        for i, (name, data) in enumerate(res["files"].items()):
            st.download_button(f"⬇️ {name}", data, file_name=name, mime="application/pdf", key=f"{K}dl{i}")
        st.info("The Maersk stamp on page 1 is kept as in the original.")
    with st.expander("Log"):
        st.code("\n".join(res["logs"]))
