"""Tab 7 - FCR Splitter UI.

Combined Forwarder's Cargo Receipt PDF + ETD loading-plan Excel
  -> one FCR PDF per invoice (original layout, totals checked against the ETD).
"""
import io
import os
import tempfile
import zipfile

import pandas as pd
import streamlit as st

from . import fcr_split

K = "fcr_"          # widget / session-state key prefix (keeps this tab separate from the others)


def process(pdf_bytes, etd_bytes, etd_name="etd.xlsx", force=False):
    """Run the splitter on uploaded bytes. Returns dict(rows, files, logs, zip)."""
    suffix = os.path.splitext(etd_name)[1].lower() or ".xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, "fcr.pdf")
        etd_path = os.path.join(tmp, "etd" + suffix)
        out_dir = os.path.join(tmp, "out")
        with open(pdf_path, "wb") as f:
            f.write(pdf_bytes)
        with open(etd_path, "wb") as f:
            f.write(etd_bytes)
        logs = []
        results = fcr_split.run(pdf_path, etd_path, out_dir, force=force, log=logs.append)
        files, rows = {}, []
        for inv, status, ct, kg, cb, path in results:
            rows.append({"Invoice": inv, "Status": status, "Cartons": ct, "KGS": kg, "CBM": cb})
            if path and os.path.isfile(path):
                with open(path, "rb") as f:
                    files[os.path.basename(path)] = f.read()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return {"rows": rows, "files": files, "logs": logs, "zip": buf.getvalue()}


def render():
    st.subheader("📑 FCR Splitter")
    st.caption("Combined FCR PDF + ETD Excel → one FCR PDF per invoice, same layout as the original. "
               "Cartons / KGS / CBM are checked against the ETD before a file is written.")

    c1, c2 = st.columns(2)
    pdf_up = c1.file_uploader("Combined FCR PDF", type=["pdf"], key=K + "pdf")
    etd_up = c2.file_uploader("ETD loading plan (Excel)", type=["xlsx", "xlsm"], key=K + "etd")
    force = st.checkbox("Write PDFs even if the figures do not match the ETD", key=K + "force")

    if st.button("Split FCR", type="primary", key=K + "run", disabled=not (pdf_up and etd_up)):
        try:
            with st.spinner("Splitting..."):
                st.session_state[K + "result"] = process(pdf_up.getvalue(), etd_up.getvalue(), etd_up.name, force)
        except Exception as ex:                      # unreadable layout / wrong ETD, etc.
            st.session_state.pop(K + "result", None)
            st.error(f"Could not split this file: {ex}")

    res = st.session_state.get(K + "result")
    if not res:
        return

    rows = res["rows"]
    ok = sum(1 for r in rows if r["Status"] == "OK")
    m1, m2, m3 = st.columns(3)
    m1.metric("Invoices", len(rows))
    m2.metric("Written", len(res["files"]))
    m3.metric("Problems", len(rows) - ok)
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    if len(rows) - ok:
        st.warning("Some invoices did not match the ETD (or are missing). Check the log below.")

    if res["files"]:
        st.download_button("⬇️ Download all (ZIP)", res["zip"], file_name="FCR_split.zip",
                           mime="application/zip", key=K + "zip")
        for i, (name, data) in enumerate(res["files"].items()):
            st.download_button(f"⬇️ {name}", data, file_name=name, mime="application/pdf", key=f"{K}dl{i}")
        st.info("The Maersk stamp is removed from page 1 (it certified the combined receipt). "
                "Have the forwarder stamp and sign each split FCR.")
    with st.expander("Log"):
        st.code("\n".join(res["logs"]))
