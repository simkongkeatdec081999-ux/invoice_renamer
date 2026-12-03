"""Streamlit tab: Bill Apply DAMCO  (ETD loading plan + invoice workbooks -> one waybill sheet per invoice)."""
from __future__ import annotations

import io
import zipfile

import openpyxl
import pandas as pd
import streamlit as st

from tools import billapply as ba

K = "ba_"          # widget-key prefix (keeps this tab isolated from the other tools)


def _expand(uploads) -> list[tuple[str, bytes]]:
    """Uploaded .xlsx files and/or .zip archives -> [(name, bytes)] of every .xlsx inside."""
    out: list[tuple[str, bytes]] = []
    for up in uploads or []:
        data = up.getvalue()
        if up.name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                for n in z.namelist():
                    base = n.rsplit("/", 1)[-1]
                    if n.endswith("/") or base.startswith(("~$", ".")) or "__MACOSX" in n:
                        continue
                    if base.lower().endswith(".xlsx"):
                        out.append((base, z.read(n)))
        elif up.name.lower().endswith(".xlsx"):
            out.append((up.name, data))
    return out


def _classify(files: list[tuple[str, bytes]]):
    etds, invs, other = [], [], []
    for name, data in files:
        try:
            wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
            names = wb.sheetnames
            if ba.DESIGN_SHEET in names:
                invs.append((name, data))
            else:
                ws = wb.worksheets[0]
                head = " ".join(str(c.value or "") for row in ws.iter_rows(min_row=1, max_row=8, max_col=3) for c in row).upper()
                (etds if "LOADING PLAN" in head else other).append((name, data))
            wb.close()
        except Exception:  # noqa: BLE001
            other.append((name, data))
    return etds, invs, other


@st.cache_data(show_spinner=False)
def _parse(files_key: tuple, files: list[tuple[str, bytes]]):
    etds, invs, other = _classify(files)
    return etds, invs, other


def render():
    st.subheader("📦 Bill Apply DAMCO")
    st.caption("ETD loading plan + commercial-invoice workbooks → one **Bill Apply (waybill) sheet per invoice**, "
               "filled into the DAMCO template (sheet name = invoice no.).")

    ups = st.file_uploader("ETD file + invoice workbooks (.xlsx, or one .zip containing them)",
                           type=["xlsx", "zip"], accept_multiple_files=True, key=K + "files")
    with st.expander("Template (optional – the bundled Bill_Apply_DAMCO_ETD.xlsx is used by default)"):
        tpl_up = st.file_uploader("Template override", type=["xlsx"], key=K + "tpl")

    with st.expander("⚙️ Options", expanded=False):
        c1, c2, c3 = st.columns(3)
        seal_mode = c1.selectbox(
            "Seal No. source", ["auto", "carrier", "damco", "both"], key=K + "seal",
            format_func={"auto": "Auto (Carrier seal, else Damco seal)", "carrier": "Carrier seal",
                         "damco": "Damco seal", "both": "Carrier / Damco"}.get,
            help="'Auto' falls back to the Damco seal when the Carrier seal is blank or just repeats the container no.")
        wb_prefix = c2.text_input("Way Bill prefix", value="", key=K + "wbp", placeholder="e.g. KAM2026")
        wb_start = c3.text_input("Way Bill start no.", value="", key=K + "wbs", placeholder="e.g. 102489",
                                 help="Auto-increments per sheet. Leave blank to use the S/O no. from the ETD (e.g. PNH3769374).")
        merge = st.checkbox("Merge lines with the same PO (sum PCS) instead of one row per invoice price line",
                            value=False, key=K + "merge")
        cons = st.text_area("Consignee override (optional, first line = name; blank = take it from each invoice)",
                            value="", height=90, key=K + "cons")
        notify = st.text_input("Notify party", value="SAME AS CONSIGNEE", key=K + "notify")

    if not ups:
        st.info("Upload the ETD workbook and the invoice workbooks (or the zip) to start.")
        return

    files = _expand(ups)
    key = tuple((n, len(b)) for n, b in files)
    etds, invs, other = _parse(key, files)

    if other:
        st.warning("Ignored (not recognised as ETD or invoice): " + ", ".join(n for n, _ in other))
    if not etds:
        st.error("No ETD loading-plan workbook found (a file whose first sheet starts with 'LOADING PLAN').")
        return
    if not invs:
        st.error(f"No invoice workbooks found (they need a '{ba.DESIGN_SHEET}' sheet).")
        return
    if len(etds) > 1:
        etd_name = st.selectbox("Several ETD files found – use:", [n for n, _ in etds], key=K + "etdsel")
    else:
        etd_name = etds[0][0]
    etd_bytes = dict(etds)[etd_name]

    containers = ba.read_etd(io.BytesIO(etd_bytes))
    invoices: dict[str, ba.Invoice] = {}
    for n, b in invs:
        try:
            inv = ba.read_invoice(io.BytesIO(b), n)
            invoices[inv.no] = inv
        except Exception as e:  # noqa: BLE001
            st.warning(f"Could not read invoice file {n}: {e}")
    bills, notes = ba.build_bills(containers, invoices)

    if not bills:
        st.error("No invoice could be matched to the ETD lines.")
        for n in notes:
            st.write("•", n)
        return

    # ---- preview -------------------------------------------------------------------------
    opt = ba.Options(seal_mode=seal_mode, waybill_prefix=wb_prefix, waybill_start=wb_start,
                     merge_same_po=merge, consignee_override=cons, notify=notify or "")
    rows = []
    for i, b in zip(ba.waybill_index(bills), bills):
        c = b.container
        rows.append({
            "Sheet": b.no, "ETD sheet": c.sheet, "Container": c.container,
            "Seal": ba._seal(c, seal_mode),  # noqa: SLF001
            "Way Bill": ba._waybill(opt, i, b),  # noqa: SLF001
            "Cartons": int(round(b.ctns)), "PCS": int(round(b.pcs)),
            "G.W. (kg)": round(b.kgs, 2), "CBM": round(b.cbm, 3),
            "Feeder": f"{c.feeder.strip()} {c.feeder_voy}", "Mother": f"{c.mother.strip()} {c.mother_voy}",
            "Discharge": c.mother_pod.strip(), "Check": "✅" if not b.warnings else "⚠️ " + "; ".join(b.warnings),
        })
    st.markdown(f"**{len(bills)} bill sheet(s)** from `{etd_name}`")
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    for n in notes:
        st.warning(n)
    if any(b.warnings for b in bills):
        st.warning("ETD vs invoice totals differ on the ⚠️ rows – the ETD figures are what is written to the sheet.")

    # ---- generate -------------------------------------------------------------------------
    if st.button("🛠️ Build Bill Apply workbook", type="primary", key=K + "go"):
        try:
            data = ba.build_workbook(bills, opt, template=io.BytesIO(tpl_up.getvalue()) if tpl_up else ba.TEMPLATE_PATH)
        except Exception as e:  # noqa: BLE001
            st.error(f"Build failed: {e}")
            return
        st.session_state[K + "result"] = (ba.output_name(etd_name), data)

    res = st.session_state.get(K + "result")
    if res:
        st.success(f"Ready: {res[0]}")
        st.download_button("⬇️ Download " + res[0], data=res[1], file_name=res[0],
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=K + "dl")
