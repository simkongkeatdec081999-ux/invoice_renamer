"""PDF Tools Suite - five tools in one app:
   1. Invoice Renamer  (rename CO/GSP PDFs by the INVOICE NO inside)
   2. Customs -> Excel (read customs export PDFs into the CDC export sheet)
   3. CO Invoice No    (extract INVOICE NO / Reference / Date from CO Reference Form PDFs)
   4. Invoice PDF Renamer (C266489_INV.pdf -> C266489.pdf by the Invoice Number inside)
   5. myDSV FCR Bot    (Excel list of FCR # + INVOICE -> download merged FCC PDFs from myDSV)

Run:  streamlit run app.py     (or double-click run.bat)
"""
import streamlit as st

st.set_page_config(page_title="PDF Tools Suite", page_icon="🧰", layout="wide")   # must be the first Streamlit call

from tools import co_invoice_ui, customs_ui, dsv_ui, inv_rename_ui, invoice_ui  # noqa: E402

st.title("🧰 PDF Tools Suite")
tab_invoice, tab_customs, tab_co, tab_ren, tab_dsv = st.tabs(
    ["📄 Invoice Renamer", "🛃 Customs → Excel", "🧾 CO Invoice No", "🏷️ Invoice PDF Renamer",
     "🚚 myDSV FCR Bot"])
with tab_invoice:
    invoice_ui.render()
with tab_customs:
    customs_ui.render()
with tab_co:
    co_invoice_ui.render()
with tab_ren:
    inv_rename_ui.render()
with tab_dsv:
    dsv_ui.render()
