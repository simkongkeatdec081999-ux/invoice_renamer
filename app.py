"""PDF Tools Suite - eight tools in one app:
   1. Invoice Renamer  (rename CO/GSP PDFs by the INVOICE NO inside)
   2. Customs -> Excel (read customs export PDFs into the CDC export sheet)
   3. CO Invoice No    (extract INVOICE NO / Reference / Date from CO Reference Form PDFs)
   4. Invoice PDF Renamer (C266489_INV.pdf -> C266489.pdf by the Invoice Number inside)
   5. myDSV FCR Bot    (Excel list of FCR # + INVOICE -> download merged FCC PDFs from myDSV)
   6. Bill Apply DAMCO (ETD loading plan + invoice workbooks -> one waybill sheet per invoice)
   7. FCR Splitter     (combined FCR PDF + ETD Excel -> one FCR PDF per invoice, original layout)
   8. Checklist Invoice Swap (adidas customs checklist PDF -> one copy per invoice number)

Run:  streamlit run app.py     (or double-click run.bat)
"""
import streamlit as st

st.set_page_config(page_title="PDF Tools Suite", page_icon="🧰", layout="wide")   # must be the first Streamlit call

from tools import billapply_ui, checklist_swap_ui, co_invoice_ui, customs_ui, dsv_ui, fcr_split_ui, inv_rename_ui, invoice_ui  # noqa: E402

st.title("🧰 PDF Tools Suite")
tab_invoice, tab_customs, tab_co, tab_ren, tab_dsv, tab_bill, tab_fcr, tab_chk = st.tabs(
    ["📄 Invoice Renamer", "🛃 Customs → Excel", "🧾 CO Invoice No", "🏷️ Invoice PDF Renamer",
     "🚚 myDSV FCR Bot", "📦 Bill Apply DAMCO", "📑 FCR Splitter", "📋 Checklist Invoice Swap"])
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
with tab_bill:
    billapply_ui.render()
with tab_fcr:
    fcr_split_ui.render()
with tab_chk:
    checklist_swap_ui.render()
