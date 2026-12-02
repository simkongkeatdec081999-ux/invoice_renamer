"""PDF Tools Suite - three tools in one app:
   1. Invoice Renamer  (rename CO/GSP PDFs by the INVOICE NO inside)
   2. Customs -> Excel (read customs export PDFs into the CDC export sheet)
   3. CO Invoice No    (extract INVOICE NO / Reference / Date from CO Reference Form PDFs)

Run:  streamlit run app.py     (or double-click run.bat)
"""
import streamlit as st

st.set_page_config(page_title="PDF Tools Suite", page_icon="🧰", layout="wide")   # must be the first Streamlit call

from tools import co_invoice_ui, customs_ui, invoice_ui  # noqa: E402

st.title("🧰 PDF Tools Suite")
tab_invoice, tab_customs, tab_co = st.tabs(["📄 Invoice Renamer", "🛃 Customs → Excel", "🧾 CO Invoice No"])
with tab_invoice:
    invoice_ui.render()
with tab_customs:
    customs_ui.render()
with tab_co:
    co_invoice_ui.render()
