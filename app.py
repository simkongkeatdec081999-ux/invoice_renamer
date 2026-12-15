"""PDF Tools Suite (OCR tools) - runs ONE tool at a time to keep CPU low:
   1. Invoice Renamer  (rename CO/GSP PDFs by the INVOICE NO inside)
   2. Customs -> Excel (read customs export PDFs into the CDC export sheet)
   3. CO Invoice No    (extract INVOICE NO / Reference / Date from CO Reference Form PDFs)
   4. myDSV FCR Bot    (Excel list of FCR # + INVOICE -> download merged FCC PDFs from myDSV; local use)

The light tools (Invoice PDF Renamer, Bill Apply, FCR Splitter, Checklist Swap) live in the
separate pdf_tools_light repo/app.

Run:  streamlit run app.py     (or double-click run.bat)
"""
import importlib

import streamlit as st

st.set_page_config(page_title="PDF Tools Suite", page_icon="🧰", layout="wide")   # must be the first Streamlit call

TOOLS = {
    "📄 Invoice Renamer": "invoice_ui",
    "🛃 Customs → Excel": "customs_ui",
    "🧾 CO Invoice No": "co_invoice_ui",
    "🚚 myDSV FCR Bot": "dsv_ui",
}

st.title("🧰 PDF Tools Suite")
choice = st.radio("Tool", list(TOOLS), horizontal=True, label_visibility="collapsed", key="tool_choice")

# Only the selected tool is imported and run, so the other tools cost no CPU/RAM on each click.
importlib.import_module(f"tools.{TOOLS[choice]}").render()
