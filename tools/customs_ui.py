"""Tool 2 - Customs PDF -> Excel: read customs export PDFs, review the rows, download the CDC export sheet.

Streamlit version of the old Flask dashboard. The reading and Excel logic is unchanged (customs_to_excel.py).
"""
import concurrent.futures as cf
import contextlib
import hashlib
import json
import os
import tempfile
import time

import pandas as pd
import streamlit as st

import customs_to_excel as core
from tools.common import wide

# column number in the sheet -> label shown in the review table (same as the old dashboard)
HEAD = {3: "INV.NO.", 4: "Customer", 5: "Onboard date", 6: "Decl. no.", 7: "Decl. date", 8: "Office", 9: "HTS code",
        10: "Procedure", 13: "Description", 14: "Qty/PC", 16: "Total USD", 18: "Destination", 19: "Rate KHR",
        21: "NW", 22: "GW", 23: "Containers", 24: "Fabric", 27: "Customs receipt", 28: "FWD", 29: "Kind container"}
DATE_COLS = (5, 7)
NUM_COLS = (10, 14, 16, 19, 21, 22)
INT_COLS = (10, 14)


# ---------------------------------------------------------------------------------------------
# Pure helpers (no Streamlit calls, easy to test)
# ---------------------------------------------------------------------------------------------
def _text(v) -> str:
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v)


def rows_to_df(rows: list) -> pd.DataFrame:
    return pd.DataFrame([{label: _text(r.get(c)) for c, label in HEAD.items()} for r in rows],
                        columns=list(HEAD.values()))


def apply_edits(rows: list, edited: pd.DataFrame) -> list:
    """Return copies of `rows` with the values typed in the review table applied (other columns are kept)."""
    out = []
    for i, row in enumerate(rows):
        new = dict(row)
        for c, label in HEAD.items():
            v = _text(edited.iloc[i][label]).strip()
            if v == _text(row.get(c)).strip():
                continue                                   # unchanged: keep the original value and type
            if v == "":
                new.pop(c, None)
            else:
                new[c] = v
        out.append(new)
    return out


def clean_row(row: dict) -> dict:
    """Same rules as the old dashboard: drop empty cells, turn typed numbers back into numbers."""
    out = {}
    for k, v in row.items():
        c = int(k)
        if v is None or v == "":
            continue
        if c in NUM_COLS and isinstance(v, str):
            try:
                n = float(v.replace(",", ""))
                v = int(n) if c in INT_COLS else n
            except ValueError:
                pass
        out[c] = v
    return out


def num(v) -> float:
    try:
        return float(_text(v).replace(",", ""))
    except ValueError:
        return 0.0


@contextlib.contextmanager
def single_thread_ocr():
    """Run each Tesseract on 1 CPU thread. Several Tesseracts at once, each using many threads, fight over the CPU."""
    old = os.environ.get("OMP_THREAD_LIMIT")
    os.environ["OMP_THREAD_LIMIT"] = "1"
    try:
        yield
    finally:
        if old is None:
            os.environ.pop("OMP_THREAD_LIMIT", None)
        else:
            os.environ["OMP_THREAD_LIMIT"] = old


def file_workers() -> int:
    """How many PDFs are read at the same time (each PDF also reads its pages in parallel)."""
    return max(1, min(3, (os.cpu_count() or 2) // 2))


def extract_pdf(name: str, data: bytes) -> dict:
    with tempfile.TemporaryDirectory(prefix="customs_") as d:
        path = os.path.join(d, "input.pdf")
        with open(path, "wb") as fh:
            fh.write(data)
        blk = core.parse_bundle(core.read_pages(path, log=lambda m: None), name)
    blk["file"] = name
    return blk


def build_excel(blocks: list, template_bytes=None) -> bytes:
    with tempfile.TemporaryDirectory(prefix="customs_") as d:
        tpl = None
        if template_bytes:
            tpl = os.path.join(d, "template.xlsx")
            with open(tpl, "wb") as fh:
                fh.write(template_bytes)
        out = os.path.join(d, "out.xlsx")
        core.write_excel([{"rows": [clean_row(r) for r in b["rows"]]} for b in blocks], tpl, out)
        with open(out, "rb") as fh:
            return fh.read()


def tools_status() -> dict:
    import shutil
    poppler, tess = core._find_tools()
    return {"Tesseract (scanned PDFs)": tess or shutil.which("tesseract"),
            "Poppler (scanned PDFs)": poppler or shutil.which("pdftoppm")}


# ---------------------------------------------------------------------------------------------
# Screen
# ---------------------------------------------------------------------------------------------
_fragment = getattr(st, "fragment", None) or (lambda f: f)      # old Streamlit: plain function


def _reset():
    for k in list(st.session_state.keys()):
        if k.startswith("cust_ed_") or k in ("cust_results", "cust_xlsx"):
            st.session_state.pop(k, None)


@_fragment
def _review(results, entries, tpl_name, tpl_bytes):
    """Review table + download. A fragment: editing a cell reruns only this part, not the uploaders and file list."""
    st.markdown("**3. Review and download**")
    done = [(h, results[h]["blk"]) for h, _, _ in entries
            if h in results and "blk" in results[h] and results[h]["blk"]["rows"]]
    tiles = st.container()
    if not done:
        st.info("Rows appear here after extraction. Every cell is editable.")
        return

    blocks, n_rows, usd, nw, gw, warns = [], 0, 0.0, 0.0, 0.0, 0
    for h, blk in done:
        rows = blk["rows"]
        decl = _text(rows[0].get(6))
        st.markdown(f"**{blk['file']}**" + (f"  ·  {decl}" if decl else ""))
        st.caption(f"{len(rows)} row{'s' if len(rows) > 1 else ''}, one blank row follows in Excel")
        if blk.get("warnings"):
            for w in blk["warnings"]:
                st.warning(w)
        else:
            st.success("No warnings. Totals match.")
        edited = st.data_editor(
            rows_to_df(rows), hide_index=True, num_rows="fixed", key=f"cust_ed_{h}", **wide(),
            column_config={HEAD[c]: st.column_config.TextColumn(
                HEAD[c], help="Format YYYY-MM-DD" if c in DATE_COLS else None) for c in HEAD})
        new_rows = apply_edits(rows, edited)
        blocks.append({"rows": new_rows})
        n_rows += len(new_rows)
        warns += len(blk.get("warnings") or [])
        for r in new_rows:
            usd += num(r.get(16)); nw += num(r.get(21)); gw += num(r.get(22))

    with tiles:
        c = st.columns(5)
        c[0].metric("PDFs read", len(done))
        c[1].metric("Invoice rows", n_rows)
        c[2].metric("Total USD", f"{usd:,.2f}")
        c[3].metric("Net / gross kg", f"{nw:,.2f} / {gw:,.2f}")
        c[4].metric("Warnings", warns)

    # the Excel file is rebuilt only when the rows or the template really changed
    key = hashlib.sha1(json.dumps(blocks, sort_keys=True, default=str).encode()
                       + (hashlib.sha1(tpl_bytes).digest() if tpl_bytes else b"")).hexdigest()
    cached = st.session_state.get("cust_xlsx")
    if cached and cached[0] == key:
        xlsx = cached[1]
    else:
        try:
            xlsx = build_excel(blocks, tpl_bytes)
        except Exception as e:
            st.error(f"Could not build the Excel file: {e}")
            return
        st.session_state["cust_xlsx"] = (key, xlsx)
    stem = tpl_name.rsplit(".", 1)[0] if tpl_name else "CDC_Export_Report"
    st.download_button("⬇️ Download Excel", xlsx, file_name=f"{stem}_filled.xlsx", type="primary", key="cust_download",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def render():
    st.subheader("🛃 Customs PDF → Excel")
    st.caption("Upload customs export PDFs, review the rows, download the CDC export sheet. Runs on this computer.")

    left, right = st.columns([1, 1.7], gap="large")
    with left:
        st.markdown("**1. Excel sheet (optional)**")
        tpl_file = st.file_uploader("CDC export .xlsx — new rows go under the last filled row", type="xlsx", key="cust_tpl")
        st.markdown("**2. PDF files**")
        pdfs = st.file_uploader("Drop customs PDFs here (scanned and digital both work)", type="pdf",
                                accept_multiple_files=True, key="cust_pdfs")

        results = st.session_state.setdefault("cust_results", {})
        hashes = st.session_state.setdefault("cust_hash", {})   # each upload is hashed once, not on every click
        entries = []                                            # (hash, name, uploaded file) in upload order
        for f in pdfs or []:
            fid = getattr(f, "file_id", None) or (f.name, f.size)
            if fid not in hashes:
                hashes[fid] = hashlib.sha1(f.getvalue()).hexdigest()
            entries.append((hashes[fid], f.name, f))
        current = {h for h, _, _ in entries}
        for h in list(results):                                 # a removed upload also removes its result
            if h not in current:
                results.pop(h)
        pending, seen = [], set()
        for e in entries:                                       # identical files are read only once
            if e[0] not in seen and (e[0] not in results or "error" in results[e[0]]):
                pending.append(e)
            seen.add(e[0])

        b1, b2 = st.columns(2)
        run = b1.button(f"Extract data ({len(pending)})" if pending else "Extract data", type="primary",
                        disabled=not pending, key="cust_run", **wide())
        if b2.button("Clear all", disabled=not entries and not results, key="cust_clear", **wide()):
            _reset()
            st.rerun()

        if run:
            total, finished, t0 = len(pending), 0, time.time()
            bar = st.progress(0.0, text=f"Reading {total} PDF(s), {file_workers()} at a time — scanned PDFs take longer")
            with single_thread_ocr(), cf.ThreadPoolExecutor(max_workers=file_workers()) as pool:
                futs = {pool.submit(extract_pdf, name, f.getvalue()): (h, name) for h, name, f in pending}
                for fut in cf.as_completed(futs):
                    h, name = futs[fut]
                    try:
                        results[h] = {"blk": fut.result()}
                    except Exception as e:                      # report any reading problem next to the file
                        results[h] = {"error": f"Could not read this PDF: {e}"}
                    st.session_state.pop(f"cust_ed_{h}", None)
                    finished += 1
                    bar.progress(finished / total, text=f"{finished}/{total} read · last: {name} · {time.time() - t0:.0f}s")
            bar.empty()
            st.session_state.pop("cust_xlsx", None)

        for h, name, _ in entries:                              # status line per file
            r = results.get(h)
            if r is None:
                st.markdown(f"⏳ `{name}` — ready")
            elif "error" in r:
                st.markdown(f"❌ `{name}` — {r['error'][:160]}")
            elif not r["blk"]["rows"]:
                st.markdown(f"⚠️ `{name}` — no invoices found")
            else:
                n = len(r["blk"]["rows"])
                st.markdown(f"✅ `{name}` — {n} row{'s' if n > 1 else ''}")

        with st.expander("OCR tools status"):
            for label, path in tools_status().items():
                st.write(("✅ " if path else "➖ not found — ") + label + (f": `{path}`" if path else ""))
            st.caption("Only scanned PDFs need Tesseract and Poppler. Digital PDFs work without them.")

    with right:
        _review(results, entries, tpl_file.name if tpl_file else None, tpl_file.getvalue() if tpl_file else None)
