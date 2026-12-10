"""Streamlit tab: Checklist Invoice Swap."""
import io
import re
import zipfile

import streamlit as st

from tools import checklist_swap as cs

K = "chk_swap_"


def render():
    st.subheader("📋 Checklist Invoice Swap")
    st.caption("Upload one adidas import-customs checklist PDF and a list of invoice numbers. "
               "You get one copy per number, named by the number, with the "
               "'Vendor commercial Invoice No.' changed.")

    up = st.file_uploader("Template checklist PDF", type=["pdf"], key=K + "pdf")
    c1, c2 = st.columns(2)
    with c2:
        shot = st.file_uploader("📸 Screenshot of the numbers (click here, then Ctrl+V to paste)",
                                type=["png", "jpg", "jpeg"], accept_multiple_files=True,
                                key=K + "img")
        nfile = st.file_uploader("...or upload a .txt list", type=["txt"], key=K + "txt")
        done = st.session_state.setdefault(K + "done", set())
        for im in shot or []:
            sig = (im.name, im.size)
            if sig in done:
                continue
            done.add(sig)
            try:
                found = cs.numbers_from_image(im.getvalue())
            except Exception as e:
                st.error(f"{im.name}: {e}")
                continue
            if found:
                cur = st.session_state.get(K + "nums", "").strip()
                st.session_state[K + "nums"] = (cur + "\n" if cur else "") + "\n".join(found)
                st.rerun()
            else:
                st.warning(f"{im.name}: no invoice numbers found.")
    with c1:
        txt = st.text_area("Invoice numbers (one per line, or separated by comma/space)",
                           height=220, key=K + "nums", placeholder="C266466\nC266849\nC266985-1")
        st.caption("Numbers read from a screenshot are added here - check them before creating.")

    old = ""
    if up is not None:
        data = up.getvalue()
        try:
            old = cs.detect_old_number(data)
            st.info(f"Invoice number found in template: **{old}**")
        except Exception as e:
            st.warning(f"{e}  Type it below.")
        old = st.text_input("Number to replace", value=old, key=K + "old")

    raw = txt + ("\n" + nfile.getvalue().decode("utf-8", "ignore") if nfile else "")
    nums = list(dict.fromkeys(x.upper() for x in re.split(r"[\s,;]+", raw) if x))   # upper-case, unique, keep order
    if nums:
        st.write(f"**{len(nums)}** invoice number(s) to create.")

    if st.button("Create PDFs", type="primary", disabled=not (up and old and nums), key=K + "go"):
        results, errors = {}, []
        for n in nums:
            if any(ch in n for ch in cs.BAD_CHARS):
                errors.append(f"{n}: characters not allowed in a file name")
                continue
            try:
                results[n] = cs.make_copy(data, old, n)
            except Exception as e:
                errors.append(f"{n}: {e}")
        st.session_state[K + "res"] = results
        st.session_state[K + "err"] = errors

    results = st.session_state.get(K + "res")
    if results:
        for e in st.session_state.get(K + "err", []):
            st.error(e)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for n, b in results.items():
                z.writestr(f"{n}.pdf", b)
        st.success(f"{len(results)} PDF(s) created.")
        st.download_button("⬇️ Download all (ZIP)", buf.getvalue(), "checklists.zip",
                           "application/zip", key=K + "zip")
        with st.expander("Download one by one"):
            for n, b in results.items():
                st.download_button(f"{n}.pdf", b, f"{n}.pdf", "application/pdf", key=K + "dl_" + n)
