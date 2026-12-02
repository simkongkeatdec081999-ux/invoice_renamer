"""Tab 5 - myDSV FCR Bot (ported from the standalone myDSV app.py).

Upload an Excel list (FCR # + INVOICE) -> the bot logs in to myDSV once, then for every row
searches the FCR, opens Documents, downloads the merged PDF and renames it with the INVOICE no.

The Playwright bot runs as a separate process (tools/dsv_bot/rpa_login.py) and talks to this
tab through JSON lines on stdout, exactly like the standalone app did.
"""
import io
import json
import os
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

try:                                    # optional: pre-fill credentials from .env
    from dotenv import load_dotenv
except ImportError:                     # python-dotenv not installed -> just skip
    load_dotenv = None

# All DSV files live in tools/dsv_bot so they never mix with the other tools.
BASE = Path(__file__).resolve().parent / "dsv_bot"
BOT = BASE / "rpa_login.py"
SHOTS = BASE / "screenshots"
STATE = BASE / "session_state.json"
JOBS_FILE = BASE / "jobs.json"
ENV_FILE = BASE / ".env"

K = "dsv_"                              # prefix for every widget key (no clashes with other tabs)


def _find_col(cols, *keys):
    for c in cols:
        if any(k in str(c).lower() for k in keys):
            return c
    return None


def _settings():
    """Bot settings (kept inside the tab so the sidebar stays free for other tools)."""
    with st.expander("⚙️ Bot settings", expanded=False):
        c1, c2 = st.columns(2)
        headless = c1.toggle("Headless (hide browser)", value=False, key=K + "headless",
                             help="Turn off to watch the bot, or to complete MFA manually.")
        reuse = c2.toggle("Remember session", value=False, key=K + "reuse",
                          help="Saves cookies locally to skip login next time.")
        timeout = c1.slider("Step timeout (s)", 10, 90, 30, key=K + "timeout")
        mfa_wait = c2.slider("Extra wait for MFA (s)", 0, 180, 0, key=K + "mfa",
                             help="Needs headless OFF so you can approve the prompt.")
        slow_mo = c1.slider("Slow motion (ms)", 0, 1000, 200, step=50, key=K + "slowmo")
        keep_open = c2.slider("Keep browser open after (s)", 0, 60, 5, key=K + "keep")
        retries = c1.number_input("Retries for a failed shipment", 0, 5, 1, key=K + "retries",
                                  help="Extra attempts when a shipment fails with an error.")
        if reuse and STATE.exists() and c2.button("Forget saved session", key=K + "forget"):
            STATE.unlink()
            st.success("Session cleared.")
    return dict(headless=headless, reuse=reuse, timeout=timeout, mfa_wait=mfa_wait,
                slow_mo=slow_mo, keep_open=keep_open, retries=int(retries))


def _upload():
    """Excel upload -> editable table. Returns (uploaded_file, jobs_df | None)."""
    st.subheader("1 · Upload Excel")
    uploaded = st.file_uploader("Excel with columns **FCR #** and **INVOICE** (Shipper Name optional)",
                                type=["xlsx", "xls"], key=K + "excel")
    jobs_df = None
    if uploaded is not None:
        try:
            raw = pd.read_excel(uploaded, dtype=str).fillna("")
            raw.columns = [str(c).strip() for c in raw.columns]
            fcr_col = _find_col(raw.columns, "fcr")
            inv_col = _find_col(raw.columns, "invoice", "inv")
            shipper_col = _find_col(raw.columns, "shipper")
            if not fcr_col or not inv_col:
                st.error(f"Could not find the FCR / INVOICE columns. Found: {list(raw.columns)}")
            else:
                df = pd.DataFrame({
                    "Run": True,
                    "Shipper": raw[shipper_col].str.strip() if shipper_col else "",
                    "FCR #": raw[fcr_col].str.strip(),
                    "INVOICE": raw[inv_col].str.strip(),
                })
                df.index = raw.index + 2                      # Excel row numbers
                df = df[df["FCR #"] != ""]
                if df.empty:
                    st.warning("No rows with an FCR # found in the file.")
                else:
                    st.caption(f"{len(df)} shipment(s) found. Untick **Run** to skip a row, "
                               "or edit values before running.")
                    jobs_df = st.data_editor(
                        df, key=f"{K}editor_{uploaded.name}_{uploaded.size}", hide_index=False,
                        use_container_width=True,
                        column_config={"Run": st.column_config.CheckboxColumn("Run", default=True)},
                    )
        except Exception as e:
            st.error(f"Could not read the Excel file: {e}")
    return uploaded, jobs_df


def _render_last():
    last = st.session_state.get(K + "last_run")
    if not last:
        return
    st.divider()
    st.subheader("Results")
    (st.success if last["ok"] else st.error)(last["message"])

    if last["jobs"]:
        res_df = pd.DataFrame(last["jobs"])
        res_df["File"] = res_df["file"].apply(lambda p: Path(p).name if p else "")
        show = res_df[["row", "fcr", "invoice", "status", "message", "File"]].rename(
            columns={"row": "Excel row", "fcr": "FCR #", "invoice": "INVOICE",
                     "status": "Status", "message": "Message"})
        st.dataframe(show, hide_index=True, use_container_width=True)

        d1, d2, _ = st.columns([1, 1, 2])
        buf = io.BytesIO()
        show.to_excel(buf, index=False, sheet_name="Results")
        d1.download_button("⬇ Results (.xlsx)", buf.getvalue(), file_name="DSV_results.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key=K + "dl_results")
        files = [Path(j["file"]) for j in last["jobs"] if j["file"] and Path(j["file"]).exists()]
        if files:
            zbuf = io.BytesIO()
            with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
                for f in files:
                    z.write(f, f.name)
            d2.download_button(f"⬇ All PDFs (.zip, {len(files)})", zbuf.getvalue(),
                               file_name="DSV_pdfs.zip", mime="application/zip", key=K + "dl_zip")
            with st.expander("Individual PDFs"):
                for i, f in enumerate(files):
                    st.download_button(f"⬇ {f.name}", f.read_bytes(), file_name=f.name,
                                       mime="application/pdf", key=f"{K}dl_pdf_{i}")
        if last.get("folder"):
            st.caption(f"Saved on this computer in: `{last['folder']}`")

    with st.expander("Log"):
        st.code("\n".join(last["log"][-200:]))

    if last["shots"]:
        st.subheader("Screenshots")
        for fcr, items in last["shots"].items():
            with st.expander(f"{fcr}  ({len(items)})"):
                cols = st.columns(3)
                for i, s in enumerate(items):
                    if Path(s["path"]).exists():
                        cols[i % 3].image(s["path"], caption=s["name"])


def _run_bot(cfg, jobs, user, pwd, doc_type):
    """Start rpa_login.py, stream its JSON-line events into the UI, keep the results."""
    run_id = time.strftime("%Y%m%d_%H%M%S")
    dl_folder = BASE / "downloads" / run_id
    SHOTS.mkdir(parents=True, exist_ok=True)
    JOBS_FILE.write_text(json.dumps(jobs, ensure_ascii=False), encoding="utf-8")

    cmd = [sys.executable, str(BOT),
           "--timeout", str(cfg["timeout"]), "--mfa-wait", str(cfg["mfa_wait"]),
           "--slow-mo", str(cfg["slow_mo"]), "--keep-open", str(cfg["keep_open"]),
           "--retries", str(cfg["retries"]),
           "--out", str(SHOTS / run_id), "--downloads", str(dl_folder)]
    if jobs:
        cmd += ["--jobs", str(JOBS_FILE)]
    if cfg["headless"]:
        cmd.append("--headless")
    if cfg["reuse"]:
        cmd += ["--state", str(STATE)]
    env = {**os.environ, "DSV_USER": user, "DSV_PASS": pwd,
           "DSV_DOC_TYPE": doc_type.strip(), "PYTHONUNBUFFERED": "1"}

    status = st.status("Running bot…", expanded=True)
    progress = status.progress(0.0)
    table_box = status.empty()
    log_box = status.empty()

    # keyed by Excel row, so two rows with the same FCR no longer overwrite each other
    rows = {j["row"]: {"Excel row": j["row"], "FCR #": j["fcr"], "INVOICE": j["invoice"],
                       "Status": "Pending", "Message": ""} for j in jobs}
    lines, shots, result, results, current = [], {}, None, [], None

    def draw():
        if rows:
            table_box.dataframe(pd.DataFrame(list(rows.values())), hide_index=True,
                                use_container_width=True)

    draw()
    proc = subprocess.Popen(cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            text=True, bufsize=1, cwd=str(BASE))
    for raw_line in proc.stdout:
        raw_line = raw_line.strip()
        if not raw_line:
            continue
        try:
            ev = json.loads(raw_line)
        except json.JSONDecodeError:
            lines.append(raw_line)                       # stray stderr / traceback
            log_box.code("\n".join(lines[-12:]))
            continue
        t = ev.get("type")
        if t == "log":
            lines.append(f"[{ev['ts']}] {ev['msg']}")
            log_box.code("\n".join(lines[-12:]))
        elif t == "job_start":
            current = ev["fcr"]
            if ev.get("row") in rows:
                rows[ev["row"]]["Status"] = "Running…"
            progress.progress((ev["n"] - 1) / max(ev["total"], 1))
            draw()
        elif t == "job":
            results.append(ev)
            if ev.get("row") in rows:
                rows[ev["row"]]["Status"] = ("✅ " if ev["ok"] else "❌ ") + ev["status"]
                rows[ev["row"]]["Message"] = ev["message"]
            progress.progress(len(results) / max(len(jobs), 1))
            draw()
        elif t == "screenshot":
            shots.setdefault(current or "login", []).append(ev)
        elif t == "result":
            result = ev
    proc.wait()

    ok = bool(result and result["ok"])
    msg = result["message"] if result else "Bot crashed. See the log below."
    status.update(label="Finished ✅" if ok else "Finished with problems ❌",
                  state="complete" if ok else "error", expanded=False)
    if not result:
        st.info("The bot stopped before finishing - open **Log** below for the reason. "
                "On a first run the bot installs Chromium by itself (about 1-2 minutes).")
    st.session_state[K + "last_run"] = {"ok": ok, "message": msg, "jobs": results,
                                        "shots": shots, "log": lines,
                                        "folder": str(dl_folder) if jobs else ""}


def render():
    if load_dotenv:
        load_dotenv(ENV_FILE)                            # DSV_USER / DSV_PASS ... if .env exists
    st.subheader("🚚 myDSV FCR Bot")
    st.caption("Upload your Excel list → the bot logs in once, then for every row searches the "
               "FCR #, opens Documents, downloads the merged PDF and renames it with the "
               "INVOICE number.")
    if not BOT.exists():
        st.error(f"Bot file not found: `{BOT}`")
        return
    if ENV_FILE.exists() and os.getenv("DSV_USER"):
        st.info("Credentials pre-filled from `tools/dsv_bot/.env` (testing mode).")

    if sys.platform.startswith("linux") and not (os.environ.get("DISPLAY")
                                                  or os.environ.get("WAYLAND_DISPLAY")):
        st.caption("☁️ Running on a server without a screen - the browser runs headless "
                   "automatically (MFA / manual steps are not possible here).")
    cfg = _settings()
    uploaded, jobs_df = _upload()

    st.subheader("2 · Run")
    with st.form(K + "login"):
        c1, c2 = st.columns(2)
        user = c1.text_input("myDSV username / email", value=os.getenv("DSV_USER", ""),
                             key=K + "user")
        pwd = c2.text_input("Password", type="password", value=os.getenv("DSV_PASS", ""),
                            key=K + "pass")
        doc_type = st.text_input("Document TYPE to download",
                                 value=os.getenv("DSV_DOC_TYPE", "FCC"), key=K + "doctype",
                                 help="Ticks the attachment whose TYPE ends with this (e.g. FCC "
                                      "or FCR), then Download into one PDF → Merge. "
                                      "Leave empty to skip.")
        with st.expander("Single shipment (only used when no Excel is uploaded)"):
            s1, s2 = st.columns(2)
            fcr_single = s1.text_input("FCR / Shipment number", value=os.getenv("DSV_FCR", ""),
                                       placeholder="e.g. SEDC2126290", key=K + "fcr1")
            inv_single = s2.text_input("Invoice number", value=os.getenv("DSV_INV", ""),
                                       placeholder="e.g. C262020", key=K + "inv1")
        run = st.form_submit_button("▶ Run bot", type="primary", use_container_width=True)

    if run:
        if not user or not pwd:
            st.error("Enter both username and password.")
        else:
            # job list: ticked Excel rows, or the single shipment
            jobs = []
            if jobs_df is not None:
                for idx, r in jobs_df.iterrows():
                    if bool(r["Run"]) and str(r["FCR #"]).strip():
                        jobs.append({"row": int(idx), "shipper": str(r["Shipper"]),
                                     "fcr": str(r["FCR #"]).strip(),
                                     "invoice": str(r["INVOICE"]).strip()})
            elif fcr_single.strip():
                jobs.append({"row": 1, "shipper": "", "fcr": fcr_single.strip(),
                             "invoice": inv_single.strip()})
            if uploaded is not None and jobs_df is not None and not jobs:
                st.warning("No rows are ticked to run.")
            else:
                _run_bot(cfg, jobs, user, pwd, doc_type)

    _render_last()
