"""Tax Invoice Keyer - Streamlit UI (KN + DSV + Maersk + PDF duplex combine + Screenshot to PDF).  Run:  streamlit run app.py"""
import copy
import io
import re
import tempfile
from collections import Counter
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

import kn_tax_invoice_keyer as kn
import dsv_engine as dsv
import maersk_engine as mk
from pdf_duplex import render_pdf_duplex

MISSING = "⚠ missing"
# translucent tint: readable in both light and dark themes (text colour is left to the theme)
WARN_BG = "background-color: rgba(255, 170, 0, 0.30); font-weight: 600"
NOTE_BG = "background-color: rgba(120, 160, 255, 0.22)"

TOOL_KN = "KN - Tax Invoice"
TOOL_DSV = "DSV - VAT (KH) + Disbursement (RE)"
TOOL_MAERSK = "Maersk - Tax Invoice + Disbursement Note"
TOOL_PDF = "PDF Combine - Double-Sided Print"
TOOL_SHOT = "Screenshot to PDF"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Tax Invoice Keyer", page_icon="🧾", layout="wide")


def set_background(path="background.jpg"):
    """Photo background (blurred + darkened) with glass panels, sidebar, cards and buttons styled to match."""
    import base64
    p = Path(__file__).parent / path
    b64 = base64.b64encode(p.read_bytes()).decode() if p.exists() else ""
    img = f'url("data:image/jpeg;base64,{b64}")' if b64 else "none"
    css = """
<style>
:root { --accent: #2FB67C; --glass: rgba(14, 24, 19, 0.72); --glass-line: rgba(255, 255, 255, 0.14); }

/* background photo: blurred + darkened + green tint, fixed behind everything */
.stApp { background: transparent !important; isolation: isolate; }
.stApp::before {
    content: ""; position: fixed; inset: -20px; z-index: -1;
    background-image: linear-gradient(180deg, rgba(8, 20, 14, .55), rgba(8, 20, 14, .80)), __IMG__;
    background-size: cover; background-position: center;
    filter: blur(5px) saturate(1.1); transform: scale(1.03);
}
[data-testid="stHeader"] { background: transparent !important; }

/* falling snow: drifts over the page and never blocks clicks */
.stApp::after {
    content: ""; position: fixed; inset: 0; z-index: 999999; pointer-events: none;
    background-image: radial-gradient(2px 2px at 35% 80%, rgba(255,255,255,0.95) 60%, transparent 100%), radial-gradient(2px 2px at 74% 21%, rgba(255,255,255,0.95) 60%, transparent 100%), radial-gradient(2px 2px at 52% 82%, rgba(255,255,255,0.95) 60%, transparent 100%), radial-gradient(2px 2px at 65% 85%, rgba(255,255,255,0.95) 60%, transparent 100%), radial-gradient(2px 2px at 79% 13%, rgba(255,255,255,0.95) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 82% 6%, rgba(255,255,255,0.75) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 65% 38%, rgba(255,255,255,0.75) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 75% 34%, rgba(255,255,255,0.75) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 29% 65%, rgba(255,255,255,0.75) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 74% 75%, rgba(255,255,255,0.75) 60%, transparent 100%), radial-gradient(1px 1px at 65% 55%, rgba(255,255,255,0.55) 60%, transparent 100%), radial-gradient(1px 1px at 86% 24%, rgba(255,255,255,0.55) 60%, transparent 100%), radial-gradient(1px 1px at 34% 86%, rgba(255,255,255,0.55) 60%, transparent 100%), radial-gradient(1px 1px at 24% 71%, rgba(255,255,255,0.55) 60%, transparent 100%), radial-gradient(1px 1px at 54% 6%, rgba(255,255,255,0.55) 60%, transparent 100%);
    background-size: 420px 420px, 420px 420px, 420px 420px, 420px 420px, 420px 420px, 300px 300px, 300px 300px, 300px 300px, 300px 300px, 300px 300px, 200px 200px, 200px 200px, 200px 200px, 200px 200px, 200px 200px;
    animation: snow 24s linear infinite;
}
@keyframes snow {
    0% { background-position: 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px, 0px 0px; }
    25% { background-position: 22px 525px, -11px 525px, 22px 525px, -11px 525px, 22px 525px, -11px 375px, 22px 375px, -11px 375px, 22px 375px, -11px 375px, 22px 200px, -11px 200px, 22px 200px, -11px 200px, 22px 200px; }
    50% { background-position: 0px 1050px, 0px 1050px, 0px 1050px, 0px 1050px, 0px 1050px, 0px 750px, 0px 750px, 0px 750px, 0px 750px, 0px 750px, 0px 400px, 0px 400px, 0px 400px, 0px 400px, 0px 400px; }
    75% { background-position: -22px 1575px, 11px 1575px, -22px 1575px, 11px 1575px, -22px 1575px, 11px 1125px, -22px 1125px, 11px 1125px, -22px 1125px, 11px 1125px, -22px 600px, 11px 600px, -22px 600px, 11px 600px, -22px 600px; }
    100% { background-position: 0px 2100px, 0px 2100px, 0px 2100px, 0px 2100px, 0px 2100px, 0px 1500px, 0px 1500px, 0px 1500px, 0px 1500px, 0px 1500px, 0px 800px, 0px 800px, 0px 800px, 0px 800px, 0px 800px; }
}
@media (prefers-reduced-motion: reduce) { .stApp::after { animation: none; } }

/* main panel = frosted glass */
[data-testid="stMain"] .block-container {
    background: var(--glass); border: 1px solid var(--glass-line); border-radius: 18px;
    padding: 2rem 2.6rem 2.4rem; margin-top: 1rem; margin-bottom: 2rem;
    backdrop-filter: blur(16px); -webkit-backdrop-filter: blur(16px);
    box-shadow: 0 10px 40px rgba(0, 0, 0, .35);
}

/* sidebar */
[data-testid="stSidebar"] { backdrop-filter: blur(16px); -webkit-backdrop-filter: blur(16px);
    border-right: 1px solid var(--glass-line); }
[data-testid="stSidebar"] > div:first-child { background: rgba(10, 18, 14, 0.78) !important; }

/* headings */
[data-testid="stMain"] h1 { letter-spacing: .2px; padding-bottom: .3rem;
    border-bottom: 2px solid var(--accent); display: inline-block; }

/* metric cards */
[data-testid="stMetric"] { background: rgba(255, 255, 255, .06); border: 1px solid var(--glass-line);
    border-left: 4px solid var(--accent); border-radius: 12px; padding: .8rem 1rem; }

/* buttons */
[data-testid="stBaseButton-primary"], button[kind="primary"] {
    background: linear-gradient(135deg, #2FB67C, #1E8C5F) !important; border: none !important;
    border-radius: 10px !important; font-weight: 600; box-shadow: 0 4px 14px rgba(47, 182, 124, .35); }
[data-testid="stBaseButton-primary"]:hover, button[kind="primary"]:hover { filter: brightness(1.1); }
[data-testid="stBaseButton-secondary"], button[kind="secondary"] { border-radius: 10px !important; }

/* uploader, expanders, tables, inputs */
[data-testid="stFileUploaderDropzone"] { background: rgba(255, 255, 255, .05);
    border: 1.5px dashed rgba(47, 182, 124, .6); border-radius: 12px; }
[data-testid="stExpander"] { background: rgba(255, 255, 255, .04); border: 1px solid var(--glass-line);
    border-radius: 12px; }
[data-testid="stDataFrame"], [data-testid="stDataEditor"] { border: 1px solid var(--glass-line);
    border-radius: 12px; overflow: hidden; }
[data-testid="stAlert"] { border-radius: 12px; }
/* snow cap on the panel and upload boxes */
[data-testid="stMain"] .block-container, [data-testid="stFileUploaderDropzone"] { position: relative; }
[data-testid="stMain"] .block-container::before, [data-testid="stFileUploaderDropzone"]::before {
    content: ""; position: absolute; left: 8px; right: 8px; top: -9px; height: 16px; pointer-events: none;
    background: url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20600%2016%27%20preserveAspectRatio%3D%27none%27%20fill%3D%27%23e9e9e6%27%3E%3Cpath%20d%3D%27M0%2016C0%209%206%207%2016%207C50%208%2070%204%20110%206S180%209%20230%205S330%208%20380%205S470%209%20520%206S590%205%20600%2016C560%2011%20520%2013%20470%2012S390%2014%20330%2012S240%2014%20180%2012S60%2013%200%2016Z%27/%3E%3C/svg%3E") 0 0 / 100% 100% no-repeat;
}
[data-testid="stMain"] .block-container::after {
    content: ""; position: absolute; left: 53%; top: -22px; width: 26px; height: 22px; pointer-events: none;
    background: url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20preserveAspectRatio%3D%27none%27%20fill%3D%27%23e9e9e6%27%3E%3Cpath%20d%3D%27M0%2024C4%2022%204%204%2012%204S20%2022%2024%2024Z%27/%3E%3C/svg%3E") 0 0 / 100% 100% no-repeat;
}
[data-testid="stMain"] .block-container { margin-top: 2.5rem; }
/* snow slowly piles up on the boxes */
[data-testid="stMain"] .block-container::before, [data-testid="stMain"] .block-container::after,
[data-testid="stFileUploaderDropzone"]::before { transform-origin: bottom; animation: pile 15s ease-out both; }
@keyframes pile { from { transform: scaleY(0); } to { transform: scaleY(1); } }
@media (prefers-reduced-motion: reduce) {
    [data-testid="stMain"] .block-container::before, [data-testid="stMain"] .block-container::after,
    [data-testid="stFileUploaderDropzone"]::before { animation: none; }
}
/* hover motion */
[data-testid="stMain"] .block-container, [data-testid="stFileUploaderDropzone"], [data-testid="stMetric"],
[data-testid="stSidebar"] label, button { transition: transform .25s ease, box-shadow .25s ease, border-color .25s ease, background-color .25s ease, filter .25s ease; }
[data-testid="stMain"] .block-container:hover { border-color: rgba(47, 182, 124, .45); box-shadow: 0 14px 48px rgba(0, 0, 0, .45); }
[data-testid="stFileUploaderDropzone"]:hover { transform: translateY(-3px); border-color: #2FB67C; box-shadow: 0 8px 24px rgba(47, 182, 124, .25); }
[data-testid="stMetric"]:hover { transform: translateY(-3px); }
[data-testid="stSidebar"] label:hover { transform: translateX(5px); }
button:not(:disabled):hover { transform: translateY(-2px); }
/* background: zooms and sharpens when the pointer is on the open photo */
.stApp::before { transition: transform 1.2s ease, filter 1.2s ease; }
.stApp:hover:not(:has([data-testid="stMain"] .block-container:hover, [data-testid="stSidebar"]:hover))::before {
    transform: scale(1.08); filter: blur(2px) saturate(1.2);
}
@media (prefers-reduced-motion: reduce) {
    .stApp::before, [data-testid="stMain"] *, [data-testid="stSidebar"] * { transition: none !important; }
}
/* hover makes snow move */
[data-testid="stFileUploaderDropzone"]::after {
    content: ""; position: absolute; inset: 0; pointer-events: none; border-radius: inherit;
    background-image: radial-gradient(2px 2px at 87% 40%, rgba(255,255,255,.9) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 53% 91%, rgba(255,255,255,.9) 60%, transparent 100%), radial-gradient(2.5px 2.5px at 75% 11%, rgba(255,255,255,.9) 60%, transparent 100%), radial-gradient(1.5px 1.5px at 67% 39%, rgba(255,255,255,.9) 60%, transparent 100%), radial-gradient(2px 2px at 91% 14%, rgba(255,255,255,.9) 60%, transparent 100%), radial-gradient(1px 1px at 28% 22%, rgba(255,255,255,.9) 60%, transparent 100%); background-size: 110px 110px; opacity: 0; transition: opacity .3s ease;
}
[data-testid="stFileUploaderDropzone"]:hover::after { opacity: 1; animation: flurry 1.6s linear infinite; }
@keyframes flurry { from { background-position: 0 0; } to { background-position: 0 110px; } }
[data-testid="stMain"] .block-container:hover::after { animation: wobble .8s ease-in-out; }
@keyframes wobble { 0%, 100% { transform: rotate(0); } 30% { transform: rotate(-9deg); } 65% { transform: rotate(7deg); } }
@media (prefers-reduced-motion: reduce) {
    [data-testid="stFileUploaderDropzone"]:hover::after { animation: none; opacity: 0; }
    [data-testid="stMain"] .block-container:hover::after { animation: none; }
}
/* northern lights: above the photo, behind the content */
[data-testid="stAppViewContainer"]::before {
    content: ""; position: fixed; inset: -20%; z-index: -1; pointer-events: none;
    background:
        radial-gradient(40% 22% at 30% 28%, rgba(47,182,124,.45), transparent 70%),
        radial-gradient(35% 20% at 70% 22%, rgba(90,170,255,.30), transparent 70%);
    mix-blend-mode: screen;
    animation: aurora 18s ease-in-out infinite alternate;
}
@keyframes aurora {
    from { transform: translate(-6%, -2%) skewX(-8deg); }
    to   { transform: translate(6%, 3%) skewX(8deg); }
}
/* shine across primary buttons on hover */
[data-testid="stBaseButton-primary"] { position: relative; overflow: hidden; }
[data-testid="stBaseButton-primary"]::after {
    content: ""; position: absolute; top: 0; bottom: 0; left: -60%; width: 40%;
    background: linear-gradient(90deg, transparent, rgba(255,255,255,.45), transparent);
    transform: skewX(-20deg); pointer-events: none;
}
[data-testid="stBaseButton-primary"]:not(:disabled):hover::after { left: 130%; transition: left .6s ease; }
@media (prefers-reduced-motion: reduce) {
    [data-testid="stAppViewContainer"]::before { animation: none; }
    [data-testid="stBaseButton-primary"]::after { display: none; }
}
</style>""".replace("__IMG__", img)
    st.markdown(css, unsafe_allow_html=True)


set_background()


def tint(col):
    return [WARN_BG if v == MISSING else "" for v in col]


def tint_status(col):
    return [WARN_BG if str(v).startswith("⚠") else NOTE_BG if str(v).startswith("ℹ") else "" for v in col]


# ============================================================================= KN (unchanged logic)
def render_kn():
    st.title("🧾 KN Tax Invoice Keyer")
    st.caption("Upload KN invoice PDFs - ocean (Tax Invoice + Sales Invoice + FCR) or air (Tax Invoice + Sales Invoice) - "
               "and the tracker workbook. The app keys one row per invoice into new sheets and gives you the updated Excel.")

    c1, c2 = st.columns(2)
    with c1:
        pdfs = st.file_uploader("1. KN invoice PDFs", type="pdf", accept_multiple_files=True, key="kn_pdfs")
    with c2:
        xlsx = st.file_uploader("2. Tracker workbook (TAX_INV_KN_-_2026.xlsx)", type="xlsx", key="kn_xlsx")

    if st.button("▶ Run", type="primary", disabled=not (pdfs and xlsx), key="kn_run"):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            paths = []
            for f in pdfs:
                p = tmp / f.name
                p.write_bytes(f.getvalue())
                paths.append(p)
            src = tmp / "in.xlsx"
            src.write_bytes(xlsx.getvalue())
            with st.spinner("Reading PDFs..."):
                try:
                    recs, skipped = kn.parse_all(paths, src)
                except Exception as e:
                    st.error(f"Failed: {e}")
                    return
        # new run -> forget manual fixes from the previous one
        for k in [k for k in st.session_state if str(k).startswith("fix_kn_")]:
            del st.session_state[k]
        st.session_state["result_kn"] = dict(recs=recs, skipped=skipped, xlsx=xlsx.getvalue())

    res = st.session_state.get("result_kn")
    if not res:
        return
    recs, skipped = res["recs"], res["skipped"]
    if skipped:
        st.warning("Already in workbook / duplicate upload, skipped: " + ", ".join(r["pti"] or r["file"] for r in skipped))
    if not recs:
        if not skipped:
            st.error("No invoices found in the uploaded PDFs.")
        return

    # ---- manual fixes for missing INV NO# (typed values override what the PDF gave) ----
    need = [r for r in recs if not r["inv"]]
    if need:
        with st.expander(f"✏️ Fix missing info ({len(need)} invoice(s) without INV NO#)", expanded=True):
            st.caption("The INV NO# comes from the FCR page. If the FCR was not in the PDF, type it here "
                       "(several: separate with ' / '). Leave blank to key the row without it.")
            for r in need:
                st.text_input(f"{r['pti']}  ·  {r['mode']}  ·  {r['dest'] or '?'}  ·  {r['file']}",
                              key=f"fix_kn_{r['pti'] or r['file']}", placeholder="e.g. C266349")
    for r in recs:
        typed = (st.session_state.get(f"fix_kn_{r['pti'] or r['file']}") or "").strip()
        if typed:
            r["inv"] = typed

    # ---- table ----
    rows = []
    for r in recs:
        miss = kn.missing_fields(r)
        note = any(not f.startswith("no INV NO#") for f in r["flags"])
        status = ("⚠ Missing: " + ", ".join(miss)) if miss else ("ℹ Check note" if note else "✅ OK")
        rows.append({
            "Status": status, "Issue": f"{r['issue']:%d %b %Y}" if r["issue"] else MISSING, "Mode": r["mode"],
            "TAX INV NO#": r["pti"] or MISSING, "Amount (USD)": r["amount"],
            "INV NO#": r["inv"] or MISSING, "FCR": "✓" if r["fcr"] else "", "Clearance": "✓" if r["clearance"] else "",
            "Destination": r["dest"] or MISSING, "ETD": f"{r['etd']:%d %b %Y}" if r["etd"] else MISSING,
            "Due": f"{r['due']:%d %b %Y}" if r["due"] else "", "File": r["file"]})
    df = pd.DataFrame(rows)

    n_miss = int(df["Status"].str.startswith("⚠").sum())
    n_note = int(df["Status"].str.startswith("ℹ").sum())
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Invoices keyed", len(df))
    m2.metric("Total (USD)", f"{df['Amount (USD)'].fillna(0).sum():,.2f}")
    m3.metric("Missing info", n_miss)
    m4.metric("Check notes", n_note)

    sty = df.style.format({"Amount (USD)": "{:,.2f}"}, na_rep=MISSING)
    sty = sty.apply(tint, subset=["Issue", "TAX INV NO#", "INV NO#", "Destination", "ETD"])
    sty = sty.apply(tint_status, subset=["Status"])
    st.dataframe(sty, use_container_width=True, hide_index=True,
                 column_config={"Status": st.column_config.TextColumn(width="medium"),
                                "File": st.column_config.TextColumn(width="large")})

    notes = [(r["pti"], f) for r in recs for f in r["flags"] if not f.startswith("no INV NO#")]
    if notes:
        with st.expander(f"ℹ Check notes ({len(notes)})"):
            for pti, f in notes:
                st.markdown(f"- **{pti}** - {f}")
    if need and any(not r["inv"] for r in recs):
        st.info("Rows with a ⚠ cell still get keyed; the cell is left empty in Excel for you to complete.")

    # ---- build workbook with the fixes applied ----
    with tempfile.TemporaryDirectory() as tmp:
        src, out = Path(tmp) / "in.xlsx", Path(tmp) / "out.xlsx"
        src.write_bytes(res["xlsx"])
        titles = kn.write_workbook(src, recs, out)
        data = out.read_bytes()
    unkeyed = [r["pti"] or r["file"] for r in recs if not (r["issue"] and r["etd"] and r["pti"])]
    if unkeyed:
        st.error("Not keyed (issue date / ETD / PTI could not be read): " + ", ".join(unkeyed))
    st.success("New sheets: " + ", ".join(titles))
    d1, d2 = st.columns(2)
    d1.download_button("⬇ Download updated workbook", data, file_name="TAX_INV_KN_keyed.xlsx", type="primary",
                       mime=XLSX_MIME, key="kn_dl_xlsx")
    rep = pd.DataFrame([{**{k: v for k, v in x.items() if k != "flags"}, "flags": "; ".join(x["flags"])} for x in recs])
    d2.download_button("⬇ Download review report (CSV)", rep.to_csv(index=False).encode("utf-8-sig"),
                       file_name="review.csv", mime="text/csv", key="kn_dl_csv")


# ============================================================================= DSV (KH VAT + RE disbursement, one tool)
def render_dsv():
    k = "dsv"
    st.title("🧾 DSV Tax Invoice Keyer")
    st.caption("Upload DSV Air & Sea (Cambodia) invoice PDFs - **KH########** (VAT) and **RE########** (disbursement), "
               "mixed together is fine - and the 'TAX INVOICE FROM DSV FORWARDER' tracker workbook. "
               "The app keys one row per invoice (KH rows first, then RE) and gives you the updated Excel.")

    c1, c2 = st.columns(2)
    with c1:
        pdfs = st.file_uploader("1. DSV invoice PDFs (KH + RE)", type="pdf", accept_multiple_files=True, key=f"{k}_pdfs")
    with c2:
        xlsx = st.file_uploader("2. Tracker workbook", type="xlsx", key=f"{k}_xlsx")

    if st.button("▶ Run", type="primary", disabled=not (pdfs and xlsx), key=f"{k}_run"):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            paths = []
            for f in pdfs:
                p = tmp / f.name
                p.write_bytes(f.getvalue())
                paths.append(p)
            src = tmp / "in.xlsx"
            src.write_bytes(xlsx.getvalue())
            with st.spinner("Reading PDFs..."):
                try:
                    done = dsv.existing_docs(load_workbook(src))
                    recs, unknown, skipped, seen = [], [], [], set()
                    for p in sorted(paths, key=str):
                        r = dsv.parse(p)
                        if r["kind"] is None:
                            unknown.append(r)
                        elif r["doc"] in done or r["doc"] in seen:
                            skipped.append(r)
                        else:
                            seen.add(r["doc"])
                            recs.append(r)
                    recs.sort(key=lambda r: (0 if r["doc"].startswith("KH") else 1, r["doc"]))
                except Exception as e:
                    st.error(f"Failed: {e}")
                    return
        for key in [key for key in st.session_state if str(key).startswith(f"fix_{k}_")]:
            del st.session_state[key]
        st.session_state[f"result_{k}"] = dict(recs=recs, unknown=unknown, skipped=skipped, xlsx=xlsx.getvalue())

    res = st.session_state.get(f"result_{k}")
    if not res:
        return
    recs, unknown, skipped = res["recs"], res["unknown"], res["skipped"]
    if unknown:
        st.warning("No KH/RE invoice number found, ignored: " + ", ".join(r["file"] for r in unknown))
    if skipped:
        st.warning("Already in workbook / duplicate upload, skipped: " + ", ".join(r["doc"] or r["file"] for r in skipped))
    if not recs:
        if not skipped and not unknown:
            st.error("No invoices found in the uploaded PDFs.")
        return

    # ---- manual fixes for missing INV NO# ----
    need = [r for r in recs if not r["inv"]]
    if need:
        with st.expander(f"✏️ Fix missing info ({len(need)} invoice(s) without INV NO#)", expanded=True):
            st.caption("INV NO# (C######) was not found in the PDF. Type it here "
                       "(several: separate with ' / '). Leave blank to key the row without it.")
            for r in need:
                st.text_input(f"{r['doc']}  ·  {r['dest'] or '?'}  ·  {r['file']}",
                              key=f"fix_{k}_{r['doc']}", placeholder="e.g. C266349")
    for r in recs:
        typed = (st.session_state.get(f"fix_{k}_{r['doc']}") or "").strip()
        if typed:
            r["inv"] = typed

    # ---- table ----
    rows = []
    for r in recs:
        miss = dsv.missing_fields(r)
        status = ("⚠ Missing: " + ", ".join(miss)) if miss else ("ℹ Check note" if r["flags"] else "✅ OK")
        rows.append({
            "Status": status, "Type": r["kind"], "Issue": f"{r['issue']:%d %b %Y}" if r["issue"] else MISSING,
            "DOC NO#": r["doc"] or MISSING, "Amount (USD)": r["amount"],
            "INV NO#": r["inv"] or MISSING, "FCR": "✓" if r["fcr"] else "", "Clearance": "✓" if r["clearance"] else "",
            "Destination": r["dest"] or MISSING, "ETD": f"{r['etd']:%d %b %Y}" if r["etd"] else MISSING,
            "Due": f"{r['due']:%d %b %Y}" if r["due"] else "", "File": r["file"]})
    df = pd.DataFrame(rows)

    n_miss = int(df["Status"].str.startswith("⚠").sum())
    n_note = int(df["Status"].str.startswith("ℹ").sum())
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("VAT (KH)", int((df["Type"] == "VAT").sum()))
    m2.metric("Disbursement (RE)", int((df["Type"] == "DISB").sum()))
    m3.metric("Total (USD)", f"{df['Amount (USD)'].fillna(0).sum():,.2f}")
    m4.metric("Missing info", n_miss)
    m5.metric("Check notes", n_note)

    sty = df.style.format({"Amount (USD)": "{:,.2f}"}, na_rep=MISSING)
    sty = sty.apply(tint, subset=["Issue", "DOC NO#", "INV NO#", "Destination", "ETD"])
    sty = sty.apply(tint_status, subset=["Status"])
    st.dataframe(sty, use_container_width=True, hide_index=True,
                 column_config={"Status": st.column_config.TextColumn(width="medium"),
                                "File": st.column_config.TextColumn(width="large")})

    notes = [(r["doc"] or r["file"], f) for r in recs for f in r["flags"]]
    if notes:
        with st.expander(f"ℹ Check notes ({len(notes)})"):
            for doc, f in notes:
                st.markdown(f"- **{doc}** - {f}")

    # ---- where to key ----
    st.subheader("Where to key")
    try:
        sheets = dsv.list_sheets(io.BytesIO(res["xlsx"]))
    except Exception as e:
        st.error(f"Could not read the workbook: {e}")
        return
    mode_label = st.radio("Destination", ["New sheet (copy of first sheet's layout)", "Append to an existing sheet"],
                          horizontal=True, key=f"{k}_mode")
    mode = "new" if mode_label.startswith("New") else "append"
    sheet_name, cut_days, prep = None, 15, date.today()
    if mode == "append":
        sheet_name = st.selectbox("Sheet", sheets, index=len(sheets) - 1, key=f"{k}_sheet")
    else:
        o1, o2, o3 = st.columns(3)
        sheet_name = o1.text_input("New sheet name (blank = 'ETD <date>')", key=f"{k}_newname").strip() or None
        cut_days = int(o2.number_input("Cut-off days after issue date", min_value=0, max_value=90, value=15,
                                       key=f"{k}_cut"))
        prep = o3.date_input("Prepared date", value=date.today(), key=f"{k}_prep")

    keyable = [r for r in recs if r["doc"] and r["etd"] and r["issue"] and r["amount"] is not None]
    unkeyed = [r["doc"] or r["file"] for r in recs if r not in keyable]
    if unkeyed:
        st.error("Not keyed (invoice no. / amount / issue date / ETD could not be read): " + ", ".join(unkeyed))
    if not keyable:
        return
    if need and any(not r["inv"] for r in recs):
        st.info("Rows with a ⚠ cell still get keyed; the cell is left empty in Excel for you to complete.")

    # ---- build workbook ----
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src, out = Path(tmp) / "in.xlsx", Path(tmp) / "out.xlsx"
            src.write_bytes(res["xlsx"])
            title_out, warns = dsv.key_into_workbook(src, recs, out, mode=mode, sheet_name=sheet_name,
                                                     cut_days=cut_days, prepare_date=prep)
            data = out.read_bytes()
    except Exception as e:
        st.error(f"Could not write workbook: {e}")
        return
    for w in warns:
        st.warning(w)
    st.success(f"{'Added sheet' if mode == 'new' else 'Updated sheet'}: {title_out} ({len(keyable)} invoice(s) keyed)")
    d1, d2 = st.columns(2)
    d1.download_button("⬇ Download updated workbook", data, file_name="TAX_INV_DSV_keyed.xlsx",
                       type="primary", mime=XLSX_MIME, key=f"{k}_dl_xlsx")
    rep = pd.DataFrame([{**{kk: v for kk, v in x.items() if kk != "flags"}, "flags": "; ".join(x["flags"])} for x in recs])
    d2.download_button("⬇ Download review report (CSV)", rep.to_csv(index=False).encode("utf-8-sig"),
                       file_name="review_dsv.csv", mime="text/csv", key=f"{k}_dl_csv")


# ============================================================================= Maersk (TAX INVOICE + Disbursement Note)
def _split_inv(v):
    """'C265853 / C265457, c265460' -> ['C265853', 'C265457', 'C265460']"""
    if not isinstance(v, str):
        return []
    return [t.upper() for t in re.split(r"[\s,;/]+", v.strip()) if t]


def render_maersk():
    k = "mk"
    st.title("🧾 Maersk Tax Invoice Keyer")
    st.caption("Upload Maersk Logistics & Services (Cambodia) PDFs - **TAX INVOICE** and **Disbursement Note (DN-)**, "
               "mixed together is fine - and the 'TAX INVOICE FROM MAERSK FORWARDER' tracker workbook. "
               "The app keys one row group per invoice (FCR blocks, amounts, FCR / clearance counts, destination, ETD, "
               "containers) and gives you the updated Excel. Also upload the FCR PDFs (Forwarder's Cargo Receipt, "
               "e.g. PNH1721479_C266225.pdf): the C###### INV NO# is read from them and matched by FCR number.")

    c1, c2 = st.columns(2)
    with c1:
        pdfs = st.file_uploader("1. Maersk invoice PDFs + FCR PDFs", type="pdf", accept_multiple_files=True, key=f"{k}_pdfs")
    with c2:
        xlsx = st.file_uploader("2. Tracker workbook (TAX_INV_MAERSK_-2026.xlsx)", type="xlsx", key=f"{k}_xlsx")

    if st.button("▶ Run", type="primary", disabled=not (pdfs and xlsx), key=f"{k}_run"):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            paths = []
            for f in pdfs:
                p = tmp / f.name
                p.write_bytes(f.getvalue())
                paths.append(p)
            src = tmp / "in.xlsx"
            src.write_bytes(xlsx.getvalue())
            with st.spinner("Reading PDFs..."):
                try:
                    recs, unknown, skipped, unmatched = mk.parse_all(paths, src)
                except Exception as e:
                    st.error(f"Failed: {e}")
                    return
        st.session_state["mk_run_id"] = st.session_state.get("mk_run_id", 0) + 1
        st.session_state[f"result_{k}"] = dict(recs=recs, unknown=unknown, skipped=skipped, unmatched=unmatched,
                                               xlsx=xlsx.getvalue(), run=st.session_state["mk_run_id"])

    res = st.session_state.get(f"result_{k}")
    if not res:
        return
    base, unknown, skipped, run = res["recs"], res["unknown"], res["skipped"], res["run"]
    unmatched = res.get("unmatched", [])
    if unknown:
        st.warning("No TAX INVOICE / DN number found, ignored: " + ", ".join(r["file"] for r in unknown))
    if skipped:
        st.warning("Already in workbook / duplicate upload, skipped: " + ", ".join(r["doc"] or r["file"] for r in skipped))
    if unmatched:
        st.info("FCR PDF(s) with no matching invoice in this upload (already keyed, or not uploaded): "
                + ", ".join(f"{f['fcr'] or f['file']}" for f in unmatched))
    if not base:
        if not skipped and not unknown:
            st.error("No invoices found in the uploaded PDFs.")
        return

    # ---- manual input: INV NO# per FCR block, destination per invoice (base records stay untouched) ----
    recs = copy.deepcopy(base)
    with st.expander("✏️ Fill in INV NO# per FCR / check destination", expanded=True):
        st.caption("INV NO# (C######) is read from the FCR PDFs (Forwarder's Cargo Receipt) you upload with the invoices. "
                   "Fill or correct any that are blank - several for one FCR: separate with space, comma or '/' "
                   "(each one gets its own row in Excel). Blank = row keyed without it.")
        fcr_df = pd.DataFrame([{"Doc": r["doc"], "FCR": b["fcr"], "Amount (USD)": b["amount"], "INV NO#": " / ".join(b["inv"])}
                               for r in base for b in r["blocks"]])
        fcr_ed = st.data_editor(fcr_df, hide_index=True, use_container_width=True, key=f"{k}_inv_{run}",
                                disabled=["Doc", "FCR", "Amount (USD)"],
                                column_config={"Amount (USD)": st.column_config.NumberColumn(format="%.2f"),
                                               "INV NO#": st.column_config.TextColumn(width="large",
                                                                                      help="e.g. C265853 / C265854")})
        st.caption("Destination (per invoice) - read from the Place of Delivery; fix it here if it is wrong or blank.")
        dest_df = pd.DataFrame([{"Doc": r["doc"], "Destination": r["dest"] or "",
                                 "ETD": ", ".join(f"{e:%d-%b-%Y}" for e in r["etds"])} for r in base])
        dest_ed = st.data_editor(dest_df, hide_index=True, use_container_width=True, key=f"{k}_dest_{run}",
                                 disabled=["Doc", "ETD"])
    i = 0
    for r in recs:
        for b in r["blocks"]:
            b["inv"] = _split_inv(fcr_ed.iloc[i]["INV NO#"])
            i += 1
    for r, (_, row) in zip(recs, dest_ed.iterrows()):
        d = row["Destination"]
        r["dest"] = d.strip().upper() if isinstance(d, str) and d.strip() else None

    # ---- table ----
    rows = []
    for r in recs:
        miss = mk.missing_fields(r)
        status = ("⚠ Missing: " + ", ".join(miss)) if miss else ("ℹ Check note" if r["flags"] else "✅ OK")
        filled = sum(1 for b in r["blocks"] if b["inv"])
        rows.append({
            "Status": status, "Type": "TAX INVOICE" if r["kind"] == "TAX" else "DISBURSEMENT",
            "Issue": f"{r['issue']:%d %b %Y}" if r["issue"] else MISSING, "DOC NO#": r["doc"] or MISSING,
            "Amount (USD)": r["amount"], "FCRs": len(r["blocks"]), "INV NO# filled": f"{filled}/{len(r['blocks'])}",
            "FCR": sum(int(b["fcr_qty"]) for b in r["blocks"]), "Clearance": sum(int(b["clr_qty"]) for b in r["blocks"]),
            "Destination": r["dest"] or MISSING, "ETD": mk.remark_of(r)[5:] if r["etds"] else MISSING,
            "Containers": len(r["containers"]), "Due": f"{r['due']:%d %b %Y}" if r["due"] else "", "File": r["file"]})
    df = pd.DataFrame(rows)

    n_miss = int(df["Status"].str.startswith("⚠").sum())
    n_note = int(df["Status"].str.startswith("ℹ").sum())
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Tax invoices", int((df["Type"] == "TAX INVOICE").sum()))
    m2.metric("Disbursement notes", int((df["Type"] == "DISBURSEMENT").sum()))
    m3.metric("Total (USD)", f"{df['Amount (USD)'].fillna(0).sum():,.2f}")
    m4.metric("Missing info", n_miss)
    m5.metric("Check notes", n_note)

    def tint_filled(col):
        return [WARN_BG if v.split("/")[0] != v.split("/")[1] else "" for v in col]

    sty = df.style.format({"Amount (USD)": "{:,.2f}"}, na_rep=MISSING)
    sty = sty.apply(tint, subset=["Issue", "DOC NO#", "Destination", "ETD"])
    sty = sty.apply(tint_filled, subset=["INV NO# filled"])
    sty = sty.apply(tint_status, subset=["Status"])
    st.dataframe(sty, use_container_width=True, hide_index=True,
                 column_config={"Status": st.column_config.TextColumn(width="medium"),
                                "File": st.column_config.TextColumn(width="large")})

    notes = [(r["doc"] or r["file"], f) for r in recs for f in r["flags"]]
    if notes:
        with st.expander(f"ℹ Check notes ({len(notes)})"):
            for doc, f in notes:
                st.markdown(f"- **{doc}** - {f}")

    # ---- where to key ----
    st.subheader("Where to key")
    try:
        sheets = mk.list_sheets(io.BytesIO(res["xlsx"]))
    except Exception as e:
        st.error(f"Could not read the workbook: {e}")
        return
    keyable = [r for r in recs if r["doc"] and r["etds"] and r["issue"] and r["amount"] is not None and r["blocks"]]
    unkeyed = [r["doc"] or r["file"] for r in recs if r not in keyable]
    if unkeyed:
        st.error("Not keyed (invoice no. / amount / issue date / ETD could not be read): " + ", ".join(unkeyed))
    if not keyable:
        return

    mode_label = st.radio("Destination", ["New sheet (copy of first sheet's layout)", "Append to an existing sheet"],
                          horizontal=True, key=f"{k}_mode")
    mode = "new" if mode_label.startswith("New") else "append"
    sheet_name, cut_days, prep, issue_in = None, 14, date.today(), None
    if mode == "append":
        sheet_name = st.selectbox("Sheet", sheets, index=len(sheets) - 1, key=f"{k}_sheet")
    else:
        common_issue = Counter(r["issue"] for r in keyable).most_common(1)[0][0]
        o1, o2, o3, o4 = st.columns(4)
        sheet_name = o1.text_input("New sheet name (blank = auto 'ETD ...')", key=f"{k}_newname").strip() or None
        issue_in = o2.date_input("Issue date (col A)", value=common_issue, key=f"{k}_issue")
        cut_days = int(o3.number_input("Cut-off days after issue date", min_value=0, max_value=90, value=14,
                                       key=f"{k}_cut"))
        prep = o4.date_input("Prepared date (N2)", value=date.today(), key=f"{k}_prep")
    if any(not b["inv"] for r in keyable for b in r["blocks"]):
        st.info("FCRs without an INV NO# still get keyed; the cell is left empty in Excel for you to complete.")

    # ---- build workbook ----
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src, out = Path(tmp) / "in.xlsx", Path(tmp) / "out.xlsx"
            src.write_bytes(res["xlsx"])
            title_out, warns = mk.key_into_workbook(src, keyable, out, mode=mode, sheet_name=sheet_name,
                                                    cut_days=cut_days, prepare_date=prep, issue_date=issue_in)
            data = out.read_bytes()
    except Exception as e:
        st.error(f"Could not write workbook: {e}")
        return
    for w in warns:
        st.warning(w)
    st.success(f"{'Added sheet' if mode == 'new' else 'Updated sheet'}: {title_out} ({len(keyable)} invoice(s) keyed)")
    d1, d2 = st.columns(2)
    d1.download_button("⬇ Download updated workbook", data, file_name="TAX_INV_MAERSK_keyed.xlsx", type="primary",
                       mime=XLSX_MIME, key=f"{k}_dl_xlsx")
    rep = pd.DataFrame([{"doc": r["doc"], "type": r["kind"], "file": r["file"], "issue": r["issue"], "due": r["due"],
                         "invoice_total": r["amount"], "fcr": b["fcr"], "fcr_amount": b["amount"],
                         "fcr_issuance_qty": b["fcr_qty"], "clearance_qty": b["clr_qty"], "inv_no": " / ".join(b["inv"]),
                         "destination": r["dest"], "etd": b["etd"], "containers": " / ".join(r["containers"]),
                         "flags": "; ".join(r["flags"])} for r in recs for b in r["blocks"]])
    d2.download_button("⬇ Download review report (CSV)", rep.to_csv(index=False).encode("utf-8-sig"),
                       file_name="review_maersk.csv", mime="text/csv", key=f"{k}_dl_csv")


# ============================================================================= Screenshot -> PDF
def images_to_pdf(files, orientation="Auto", margin_mm=10, dpi=200):
    """One A4 page per image, scaled to fit inside the margins, top-centred. Returns PDF bytes."""
    from PIL import Image, ImageOps
    px = lambda mm: round(mm / 25.4 * dpi)
    pages = []
    for f in files:
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(f.getvalue()))).convert("RGBA")
        flat = Image.new("RGB", img.size, "white")
        flat.paste(img, mask=img.getchannel("A"))
        wide = flat.width > flat.height if orientation == "Auto" else orientation == "Landscape"
        page = Image.new("RGB", (px(297), px(210)) if wide else (px(210), px(297)), "white")
        m = px(margin_mm)
        scale = min((page.width - 2 * m) / flat.width, (page.height - 2 * m) / flat.height)
        flat = flat.resize((max(1, int(flat.width * scale)), max(1, int(flat.height * scale))), Image.LANCZOS)
        page.paste(flat, ((page.width - flat.width) // 2, m))
        pages.append(page)
    buf = io.BytesIO()
    pages[0].save(buf, "PDF", save_all=True, append_images=pages[1:], resolution=dpi)
    return buf.getvalue()


def render_screenshot_pdf():
    st.title("🖼️ Screenshot to PDF")
    st.caption("Upload one or more screenshots and get an A4 PDF ready to print - one screenshot per page, in upload order.")
    shots = st.file_uploader("Screenshots (PNG / JPG)", type=["png", "jpg", "jpeg"], accept_multiple_files=True,
                             key="shot_files")
    c1, c2, c3 = st.columns(3)
    orientation = c1.selectbox("Orientation", ["Auto", "Landscape", "Portrait"], key="shot_orient")
    margin = c2.slider("Margin (mm)", 0, 25, 10, key="shot_margin")
    name = c3.text_input("File name", value="screenshot", key="shot_name").strip() or "screenshot"
    if not shots:
        return
    try:
        data = images_to_pdf(shots, orientation, margin)
    except Exception as e:
        st.error(f"Could not convert: {e}")
        return
    st.success(f"PDF ready: {len(shots)} page(s)")
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    st.download_button("⬇ Download PDF", data, file_name=f"{name}.pdf", mime="application/pdf", type="primary",
                       key="shot_dl")
    with st.expander("Preview screenshots"):
        for f in shots:
            st.image(f, caption=f.name)


# ============================================================================= router
tool = st.sidebar.radio("Tool", [TOOL_KN, TOOL_DSV, TOOL_MAERSK, TOOL_PDF, TOOL_SHOT])
if tool == TOOL_KN:
    render_kn()
elif tool == TOOL_DSV:
    render_dsv()
elif tool == TOOL_MAERSK:
    render_maersk()
elif tool == TOOL_PDF:
    render_pdf_duplex()
else:
    render_screenshot_pdf()
