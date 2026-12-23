"""PDF Combine (double-sided print) - 4th tool for the Tax Invoice Keyer UI.

Merges many PDFs into ONE file ready for duplex (two-sided) printing.
Every document with an odd page count gets a blank page added after it, so the next
document always starts on the FRONT of a new sheet (nothing prints on the back of
the previous invoice).

Used from app.py:   from pdf_duplex import render_pdf_duplex
"""
import hashlib
import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st
from pypdf import PdfReader, PdfWriter

PDF_MIME = "application/pdf"
SORT_UPLOAD = "Upload order"
SORT_NAME = "File name (A → Z)"
SORT_INVNO = "Invoice no. (KH / RE number)"


# ----------------------------------------------------------------------------- core (no Streamlit)
def read_pdf(data: bytes, name: str = "") -> PdfReader:
    """Open a PDF from bytes; tries an empty password for 'encrypted but no password' files."""
    reader = PdfReader(io.BytesIO(data))
    if reader.is_encrypted:
        if not reader.decrypt(""):
            raise ValueError(f"{name or 'PDF'} is password-protected")
    return reader


def _natural(s: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def _inv_no(name: str):
    """KH00409597 / RE00123456 ... -> number used for sorting (falls back to the name)."""
    m = re.search(r"(?:KH|RE)\d{6,}", name, re.I)
    return (0, int(re.search(r"\d+", m.group()).group())) if m else (1, _natural(name))


def sort_items(items: list, mode: str) -> list:
    """items: list of dicts with 'name'. Returns a new, ordered list."""
    if mode == SORT_NAME:
        return sorted(items, key=lambda x: _natural(x["name"]))
    if mode == SORT_INVNO:
        return sorted(items, key=lambda x: _inv_no(x["name"]))
    return list(items)


def combine_duplex(items: list, pad_odd: bool = True):
    """items: ordered list of dicts {'name', 'data'}.

    Returns (pdf_bytes, rows). rows = one dict per input file with its page count and
    whether a blank back page was added. The blank page copies the size of the
    document's last page, so it matches A4 / Letter automatically.
    """
    writer = PdfWriter()
    rows = []
    for it in items:
        reader = read_pdf(it["data"], it["name"])
        n = len(reader.pages)
        for p in reader.pages:
            writer.add_page(p)
        blank = False
        if pad_odd and n % 2 == 1:
            last = reader.pages[-1]
            writer.add_blank_page(width=float(last.mediabox.width), height=float(last.mediabox.height))
            blank = True
        rows.append({"name": it["name"], "pages": n, "blank": blank})
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue(), rows


# ----------------------------------------------------------------------------- Streamlit UI
def render_pdf_duplex():
    k = "pdfd"
    st.title("🖨️ PDF Combine - Double-Sided Print")
    st.caption("Upload any number of PDFs (e.g. DSV / KN / Maersk invoices). The app merges them into **one PDF** for "
               "two-sided printing. A document with an odd number of pages gets a blank page after it, so every "
               "invoice starts on the front of a new sheet.")

    pdfs = st.file_uploader("1. PDF files", type="pdf", accept_multiple_files=True, key=f"{k}_pdfs")
    if not pdfs:
        st.info("Upload two or more PDFs to start.")
        return

    # ---- read every file once ----
    items, bad = [], []
    for f in pdfs:
        data = f.getvalue()
        try:
            n = len(read_pdf(data, f.name).pages)
        except Exception as e:
            bad.append(f"{f.name} ({e})")
            continue
        items.append({"name": f.name, "data": data, "pages": n})
    if bad:
        st.error("Could not read, left out: " + ", ".join(bad))
    if not items:
        return

    o1, o2 = st.columns([2, 3])
    sort_mode = o1.selectbox("2. Order", [SORT_UPLOAD, SORT_NAME, SORT_INVNO], index=2, key=f"{k}_sort")
    pad_odd = o2.checkbox("Start every document on a new sheet (add a blank back page after odd-page documents)",
                          value=True, key=f"{k}_pad")

    ordered = sort_items(items, sort_mode)

    # ---- editable plan: tick/untick files, or change the Order numbers to rearrange ----
    sig = hashlib.md5(("|".join(i["name"] + str(len(i["data"])) for i in items) + sort_mode).encode()).hexdigest()[:10]
    plan = pd.DataFrame([{"Include": True, "Order": i + 1, "File": it["name"], "Pages": it["pages"]}
                         for i, it in enumerate(ordered)])
    st.caption("Untick **Include** to leave a file out, or change **Order** numbers to rearrange.")
    ed = st.data_editor(plan, hide_index=True, use_container_width=True, key=f"{k}_plan_{sig}",
                        disabled=["File", "Pages"],
                        column_config={"Order": st.column_config.NumberColumn(min_value=1, step=1),
                                       "File": st.column_config.TextColumn(width="large")})

    chosen = ed[ed["Include"]].sort_values("Order", kind="stable")
    final = [ordered[i] for i in chosen.index]       # by row, so same-named files stay separate
    if not final:
        st.warning("No file selected.")
        return

    # ---- build ----
    try:
        data, rows = combine_duplex(final, pad_odd=pad_odd)
    except Exception as e:
        st.error(f"Could not combine: {e}")
        return

    total_pages = sum(r["pages"] + (1 if r["blank"] else 0) for r in rows)
    sheets = (total_pages + 1) // 2
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Files", len(rows))
    m2.metric("Blank pages added", sum(r["blank"] for r in rows))
    m3.metric("Total pages", total_pages)
    m4.metric("Sheets of paper", sheets)

    # sheet map: what lands on which sheet (front / back)
    page_no, map_rows = 1, []
    for r in rows:
        span = r["pages"] + (1 if r["blank"] else 0)
        first, last = page_no, page_no + span - 1
        map_rows.append({"File": r["name"], "Pages in file": r["pages"],
                         "Blank added": "✓" if r["blank"] else "",
                         "Combined pages": f"{first}-{last}" if last > first else f"{first}",
                         "Sheets": f"{(first + 1) // 2}-{(last + 1) // 2}" if (last + 1) // 2 > (first + 1) // 2
                         else f"{(first + 1) // 2}"})
        page_no += span
    with st.expander("📄 Sheet map", expanded=False):
        st.dataframe(pd.DataFrame(map_rows), hide_index=True, use_container_width=True)

    if not pad_odd and total_pages % 2:
        st.info("Total page count is odd - the last sheet will print with an empty back.")

    st.success("Ready. Print settings: **Print on both sides → Flip on long edge** (portrait pages).")
    fname = f"combined_duplex_{datetime.now():%Y%m%d_%H%M}.pdf"
    st.download_button("⬇ Download combined PDF", data, file_name=fname, mime=PDF_MIME, type="primary",
                       key=f"{k}_dl")
