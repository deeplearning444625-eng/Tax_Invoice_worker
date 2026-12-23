"""
DSV tax-invoice engine (shared by the two UI tools)
---------------------------------------------------
Reads DSV Air & Sea (Cambodia) invoice PDFs and keys them into the
"TAX INVOICE FROM DSV FORWARDER" tracker workbook.

  KH########  VAT INVOICE            -> tool 1
  RE########  DISBURSEMENT INVOICE   -> tool 2

Sheet layout follows the sample: KH rows first, then RE rows, TOTAL row at the end,
ISSUE DATE / CUT-OFF / ACCOUNT SIGN / EXPORT SIGN merged down all rows.
"""
import re
from collections import Counter
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from pypdf import PdfReader

# UN/LOCODE country prefix -> the spelling used in the tracker
COUNTRY = {
    "ID": "Indonesia", "NZ": "New Zealand", "MY": "Malaysia", "AU": "Australia", "CN": "China", "TH": "Thailand",
    "PH": "Philippines", "VN": "Viet Nam", "KR": "Korea", "JP": "Japan", "SG": "Singapore", "IN": "India",
    "AE": "UAE", "SA": "Saudi Arabia", "IL": "Israel", "TR": "Türkiye", "MA": "Morocco", "TW": "Taiwan",
    "HK": "Hong Kong", "US": "USA", "CA": "Canada", "GB": "UK", "DE": "Germany", "NL": "Netherlands",
    "IT": "Italy", "FR": "France", "ES": "Spain", "BE": "Belgium", "PK": "Pakistan", "BD": "Bangladesh",
    "LK": "Sri Lanka", "EG": "Egypt", "ZA": "South Africa", "MX": "Mexico", "BR": "Brazil", "CL": "Chile",
    "AR": "Argentina", "CO": "Colombia", "PE": "Peru", "KH": "Cambodia", "LA": "Laos", "MM": "Myanmar",
    "PL": "Poland", "SE": "Sweden", "DK": "Denmark", "FI": "Finland", "NO": "Norway", "RU": "Russia",
}
KINDS = {"KH": "VAT", "RE": "DISB"}
D = r"(\d{2}-[A-Za-z]{3}-\d{2})"


def _pdate(s):
    return datetime.strptime(s, "%d-%b-%y").date() if s else None


def _num(s):
    return float(s.replace(",", "")) if s else None


def read_text(path):
    return "\n".join((p.extract_text() or "") for p in PdfReader(str(path)).pages)


def parse(path):
    text = read_text(path)
    flags = []
    m = re.search(r"Pay Ref\s*\d+\s+(KH\d{8}|RE\d{8})", text) or re.search(r"\b(KH\d{8}|RE\d{8})\b", text)
    doc = m.group(1) if m else None
    kind = KINDS.get(doc[:2]) if doc else None
    g = lambda pat: (re.search(pat, text) or [None, None])[1]
    issue = _pdate(g(D + r"\s*INVOICE DATE"))
    due = _pdate(g(D + r"\s*DUE DATE"))
    total = _num(g(r"([\d,]+\.\d{2})\s*TOTAL IN USD"))
    subtotal = _num(g(r"([\d,]+\.\d{2})\s*SUBTOTAL"))
    vat = _num(g(r"([\d,]+\.\d{2})\s*ADD VAT"))

    # ETD (first date on the ORIGIN/DESTINATION row) and destination (UN/LOCODE prefix, else last word of the text)
    etd, dest = None, None
    m = re.search(r"\b[A-Z]{5} = [^\n]*?" + D + r"\s+([A-Z]{5}) = ([^\n]*?)\s+" + D, text)
    if m:
        etd = _pdate(m.group(1))
        code, place = m.group(2), m.group(3)
        dest = COUNTRY.get(code[:2]) or place.split(",")[-1].strip().title()
        if code[:2] not in COUNTRY:
            flags.append(f"destination '{dest}' not in country list - check spelling")
    else:
        flags.append("could not read ETD / destination")

    inv = []
    for x in re.findall(r"INV\.?\s*NO\.?\s*:?\s*(C\d{6})", text):
        if x not in inv:
            inv.append(x)

    charges = [_num(a) for a, b in re.findall(r"USD\s+([\d,]+\.\d{2})\s+(?:\d+%=[\d.,]+|\.)\s+([\d,]+\.\d{2})", text)]
    if subtotal is not None and charges and abs(sum(charges) - subtotal) > 0.02:
        flags.append(f"charge lines ({sum(charges):,.2f}) differ from subtotal ({subtotal:,.2f}) - verify")
    if None not in (total, subtotal, vat) and abs(subtotal + vat - total) > 0.02:
        flags.append("subtotal + VAT does not equal total - verify")
    if not doc:
        flags.append("invoice number (KH/RE) not found")

    low = text.lower()
    # FCR = invoice carries the B/L document fee ; CLEARANCE = brokerage (customs) service fee  (VAT invoices only)
    fcr = int(kind == "VAT" and "bill of" in low)
    clearance = int(kind == "VAT" and "brokerage service fee" in low)
    return dict(file=Path(path).name, kind=kind, doc=doc, amount=total, inv=" / ".join(inv), fcr=fcr,
                clearance=clearance, dest=dest, etd=etd, issue=issue, due=due, flags=flags)


def missing_fields(r):
    out = []
    if not r.get("inv"): out.append("INV NO#")
    if not r.get("amount"): out.append("Amount")
    if not r.get("dest"): out.append("Destination")
    if not r.get("etd"): out.append("ETD")
    if not r.get("issue"): out.append("Issue date")
    return out


def list_sheets(xlsx):
    return load_workbook(xlsx, read_only=True).sheetnames


def existing_docs(wb):
    out = set()
    for ws in wb:
        for (v,) in ws.iter_rows(min_col=2, max_col=2, values_only=True):
            if isinstance(v, str) and re.fullmatch(r"(KH|RE)\d{8}", v.strip()):
                out.add(v.strip())
    return out


def parse_all(pdf_paths, xlsx_in, kind):
    """-> (records of this tool, wrong_type, already_keyed/duplicates)"""
    done = existing_docs(load_workbook(xlsx_in))
    recs, wrong, skipped, seen = [], [], [], set()
    for p in sorted(pdf_paths, key=str):
        r = parse(p)
        if r["kind"] != kind:
            wrong.append(r); continue
        if r["doc"] in done or r["doc"] in seen:
            skipped.append(r); continue
        seen.add(r["doc"]); recs.append(r)
    return recs, wrong, skipped


# ----------------------------------------------------------------------------- workbook writing
def _snap(c):
    return dict(font=copy(c.font), border=copy(c.border), fill=copy(c.fill), alignment=copy(c.alignment),
                number_format=c.number_format, protection=copy(c.protection))


def _apply(c, s):
    c.font, c.border, c.fill, c.alignment = copy(s["font"]), copy(s["border"]), copy(s["fill"]), copy(s["alignment"])
    c.number_format, c.protection = s["number_format"], copy(s["protection"])


def _total_row(ws):
    for r in range(3, ws.max_row + 1):
        if ws.cell(r, 2).value == "TOTAL:":
            return r
    return None


def _sort_key(row):
    d = str(row["doc"])
    return (0 if d.startswith("KH") else 1, d)


def _to_row(r):
    return dict(doc=r["doc"], amount=r["amount"], inv=r["inv"] or None, fcr=1 if r["fcr"] else None,
                clr=1 if r["clearance"] else None, dest=r["dest"], remark="ETD: " + r["etd"].strftime("%d-%b-%Y"),
                cpf=None)


def _rebuild(ws, new_rows, keep_existing, issue_for_new=None, cut_days=15):
    """Rewrite the data block (rows 3..TOTAL) of ws: existing rows (optional) + new rows, KH first then RE."""
    tot_old = _total_row(ws) or (ws.max_row + 1)
    ds = {c: _snap(ws.cell(3, c)) for c in range(1, 13)}
    ts = {c: _snap(ws.cell(tot_old, c)) for c in range(1, 13)}
    h_data, h_tot = ws.row_dimensions[3].height, ws.row_dimensions[tot_old].height
    a_val, i_val = ws["A3"].value, ws["I3"].value
    signs = {c: ws[f"{c}3"].value for c in "JK"} if keep_existing else {}

    rows = []
    if keep_existing:
        for r in range(3, tot_old):
            b = ws.cell(r, 2).value
            if b in (None, ""):
                continue
            rows.append(dict(doc=str(b).strip(), amount=ws.cell(r, 3).value, inv=ws.cell(r, 4).value,
                             fcr=ws.cell(r, 5).value, clr=ws.cell(r, 6).value, dest=ws.cell(r, 7).value,
                             remark=ws.cell(r, 8).value, cpf=ws.cell(r, 12).value))
    rows += [_to_row(r) for r in new_rows]
    rows.sort(key=_sort_key)
    n = len(rows)
    first, last, tot_new = 3, 2 + n, 3 + n

    for rng in [r for r in ws.merged_cells.ranges if r.min_row >= 3]:
        ws.unmerge_cells(str(rng))
    for r in range(3, max(tot_old, tot_new) + 1):
        for c in range(1, 13):
            cell = ws.cell(r, c)
            cell.value = None
            if r > tot_new:
                cell.style = "Normal"
        ws.row_dimensions[r].height = None
    for i, row in enumerate(rows):
        x = first + i
        for c in range(1, 13):
            _apply(ws.cell(x, c), ds[c])
        ws.row_dimensions[x].height = h_data
        ws.cell(x, 2).value, ws.cell(x, 3).value, ws.cell(x, 4).value = row["doc"], row["amount"], row["inv"]
        ws.cell(x, 4).number_format = "General"
        ws.cell(x, 5).value, ws.cell(x, 6).value = row["fcr"], row["clr"]
        ws.cell(x, 7).value, ws.cell(x, 8).value, ws.cell(x, 12).value = row["dest"], row["remark"], row["cpf"]
        ws.cell(x, 8).number_format = "General"
    for c in range(1, 13):
        _apply(ws.cell(tot_new, c), ts[c])
    ws.row_dimensions[tot_new].height = h_tot
    ws.cell(tot_new, 2).value = "TOTAL:"
    ws.cell(tot_new, 3).value = f"=SUM(C{first}:C{last})"
    ws.cell(tot_new, 5).value = f"=SUM(E{first}:E{last})"
    ws.cell(tot_new, 6).value = f"=SUM(F{first}:F{last})"

    # group cells (issue date, cut-off) : keep the sheet's own, or build from the new invoices
    if not a_val and issue_for_new:
        a_val = issue_for_new.strftime("%d/%m/%Y")
        i_val = f"REC: {issue_for_new:%d/%m/%y}\nCUT: {issue_for_new + timedelta(days=cut_days):%d/%m/%y}"
    ws.cell(first, 1).value, ws.cell(first, 9).value = a_val, i_val
    for col, val in signs.items():
        ws[f"{col}{first}"] = val
    ws.cell(first, 9).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if n > 1:
        for col in "AIJK":
            ws.merge_cells(f"{col}{first}:{col}{last}")
    return n


def key_into_workbook(xlsx_in, recs, xlsx_out, mode="new", sheet_name=None, cut_days=15, prepare_date=None):
    """mode 'new'    : copy the first sheet's layout into a new sheet and key recs there.
       mode 'append' : add recs to sheet `sheet_name` (existing rows are kept, KH then RE order restored).
       Returns (sheet title, warnings)."""
    wb = load_workbook(xlsx_in)
    recs = [r for r in recs if r["doc"] and r["etd"] and r["issue"] and r["amount"] is not None]
    warns = []
    if mode == "append":
        ws = wb[sheet_name]
        a = ws["A3"].value
        issues = {r["issue"].strftime("%d/%m/%Y") for r in recs}
        if a and issues and str(a).strip() not in issues:
            warns.append(f"sheet issue date is {a} but these invoices are dated {', '.join(sorted(issues))}")
        _rebuild(ws, recs, keep_existing=True, issue_for_new=None)
    else:
        tpl = wb.worksheets[0]
        main_etd = Counter(r["etd"] for r in recs).most_common(1)[0][0] if recs else date.today()
        title = (sheet_name or f"ETD {main_etd:%d-%b-%y}")[:31]
        base, k = title, 2
        while title in wb.sheetnames:
            title = f"{base[:28]} ({k})"; k += 1
        ws = wb.copy_worksheet(tpl)
        ws.title = title
        ws.freeze_panes = tpl.freeze_panes
        issue = Counter(r["issue"] for r in recs).most_common(1)[0][0] if recs else date.today()
        ws["A3"].value = None
        _rebuild(ws, recs, keep_existing=False, issue_for_new=issue, cut_days=cut_days)
        ws["M2"] = (prepare_date or date.today()).strftime("%d/%m/%Y")
        ws["Q2"] = None
        if len({r["issue"] for r in recs}) > 1:
            warns.append("invoices have different issue dates; the sheet shows the most common one")
    wb.save(xlsx_out)
    return ws.title, warns
