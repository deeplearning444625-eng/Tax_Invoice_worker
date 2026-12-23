"""
Maersk tax-invoice engine
-------------------------
Reads Maersk Logistics & Services (Cambodia) invoice PDFs and keys them into the
"TAX INVOICE FROM MAERSK FORWARDER" tracker workbook.

  TAX INVOICE 5612xxxxxx     -> row group per invoice (numeric number in col B)
  Disbursement Note DN-5612xxxxxx -> row group per note (text 'DN-...' in col B, after the tax invoices)

Tracker layout (one sheet per batch):
  A ISSUE DATE (merged down)      B TAX INV NO# (merged per invoice)   C FCR NUMBER (merged per FCR block)
  D INV NO# (one per row)         E AMOUNT (USD) per FCR block         F FCR (qty of 'FCR Issuance Fee')
  G CLEARANCE (qty of 'Customs Declaration')   H DESTINATION (per invoice)   I REMARK 'ETD: ..' (per invoice)
  J CUT-OFF / K ACCOUNT SIGN / L EXPORT SIGN (merged down)   M Trucking No# (container, one per row)

The C###### INV NO# values are NOT printed on the Maersk PDFs - they are typed in by the user (UI).
"""
import re
from collections import Counter
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from pypdf import PdfReader

# ----------------------------------------------------------------------------- destination
# port / place of delivery -> the spelling used in the tracker (UPPERCASE, 'NETHERLAND' not 'NETHERLANDS')
PLACE_TO_COUNTRY = {}
for _country, _places in {
    "USA": "new york,newark,los angeles,long beach,chicago,savannah,houston,oakland,seattle,tacoma,charleston,"
           "norfolk,baltimore,miami,atlanta,dallas,memphis,columbus,kansas city,minneapolis,detroit,boston,"
           "philadelphia,jacksonville,san francisco,portland,cleveland,cincinnati,louisville,nashville,indianapolis,"
           "st. louis,saint louis,salt lake city,denver,phoenix,laredo,el paso,orlando,tampa,new orleans,mobile",
    "UK": "southampton,london gateway,london,felixstowe,liverpool,tilbury,thamesport,manchester,birmingham,bristol",
    "NETHERLAND": "rotterdam,amsterdam,moerdijk,venlo,tilburg,eindhoven",
    "SPAIN": "valencia,barcelona,algeciras,madrid,bilbao,sevilla,seville,vigo,zaragoza",
    "GERMANY": "hamburg,bremerhaven,bremen,duisburg,frankfurt,munich,nuremberg,berlin,wilhelmshaven",
    "BELGIUM": "antwerp,zeebrugge,ghent,brussels",
    "FRANCE": "le havre,marseille,fos sur mer,paris,lyon,dunkirk",
    "ITALY": "genoa,la spezia,naples,livorno,trieste,venice,milan,gioia tauro",
    "PORTUGAL": "lisbon,leixoes,sines,porto",
    "POLAND": "gdansk,gdynia,warsaw,lodz",
    "SWEDEN": "gothenburg,stockholm,helsingborg",
    "DENMARK": "aarhus,copenhagen",
    "PANAMA": "balboa,colon,colon free zone,cristobal,panama city,manzanillo (panama),manzanillo panama",
    "CANADA": "vancouver,toronto,montreal,prince rupert,halifax,calgary",
    "MEXICO": "mexico city,lazaro cardenas,veracruz,guadalajara,monterrey",
    "CHILE": "san antonio,valparaiso,santiago",
    "BRAZIL": "santos,paranagua,itajai,navegantes",
    "JAPAN": "tokyo,yokohama,osaka,kobe,nagoya",
    "KOREA": "busan,incheon,seoul",
    "CHINA": "shanghai,ningbo,shenzhen,qingdao,tianjin,xiamen,guangzhou,yantian",
    "HONG KONG": "hong kong",
    "SINGAPORE": "singapore",
    "AUSTRALIA": "sydney,melbourne,brisbane,fremantle",
    "NEW ZEALAND": "auckland,tauranga",
    "INDIA": "nhava sheva,mundra,chennai,mumbai",
    "UAE": "jebel ali,dubai,abu dhabi",
    "TURKEY": "istanbul,mersin,izmir,ambarli",
}.items():
    for _p in _places.split(","):
        PLACE_TO_COUNTRY[_p.strip()] = _country

D4 = r"(\d{2}-[A-Za-z]{3}-\d{4})"
MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}

# charge-item lines (pypdf output, one item per line)
RE_ITEM_FULL = re.compile(
    r"^(\d+)\s+(.+?)\s+(\d[\d,]*\.\d{3})\s+([A-Z0-9]+)\s+USD\s+([\d,]+\.\d{2})\s+[\d.]+\s+([\d,]+\.\d{2})\s*$")
RE_ITEM_MIN = re.compile(r"^(\d+)\s+(.+?)\s+(\d[\d,]*\.\d{3})\s+([A-Z0-9]+)\s+[\d.]+\s*$")
RE_MINQ = re.compile(r"^Min\. Quantity Price\s+[\d,]+\.\d{2}\s+USD\s+([\d,]+\.\d{2})\s*$")
RE_VAT = re.compile(r"^Standard rated VAT \(10%\)\s+([\d,]+\.\d{2})\s*$")
RE_LONE = re.compile(r"^\s*([\d,]+\.\d{2})\s*$")
RE_HEAD = re.compile(r"^\s*(FCR|HBL)\s+(PNH\d+)\s*$")
RE_CONTAINER = re.compile(r"(?<![A-Za-z0-9])([A-Z]{3}[UJZ]\d{7})")


def _num(s):
    return float(s.replace(",", "")) if s else None


def _d_long(s):
    """'28-Oct-2026' -> date"""
    return datetime.strptime(s, "%d-%b-%Y").date() if s else None


def read_text(path):
    return "\n".join((p.extract_text() or "") for p in PdfReader(str(path)).pages)


def country_of(*places):
    for p in places:
        k = (p or "").strip().lower()
        if k in PLACE_TO_COUNTRY:
            return PLACE_TO_COUNTRY[k]
    return None


# ----------------------------------------------------------------------------- PDF parsing
def parse_fcr(path, text):
    """Forwarder's Cargo Receipt -> FCR number + the C###### INV NO#(s) printed in the goods description."""
    name = Path(path).name
    m = re.search(r"RECEIPT NO\.?\s*(PNH\d+)", text) or re.search(r"\b(PNH\d{6,8})\b", text) \
        or re.search(r"(PNH\d+)", name)
    fcr = m.group(1) if m else None
    inv = []
    for x in re.findall(r"INV\.?\s*NO\.?\s*:?\s*(C\d{6})", text) + re.findall(r"_(C\d{6})", name):
        if x not in inv:
            inv.append(x)
    flags = []
    if not fcr:
        flags.append("FCR number not found")
    if not inv:
        flags.append("INV NO# (C######) not found in this FCR")
    return dict(file=name, kind="FCR", doc=None, fcr=fcr, inv=inv, flags=flags)


def parse(path):
    text = read_text(path)
    if re.search(r"FORWARDER.S CARGO RECEIPT", text, re.I):
        return parse_fcr(path, text)
    lines = [ln.strip() for ln in text.splitlines()]
    flags = []

    # document type / number
    m_tax = re.search(r"TAX INVOICE\s+(\d{10})", text)
    m_dn = re.search(r"Disbursement Note\s+DN-(\d{10})", text)
    if m_dn:
        kind, doc = "DN", "DN-" + m_dn.group(1)
    elif m_tax:
        kind, doc = "TAX", m_tax.group(1)
    else:
        kind, doc = None, None

    # dates / totals (English lines only - the Khmer line has a Khmer month)
    m = re.search(r"Invoice Date:\s*(\d{2})\.([A-Za-z]{3})\.(\d{4})", text)
    issue = date(int(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1))) if m else None
    m = re.search(r"Due Date\s*:\s*(\d{2}) ([A-Za-z]{3}) (\d{4})", text)
    due = date(int(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1))) if m else None
    m = re.search(r"([\d,]+\.\d{2})\s*\n\s*Amount Due", text)
    total = _num(m.group(1)) if m else None

    # FCR printed in the QTY line (used when the block is headed 'HBL ...')
    m = re.search(r"FCR:\s*(PNH\d+)", text)
    qty_fcr = m.group(1) if m else None

    containers = []
    for c in RE_CONTAINER.findall(text):
        if c not in containers:
            containers.append(c)

    # ---- blocks: 'FCR PNHxxxx' / 'HBL PNHxxxx' header, then POL/POD/ETD lines, then charge items, then subtotal
    heads = [i for i, ln in enumerate(lines) if RE_HEAD.match(ln)]
    blocks = []
    for n, h in enumerate(heads):
        end = heads[n + 1] if n + 1 < len(heads) else len(lines)
        seg = lines[h:end]
        seg_text = "\n".join(seg)
        label, ref = RE_HEAD.match(lines[h]).groups()
        b = dict(label=label, ref=ref, fcr=None, hbl=None, etd=None, pod=None, delivery=None, dest=None,
                 amount=None, fcr_qty=0, clr_qty=0, inv=[], nrows=None, flags=[])
        if label == "FCR":
            b["fcr"] = ref
        else:
            b["hbl"] = ref
            b["fcr"] = qty_fcr or ref
            if qty_fcr:
                b["flags"].append(f"HBL {ref}: FCR number {qty_fcr} taken from the QTY line")
            else:
                b["flags"].append(f"HBL {ref}: no FCR number in QTY line - HBL number used, verify")

        m = re.search(r"ETD:\s*" + D4, seg_text)
        b["etd"] = _d_long(m.group(1)) if m else None
        m = re.search(r"POD:\s*(.+?)\s+Place of Delivery:\s*(.+?)\s+SHPR:", seg_text)
        if m:
            b["pod"], b["delivery"] = m.group(1).strip(), m.group(2).strip()
            b["dest"] = country_of(b["delivery"], b["pod"])
            if not b["dest"]:
                b["flags"].append(f"destination '{b['delivery']}' / '{b['pod']}' not in country list - type it in")

        # charge items
        items_total, saw_item, last_item_line = 0.0, False, -1
        pending_min = False            # 'Min. Quantity Price' line carries the total of the item above/below it
        for k, ln in enumerate(seg):
            mi = RE_ITEM_FULL.match(ln)
            mm = None if mi else RE_ITEM_MIN.match(ln)
            if mi or mm:
                mt = mi or mm
                desc, qty = mt.group(2), _num(mt.group(3))
                saw_item, last_item_line = True, k
                if mi:
                    items_total += _num(mi.group(6))
                if re.search(r"fcr issuance", desc, re.I):
                    b["fcr_qty"] += qty
                if re.search(r"customs declaration", desc, re.I):
                    b["clr_qty"] += qty
                continue
            mq = RE_MINQ.match(ln)
            if mq:
                items_total += _num(mq.group(1)); last_item_line = k; continue
            mv = RE_VAT.match(ln)
            if mv:
                items_total += _num(mv.group(1)); last_item_line = k
        computed = round(items_total, 2) if saw_item else None

        # printed subtotal = first lone number right after the last charge line of the block
        printed = None
        if saw_item:
            for ln in seg[last_item_line + 1:last_item_line + 4]:
                mm = RE_LONE.match(ln)
                if mm:
                    printed = _num(mm.group(1)); break
        b["amount"] = printed if printed is not None else computed
        if printed is not None and computed is not None and abs(printed - computed) > 0.02:
            b["flags"].append(f"{b['fcr']}: charge lines ({computed:,.2f}) differ from printed subtotal "
                              f"({printed:,.2f}) - verify")
        if b["amount"] is None:
            b["flags"].append(f"{b['fcr']}: amount not found")
        blocks.append(b)

    if not blocks:
        flags.append("no FCR / HBL block found")
    elif total is not None:
        s = sum(b["amount"] or 0 for b in blocks)
        if abs(s - total) > 0.02:
            flags.append(f"FCR blocks add up to {s:,.2f} but invoice total is {total:,.2f} - verify")
    if not doc:
        flags.append("invoice number (TAX INVOICE / DN) not found")
    if not issue:
        flags.append("invoice date not found")
    for b in blocks:
        flags += b["flags"]
        if not b["etd"]:
            flags.append(f"{b['fcr']}: ETD not found")

    etds = sorted({b["etd"] for b in blocks if b["etd"]})
    dests = []
    for b in blocks:
        if b["dest"] and b["dest"] not in dests:
            dests.append(b["dest"])
    if len(etds) > 1:
        flags.append("several ETDs in one invoice: " + ", ".join(f"{e:%d-%b-%Y}" for e in etds))

    return dict(file=Path(path).name, kind=kind, doc=doc, amount=total, issue=issue, due=due, blocks=blocks,
                containers=containers, etds=etds, dest=" / ".join(dests) or None, flags=flags)


def remark_of(r):
    if not r["etds"]:
        return None
    return "ETD: " + " / ".join(f"{e:%d-%b-%Y}" for e in r["etds"])


def missing_fields(r):
    out = []
    if not r.get("doc"): out.append("Invoice no.")
    if not r.get("amount"): out.append("Amount")
    if not r.get("dest"): out.append("Destination")
    if not r.get("etds"): out.append("ETD")
    if not r.get("issue"): out.append("Issue date")
    if any(not b["fcr"] for b in r["blocks"]): out.append("FCR no.")
    n = sum(1 for b in r["blocks"] if not b["inv"])
    if n: out.append(f"INV NO# ({n} FCR)")
    return out


# ----------------------------------------------------------------------------- workbook reading
def list_sheets(xlsx):
    return load_workbook(xlsx, read_only=True).sheetnames


def _doc_key(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return str(int(v))
    s = str(v).strip()
    return s if re.fullmatch(r"(DN-)?\d{10}", s) else None


def existing_docs(wb):
    out = set()
    for ws in wb:
        for (v,) in ws.iter_rows(min_col=2, max_col=2, values_only=True):
            k = _doc_key(v)
            if k:
                out.add(k)
    return out


def parse_all(pdf_paths, xlsx_in):
    """-> (records to key, unreadable files, already keyed / duplicate uploads, FCR PDFs that matched no invoice).
    FCR PDFs (Forwarder's Cargo Receipt) fill the INV NO# of the invoice blocks with the same FCR number."""
    done = existing_docs(load_workbook(xlsx_in))
    recs, unknown, skipped, seen, fcr_docs = [], [], [], set(), []
    for p in sorted(pdf_paths, key=str):
        r = parse(p)
        if r["kind"] == "FCR":
            fcr_docs.append(r); continue
        if not r["doc"]:
            unknown.append(r); continue
        if r["doc"] in done or r["doc"] in seen:
            skipped.append(r); continue
        seen.add(r["doc"]); recs.append(r)
    recs.sort(key=_sort_key)

    inv_by_fcr, used = {}, set()
    for f in fcr_docs:
        if f["fcr"]:
            for x in f["inv"]:
                if x not in inv_by_fcr.setdefault(f["fcr"], []):
                    inv_by_fcr[f["fcr"]].append(x)
    for r in recs:
        for b in r["blocks"]:
            if b["fcr"] in inv_by_fcr:
                b["inv"] = list(inv_by_fcr[b["fcr"]])
                used.add(b["fcr"])
    unmatched = [f for f in fcr_docs if f["fcr"] not in used]
    return recs, unknown, skipped, unmatched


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


def _sort_key(r):
    d = str(r["doc"])
    return (1 if d.startswith("DN-") else 0, d)          # tax invoices first, then disbursement notes


def _blank(v):
    return v in (None, "")


def _read_groups(ws, tot):
    """Existing data block (rows 3..tot-1) -> list of invoice groups (keeps the sheet's own values)."""
    groups = []
    for r in range(3, tot):
        b = ws.cell(r, 2).value
        if not _blank(b):
            groups.append(dict(doc=b, dest=ws.cell(r, 8).value, remark=ws.cell(r, 9).value, containers=[], blocks=[],
                               start=r))
        if not groups:
            continue
        g = groups[-1]
        c = ws.cell(r, 3).value
        if not _blank(c) or not g["blocks"]:
            g["blocks"].append(dict(fcr=c, amount=ws.cell(r, 5).value, f=ws.cell(r, 6).value, g=ws.cell(r, 7).value,
                                    inv=[], nrows=0))
        blk = g["blocks"][-1]
        blk["nrows"] += 1
        d = ws.cell(r, 4).value
        if not _blank(d):
            blk["inv"].append(d)
        mval = ws.cell(r, 13).value
        if not _blank(mval):
            g["containers"].append(mval)
    return groups


def _new_group(r):
    blocks = []
    for b in r["blocks"]:
        blocks.append(dict(fcr=b["fcr"], amount=b["amount"], f=int(b["fcr_qty"]) or None,
                           g=int(b["clr_qty"]) or None, inv=list(b["inv"]), nrows=0))
    doc = r["doc"]
    return dict(doc=int(doc) if re.fullmatch(r"\d{10}", doc) else doc, dest=r["dest"], remark=remark_of(r),
                containers=list(r["containers"]), blocks=blocks)


def _rebuild(ws, new_recs, keep_existing, issue=None, cut_days=14):
    """Rewrite the data block (rows 3..TOTAL) of ws: existing groups (optional) + new groups."""
    tot_old = _total_row(ws) or (ws.max_row + 1)
    ds = {c: _snap(ws.cell(3, c)) for c in range(1, 14)}          # A..M from the first data row
    ts = {c: _snap(ws.cell(tot_old, c)) for c in range(1, 14)}
    h_data, h_tot = ws.row_dimensions[3].height, ws.row_dimensions[tot_old].height
    a_val, j_val = ws["A3"].value, ws["J3"].value
    signs = {c: ws[f"{c}3"].value for c in "KL"} if keep_existing else {}

    groups = _read_groups(ws, tot_old) if keep_existing else []
    groups += [_new_group(r) for r in new_recs]
    groups.sort(key=lambda g: (1 if str(g["doc"]).startswith("DN-") else 0))   # stable: keeps the sheet's own order

    # row counts
    for g in groups:
        for b in g["blocks"]:
            b["rows"] = max(b["nrows"], len(b["inv"]), 1)
        total = sum(b["rows"] for b in g["blocks"])
        extra = len(g["containers"]) - total
        if extra > 0:
            g["blocks"][-1]["rows"] += extra
        g["rows"] = sum(b["rows"] for b in g["blocks"])
    n = sum(g["rows"] for g in groups)
    first, last, tot_new = 3, 2 + n, 3 + n

    # clear the old data block
    for rng in [r for r in ws.merged_cells.ranges if r.min_row >= 3]:
        ws.unmerge_cells(str(rng))
    for r in range(3, max(tot_old, tot_new) + 1):
        for c in range(1, 14):
            cell = ws.cell(r, c)
            cell.value = None
            if r > tot_new:
                cell.style = "Normal"
        ws.row_dimensions[r].height = None

    # write
    for x in range(first, last + 1):
        for c in range(1, 14):
            _apply(ws.cell(x, c), ds[c])
        ws.row_dimensions[x].height = h_data
    row = first
    for g in groups:
        g0 = row
        ws.cell(g0, 2).value, ws.cell(g0, 8).value, ws.cell(g0, 9).value = g["doc"], g["dest"], g["remark"]
        for i, cont in enumerate(g["containers"]):
            ws.cell(g0 + i, 13).value = cont
        for b in g["blocks"]:
            b0 = row
            ws.cell(b0, 3).value, ws.cell(b0, 5).value = b["fcr"], b["amount"]
            ws.cell(b0, 6).value, ws.cell(b0, 7).value = b["f"], b["g"]
            for i in range(b["rows"]):
                ws.cell(b0 + i, 4).value = b["inv"][i] if i < len(b["inv"]) else None
            if b["rows"] > 1:
                for col in "CEFG":
                    ws.merge_cells(f"{col}{b0}:{col}{b0 + b['rows'] - 1}")
            row += b["rows"]
        if g["rows"] > 1:
            for col in "BHI":
                ws.merge_cells(f"{col}{g0}:{col}{g0 + g['rows'] - 1}")

    # total row
    for c in range(1, 14):
        _apply(ws.cell(tot_new, c), ts[c])
    ws.row_dimensions[tot_new].height = h_tot
    ws.cell(tot_new, 2).value = "TOTAL:"
    for col in "EFG":
        ws[f"{col}{tot_new}"] = f"=SUM({col}{first}:{col}{last})"

    # group cells: issue date / cut-off (keep the sheet's own, or build from the new invoices)
    if not a_val and issue:
        a_val = issue.strftime("%d/%m/%Y")
        j_val = f"REC: {issue:%d/%m/%Y}\nCUT: {issue + timedelta(days=cut_days):%d/%m/%Y}"
    ws.cell(first, 1).value, ws.cell(first, 10).value = a_val, j_val
    for col, val in signs.items():
        ws[f"{col}{first}"] = val
    if n > 1:
        for col in "AJKL":
            ws.merge_cells(f"{col}{first}:{col}{last}")
    ws.print_area = f"A1:L{tot_new}"
    return len(groups), n


def sheet_title_for(recs):
    """'ETD 15-16-17-Nov-2026' style, like the existing 'ETD 16-20-28-Sep-2026' (max 31 chars)."""
    etds = sorted({e for r in recs for e in r["etds"]})
    if not etds:
        return f"KEY {date.today():%d-%b-%Y}"
    by_month = {}
    for e in etds:
        by_month.setdefault((e.year, e.month), []).append(e)
    parts = ["-".join(str(e.day) for e in v) + f"-{v[0]:%b}" for _, v in sorted(by_month.items())]
    title = "ETD " + " & ".join(parts) + f"-{etds[-1]:%Y}"
    if len(title) > 31:                                   # too many dates -> first to last
        title = f"ETD {etds[0]:%d-%b} to {etds[-1]:%d-%b-%y}" if etds[0] != etds[-1] else f"ETD {etds[0]:%d-%b-%Y}"
    return title[:31]


def key_into_workbook(xlsx_in, recs, xlsx_out, mode="new", sheet_name=None, cut_days=14, prepare_date=None,
                      issue_date=None):
    """mode 'new'    : copy the first sheet's layout into a new sheet and key recs there.
       mode 'append' : add recs to sheet `sheet_name` (existing rows kept, tax invoices then DN order restored).
       Returns (sheet title, warnings)."""
    wb = load_workbook(xlsx_in)
    recs = [r for r in recs if r["doc"] and r["etds"] and r["issue"] and r["amount"] is not None and r["blocks"]]
    warns = []
    if mode == "append":
        ws = wb[sheet_name]
        a = ws["A3"].value
        issues = {r["issue"].strftime("%d/%m/%Y") for r in recs}
        if a and issues and str(a).strip() not in issues:
            warns.append(f"sheet issue date is {a} but these invoices are dated {', '.join(sorted(issues))}")
        _rebuild(ws, recs, keep_existing=True)
    else:
        tpl = wb.worksheets[0]
        title = (sheet_name or sheet_title_for(recs))[:31]
        base, k = title, 2
        while title in wb.sheetnames:
            title = f"{base[:28]} ({k})"; k += 1
        ws = wb.copy_worksheet(tpl)
        ws.title = title
        ws.freeze_panes = "A3"                      # template is frozen at A71 (whole table) - freeze the header only
        ws.sheet_properties.tabColor = copy(tpl.sheet_properties.tabColor)
        for col, dim in tpl.column_dimensions.items():
            ws.column_dimensions[col].width = dim.width
        ws["A3"].value = None
        issue = issue_date or (Counter(r["issue"] for r in recs).most_common(1)[0][0] if recs else date.today())
        _rebuild(ws, recs, keep_existing=False, issue=issue, cut_days=cut_days)
        ws["N2"] = (prepare_date or date.today()).strftime("%d/%m/%Y")
        ws["R2"] = None
        ws["S2"] = None
        if len({r["issue"] for r in recs}) > 1 and not issue_date:
            warns.append("invoices have different issue dates; the sheet shows the most common one")
    wb.save(xlsx_out)
    return ws.title, warns
