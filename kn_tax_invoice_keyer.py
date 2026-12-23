"""
KN (Kuehne + Nagel) Tax Invoice keyer
-------------------------------------
Reads KN invoice PDF bundles (Tax Invoice + Sales Invoice + FCR) and keys one row per
invoice into the "TAX INVOICE FROM KN FORWARDER" tracker workbook.

Usage:
    python kn_tax_invoice_keyer.py --pdf-dir ./pdfs --xlsx TAX_INV_KN_-_2026.xlsx --out TAX_INV_KN_keyed.xlsx
    (optional) --template-sheet "ETD  22-Nov-2026"   sheet used as the layout template
    (optional) --report review.csv                    write the review/flags report

Requires: pdfplumber, openpyxl
"""
import argparse, csv, re, sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Border, Alignment
from copy import copy

COUNTRIES = [
    "ITALY", "MEXICO", "ARGENTINA", "CHILE", "COLOMBIA", "CANADA", "BRAZIL", "PERU", "UNITED STATES",
    "USA", "UNITED KINGDOM", "GERMANY", "FRANCE", "SPAIN", "NETHERLANDS", "BELGIUM", "POLAND", "SWITZERLAND",
    "AUSTRIA", "SWEDEN", "DENMARK", "FINLAND", "NORWAY", "PORTUGAL", "CZECH REPUBLIC", "HUNGARY", "ROMANIA",
    "TURKEY", "RUSSIA", "UKRAINE", "JAPAN", "CHINA", "HONG KONG", "SOUTH KOREA", "TAIWAN", "VIETNAM",
    "THAILAND", "MALAYSIA", "SINGAPORE", "INDONESIA", "PHILIPPINES", "INDIA", "AUSTRALIA", "NEW ZEALAND",
    "SOUTH AFRICA", "UNITED ARAB EMIRATES", "UAE", "SAUDI ARABIA", "ISRAEL", "EGYPT", "URUGUAY", "PARAGUAY",
    "ECUADOR", "PANAMA", "COSTA RICA", "GUATEMALA", "IRELAND", "GREECE", "SLOVAKIA", "SLOVENIA", "CROATIA",
]

d_re = r"(\d{2})\.(\d{2})\.(\d{4})"


def pdate(s):
    d, m, y = map(int, re.fullmatch(d_re, s).groups())
    return date(y, m, d)


def read_pdf(path):
    """Return (full_text, consignee_lines) for a KN bundle."""
    texts, cons = [], []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            texts.append(t)
            if "SALES INVOICE" in t and "CONSIGNEE" in t and not cons:
                words = page.extract_words()
                c = next((w for w in words if w["text"] == "CONSIGNEE"), None)
                if c:
                    nxt = [w for w in words if w["text"] == "NOTIFY" and w["top"] > c["top"] + 5]
                    bottom = min((w["top"] for w in nxt), default=c["top"] + 90) - 2
                    crop = page.crop((c["x0"] - 4, c["top"] - 1, page.width, bottom))
                    cons = [l.strip() for l in (crop.extract_text() or "").splitlines() if l.strip()]
    return "\n".join(texts), cons


def country_from(lines):
    for line in reversed(lines):
        up = re.sub(r"[^A-Z ]", " ", line.upper())
        up = re.sub(r"\s+", " ", up).strip()
        for c in sorted(COUNTRIES, key=len, reverse=True):
            if up.endswith(c):
                return c, False
    return (lines[-1].upper() if lines else ""), True   # fallback -> needs review


US_STATES = set("AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY DC".split())
CA_PROV = set("AB BC MB NB NL NS NT NU ON PE QC SK YT".split())


def airport_country(txt):
    """'CHICAGO, IL' -> USA ; 'TORONTO, ON' -> CANADA ; 'FRANKFURT, GERMANY' -> GERMANY."""
    m = re.search(r",\s*([A-Z]{2})\s*$", txt.strip().upper())
    if m:
        if m.group(1) in US_STATES: return "USA", False
        if m.group(1) in CA_PROV: return "CANADA", False
    c, unsure = country_from([txt])
    return (None, True) if unsure else (c, False)


def parse(path):
    text, cons = read_pdf(path)
    flags = []
    g = lambda pat, flags_=0: (re.search(pat, text, flags_) or [None, None])[1]

    pti = g(r"Invoice No\.\s*(PTI\d+)")
    m = re.search(r"INVOICE NO\. / DATE\s+PNH\d+\s+(\d{2}\.\d{2}\.\d{4})", text)
    issue = pdate(m.group(1)) if m else None
    m = re.search(r"DUE DATE\s+(\d{2}\.\d{2}\.\d{4})", text)
    due = pdate(m.group(1)) if m else None
    # label and value can sit on separate lines: "P. OF LOADING ETD/ATD" then ": SIHANOUKVILLE : 06.11.2026"
    mode = "AIR" if re.search(r"DEST\. AIRPORT", text) else "SEA"
    m = (re.search(r"ETD/ATD\s*:\s*(\d{2}\.\d{2}\.\d{4})", text)
         or re.search(r"ETD/ATD[^\n]*\n[^\n]*?(\d{2}\.\d{2}\.\d{4})", text))
    if not m and mode == "AIR":
        m = re.search(r"FLIGHT DATE\s*:\s*(\d{2}\.\d{2}\.\d{4})", text)
    etd = pdate(m.group(1)) if m else None
    m = re.search(r"(?:INVOICE TOTAL|TOTAL DUE)\s+USD\s+([\d,]+\.\d{2})", text)
    total = float(m.group(1).replace(",", "")) if m else None

    # charge lines: NAME  amount  vat-code   (code 1 = 10% VAT, O = out of scope)
    charges = []
    for name, amt, code in re.findall(r"^([A-Z][A-Z \-\(\)&/]+?)\s+(\d[\d,]*\.\d{2})\s+([1O0])\s*$", text, re.M):
        charges.append((name.strip(), float(amt.replace(",", "")), code))
    names = [c[0] for c in charges]
    fcr = int(any(n == "FCR FEE" for n in names))
    clearance = int(any(n in ("EXPORT PROCESSING FEE", "CUSTOMS SERVICE FEE EXPORT") for n in names))

    # cross-check: 10% VAT lines * 1.1 + out-of-scope lines == invoice total
    calc = round(sum(a * 1.1 for _, a, c in charges if c == "1") + sum(a for _, a, c in charges if c != "1"), 2)
    if total is None or not charges or abs(calc - total) > 0.03:
        flags.append(f"charge lines read ({calc:,.2f}) do not add up to invoice total ({total}); "
                     "amount is taken from the invoice total - please verify")

    # adidas invoice no(s) from FCR attachment
    invs = []
    for x in re.findall(r"INV\.?\s*NO\.?\s*:?\s*(C\d{6})", text):
        if x not in invs:
            invs.append(x)
    if not invs:
        flags.append("no INV NO# found (no FCR page / FCR does not state invoice no.)")

    country, unsure = country_from(cons)
    if mode == "AIR":   # air: final destination = destination airport (consignee may be a 3PL elsewhere)
        m = re.search(r"DEST\. AIRPORT\s*:\s*([^\n]+?)\s*$", text, re.M)
        if m:
            ac, unsure_a = airport_country(m.group(1))
            if ac:
                country, unsure = ac, False
    if unsure or not country:
        flags.append("destination not recognised - check")
    if not pti: flags.append("PTI number not found")
    if not (issue and due and etd): flags.append("date missing (issue/due/ETD)")

    return dict(mode=mode, file=Path(path).name, pti=pti, amount=total, inv=" / ".join(invs), fcr=fcr,
                clearance=clearance, dest=country, etd=etd, issue=issue, due=due, flags=flags)


def cut_date(due):
    """Payment cut-off = KN due date, moved back to Friday if it falls on a weekend."""
    while due.weekday() >= 5:
        due -= timedelta(days=1)
    return due


def existing_ptis(wb):
    out = set()
    for ws in wb:
        for row in ws.iter_rows(min_col=2, max_col=2, values_only=True):
            if isinstance(row[0], str) and row[0].startswith("PTI"):
                out.add(row[0])
    return out


def build_sheet(wb, tpl, title, rows, key_date):
    ws = wb.copy_worksheet(tpl)
    ws.title = title[:31]
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    # remember template styles
    data_style = {c.column_letter: c for c in tpl[3][:12]}
    tot_style = {c.column_letter: c for c in tpl[30][:12]}
    h_data, h_tot = tpl.row_dimensions[3].height, tpl.row_dimensions[30].height
    for r in range(3, 42):
        for c in ws[r][:12]:
            c.value = None
            c.style = "Normal"
        ws.row_dimensions[r].height = None
    def put_style(cell, src):
        cell.font, cell.border, cell.fill = copy(src.font), copy(src.border), copy(src.fill)
        cell.alignment, cell.number_format, cell.protection = copy(src.alignment), src.number_format, copy(src.protection)
    n = len(rows)
    for i, r in enumerate(rows):
        x = 3 + i
        for col, src in data_style.items():
            put_style(ws[f"{col}{x}"], src)
        ws.row_dimensions[x].height = h_data
        ws[f"B{x}"], ws[f"C{x}"], ws[f"D{x}"] = r["pti"], r["amount"], r["inv"] or None
        ws[f"B{x}"].number_format = "General"
        ws[f"E{x}"], ws[f"F{x}"] = (1 if r["fcr"] else None), (1 if r["clearance"] else None)
        ws[f"G{x}"] = r["dest"]
        ws[f"H{x}"] = "ETD: " + r["etd"].strftime("%d-%b-%Y")
        ws[f"H{x}"].number_format = "General"
    first, last, tot = 3, 2 + n, 3 + n
    for col, src in tot_style.items():
        put_style(ws[f"{col}{tot}"], src)
    ws.row_dimensions[tot].height = h_tot
    ws[f"B{tot}"] = "TOTAL:"
    ws[f"C{tot}"] = f"=SUM(C{first}:C{last})"
    ws[f"E{tot}"] = f"=SUM(E{first}:E{last})"
    ws[f"F{tot}"] = f"=SUM(F{first}:F{last})"
    # group-level (merged) cells
    issue = rows[0]["issue"]
    cuts = [cut_date(r["due"]) for r in rows if r["due"]]
    cut = f"{max(cuts):%d/%m/%Y}" if cuts else ""      # no due date read -> leave blank
    ws[f"A{first}"] = datetime(issue.year, issue.month, issue.day)
    ws[f"I{first}"] = f"REC: {key_date:%d/%m/%Y}\nCUT: {cut}"
    ws[f"I{first}"].number_format = "General"
    ws[f"I{first}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if n > 1:
        for col in "AIJK":
            ws.merge_cells(f"{col}{first}:{col}{last}")
    ws["M2"] = f"{key_date:%d/%m/%Y}"
    ws["Q2"] = None
    ws["R2"] = None
    ws.freeze_panes = tpl.freeze_panes
    for cf in tpl.conditional_formatting:          # duplicate-INV highlight on column D
        for rule in cf.rules:
            ws.conditional_formatting.add(str(cf.sqref), rule)
    return ws


def missing_fields(r):
    """Fields the tracker needs that could not be read (FCR/CLEARANCE blanks are legitimate, not 'missing')."""
    out = []
    if not r.get("inv"): out.append("INV NO#")
    if not r.get("amount"): out.append("Amount")
    if not r.get("dest"): out.append("Destination")
    if not r.get("etd"): out.append("ETD")
    if not r.get("issue"): out.append("Issue date")
    return out


def parse_all(pdf_paths, xlsx_in):
    """Parse PDFs; split into new records and ones already in the workbook / duplicates."""
    done = existing_ptis(load_workbook(xlsx_in))
    recs, skipped, seen = [], [], set()
    for p in sorted(pdf_paths, key=lambda x: str(x)):
        r = parse(p)
        if r["pti"] and (r["pti"] in done or r["pti"] in seen):   # no PTI is not a duplicate
            skipped.append(r); continue
        seen.add(r["pti"]); recs.append(r)
    return recs, skipped


def write_workbook(xlsx_in, recs, xlsx_out, template_sheet=None):
    """Key records into a copy of the workbook (one sheet per issue date, as the template merges issue/REC/CUT)."""
    wb = load_workbook(xlsx_in)
    tpl = wb[template_sheet] if template_sheet else wb.worksheets[0]
    groups = defaultdict(list)
    for r in recs:
        if r["issue"] and r["etd"] and r["pti"]:
            groups[r["issue"]].append(r)
    titles = []
    for issue in sorted(groups):
        rows = sorted(groups[issue], key=lambda r: r["pti"])
        main_etd = max(set(r["etd"] for r in rows), key=[r["etd"] for r in rows].count)
        title = f"ETD {main_etd:%d-%b-%Y}"
        if title in wb.sheetnames:
            title = f"{title} (issued {issue:%d-%m})"
        build_sheet(wb, tpl, title, rows, key_date=issue)
        titles.append(title)
    wb.save(xlsx_out)
    return titles


def run(pdf_paths, xlsx_in, xlsx_out, template_sheet=None):
    """Parse PDFs and key them into a copy of the workbook. Returns (new_records, skipped_records, sheet_titles)."""
    recs, skipped = parse_all(pdf_paths, xlsx_in)
    return recs, skipped, write_workbook(xlsx_in, recs, xlsx_out, template_sheet)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf-dir", required=True)
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template-sheet", default=None)
    ap.add_argument("--report", default=None)
    a = ap.parse_args()
    recs, skipped, titles = run(sorted(Path(a.pdf_dir).glob("*.pdf")), a.xlsx, a.out, a.template_sheet)
    for t in titles:
        print("sheet:", t)
    if a.report:
        with open(a.report, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["file", "PTI", "amount", "INV NO", "FCR", "CLEARANCE", "dest", "ETD", "issue", "due", "flags"])
            for r in recs + skipped:
                w.writerow([r["file"], r["pti"], r["amount"], r["inv"], r["fcr"], r["clearance"], r["dest"],
                            r["etd"], r["issue"], r["due"], "; ".join(r["flags"]) or ("already in workbook" if r in skipped else "")])
    for r in recs:
        print(r["pti"], r["amount"], r["inv"] or "-", r["fcr"], r["clearance"], r["dest"], r["etd"], "FLAGS:" + "; ".join(r["flags"]) if r["flags"] else "")
    for r in skipped:
        print("skipped (already keyed):", r["pti"])


if __name__ == "__main__":
    sys.exit(main())
