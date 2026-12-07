"""
gst2tally.py - Import GSTR-2B / GSTR-2A (JSON or Excel from GST portal) and post
purchase vouchers (B2B invoices) and debit notes (supplier credit notes)
into Tally Prime / Tally ERP 9 through Tally's local XML server.

Works fully offline: the only network call is to Tally on your own PC
(http://localhost:9000). Standard library + openpyxl (for the review sheet).

USAGE
  1. Preview only (no posting) - creates Review.xlsx and Vouchers.xml:
        python gst2tally.py returns.json        (or GSTR2B.xlsx / Purchase_Template.xlsx)
  2. Post to Tally after checking the review sheet:
        python gst2tally.py returns.json --post
  Options:
        --config config.json      ledger mapping / company settings
        --partymap party_map.csv  GSTIN -> existing Tally ledger name
        --date 30-11-2026         book all vouchers on one date (invoice date kept as reference)

TALLY SETUP (one time)
  Tally Prime: F1 Help > Settings > Connectivity > Client/Server configuration
    TallyPrime acts as : Both     Port : 9000
  Open the company in Tally before running with --post.
"""

import argparse
import csv
import json
import os
import re
import sys
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime
from xml.sax.saxutils import escape

STATE_CODES = {
    "01": "Jammu & Kashmir", "02": "Himachal Pradesh", "03": "Punjab",
    "04": "Chandigarh", "05": "Uttarakhand", "06": "Haryana", "07": "Delhi",
    "08": "Rajasthan", "09": "Uttar Pradesh", "10": "Bihar", "11": "Sikkim",
    "12": "Arunachal Pradesh", "13": "Nagaland", "14": "Manipur",
    "15": "Mizoram", "16": "Tripura", "17": "Meghalaya", "18": "Assam",
    "19": "West Bengal", "20": "Jharkhand", "21": "Odisha",
    "22": "Chhattisgarh", "23": "Madhya Pradesh", "24": "Gujarat",
    "26": "Dadra & Nagar Haveli and Daman & Diu", "27": "Maharashtra",
    "29": "Karnataka", "30": "Goa", "31": "Lakshadweep", "32": "Kerala",
    "33": "Tamil Nadu", "34": "Puducherry", "35": "Andaman & Nicobar Islands",
    "36": "Telangana", "37": "Andhra Pradesh", "38": "Ladakh",
}

# Folder where the program (gst2tally.py or GST2Tally.exe) is kept.
# Settings, client files and logs are looked up here, not in the current folder.
APP_DIR = os.path.dirname(os.path.abspath(
    sys.executable if getattr(sys, "frozen", False) else __file__))
CLIENTS_DIR = os.path.join(APP_DIR, "clients")
LOG_DIR = os.path.join(APP_DIR, "logs")


def posted_log_path(cfg):
    """One duplicate-check log per Tally company."""
    safe = re.sub(r"[^A-Za-z0-9]+", "_", cfg["company_name"]).strip("_") or "company"
    return os.path.join(LOG_DIR, f"posted_{safe}.json")


def ask(prompt):
    try:
        return input(prompt).strip().strip('"').strip()
    except EOFError:
        return ""


DEFAULTS_FILE = os.path.join(APP_DIR, "Default_Settings.json")


def _read_json(path):
    with open(path, encoding="utf-8-sig") as f:
        return json.load(f)


def find_client_file(company):
    """clients/<company>.json, or a client file whose company_name is this company."""
    if not company or not os.path.isdir(CLIENTS_DIR):
        return None
    want = company.strip().lower()
    for f in sorted(os.listdir(CLIENTS_DIR)):
        if not f.lower().endswith(".json"):
            continue
        path = os.path.join(CLIENTS_DIR, f)
        if f[:-5].strip().lower() == want:
            return path
        try:
            if str(_read_json(path).get("company_name", "")).strip().lower() == want:
                return path
        except (OSError, ValueError):
            pass
    return None


def load_settings(company, config_arg=None):
    """Office-wide Default_Settings.json, then the client's own file (if any) on top.
    A client file only needs the settings that differ for that client."""
    if config_arg:
        cfg = _read_json(config_arg)
        if company:
            cfg["company_name"] = company
        return cfg, [os.path.basename(config_arg)], config_arg
    if not os.path.exists(DEFAULTS_FILE):
        sys.exit(f"Default_Settings.json not found in {APP_DIR}")
    cfg, used = _read_json(DEFAULTS_FILE), ["Default_Settings.json"]
    own = find_client_file(company)
    if own:
        for k, v in _read_json(own).items():
            if not k.startswith("_"):
                cfg[k] = v
        used.append("clients\\" + os.path.basename(own))
    cfg["company_name"] = company or ""
    return cfg, used, own


def pick_company(open_cos, wanted, interactive):
    """Use the company open in Tally; ask if several are open."""
    if wanted:
        for n in open_cos:
            if n.lower() == wanted.strip().lower():
                return n
        sys.exit(f"Company '{wanted}' is not open in Tally. Open now: {', '.join(open_cos) or 'none'}")
    if len(open_cos) == 1:
        return open_cos[0]
    if not interactive:
        sys.exit("Several companies are open in Tally - use --company to choose one.")
    print("\nCompanies open in Tally:")
    for i, n in enumerate(open_cos, 1):
        print(f"  {i:>2}. {n}")
    while True:
        c = ask("Post into which company? Number: ")
        if c.isdigit() and 1 <= int(c) <= len(open_cos):
            return open_cos[int(c) - 1]
        print("  Not in the list, try again.")


GSTIN_RE = re.compile(r"\d{2}[A-Z]{5}\d{4}[A-Z][0-9A-Z]Z[0-9A-Z]")


def file_owner(path):
    """(GSTIN, name) of the taxpayer whose GST file this is, if the file says so."""
    gstin, trade, legal = "", "", ""
    try:
        if path.lower().endswith(".json"):
            with open(path, encoding="utf-8-sig") as f:
                raw = json.load(f)
            gstin = str(raw.get("data", raw).get("gstin", "") or raw.get("gstin", ""))
        elif path.lower().endswith((".xlsx", ".xlsm")):
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb.worksheets[0]
            for row in ws.iter_rows(min_row=1, max_row=8, values_only=True):
                cells = [c for c in row if c not in (None, "")]
                for i, c in enumerate(cells[:-1]):
                    lab = _clean(c)
                    if "gstin" in lab and not gstin:
                        gstin = str(cells[i + 1]).strip()
                    elif lab.startswith("trade name") and not trade:
                        trade = str(cells[i + 1]).strip()
                    elif lab.startswith("legal name") and not legal:
                        legal = str(cells[i + 1]).strip()
            wb.close()
    except Exception:
        pass
    if not GSTIN_RE.fullmatch(gstin or ""):
        m = GSTIN_RE.search(os.path.basename(path).upper())
        gstin = m.group(0) if m else ""
    return gstin, [n for n in (trade, legal) if n]     # names: trade name first


def names_look_different(a, b):
    """True if two names share no real word (e.g. 'Parthavi Enterprises' vs 'Mohan Traders')."""
    stop = {"enterprises", "enterprise", "traders", "trading", "private", "limited", "company",
            "dummy", "test", "copy", "and", "the", "pvt", "ltd", "llp"}
    wa = {w for w in re.findall(r"[a-z]{3,}", a.lower()) if w not in stop}
    wb_ = {w for w in re.findall(r"[a-z]{3,}", b.lower()) if w not in stop}
    return bool(wa and wb_ and not (wa & wb_))


def _period_key(p):
    try:
        return datetime.strptime(p, "%b-%y")
    except ValueError:
        return datetime.max


def pick_periods(docs, wanted, interactive):
    """A 2A Excel can hold a whole year: let the user import one month at a time."""
    counts = {}
    for d in docs:
        counts[d.get("period", "")] = counts.get(d.get("period", ""), 0) + 1
    periods = sorted((p for p in counts if p), key=_period_key)
    if len(periods) < 2:
        return docs
    if wanted:
        chosen = {w.strip().replace(" ", "").lower() for w in wanted.split(",")}
    elif interactive:
        print("\nThis file has several return periods:")
        for i, p in enumerate(periods, 1):
            print(f"  {i:>2}. {p:<8} {counts[p]:>5} documents")
        c = ask("Which period? Number (e.g. 8), several (7,8), or Enter for ALL: ")
        if not c:
            return docs
        chosen = set()
        for part in c.replace(" ", "").split(","):
            if part.isdigit() and 1 <= int(part) <= len(periods):
                chosen.add(periods[int(part) - 1].lower())
            elif part:
                chosen.add(part.lower())
    else:
        return docs
    out = [d for d in docs if d.get("period", "").lower() in chosen]
    print(f"Selected period(s): {', '.join(sorted(chosen))}  ->  {len(out)} documents")
    if not out:
        sys.exit("No documents for that period.")
    return out


def default_partymap(config_path):
    """clients/ABC Traders.json -> clients/ABC Traders_party_map.csv, else party_map.csv"""
    own = os.path.splitext(config_path)[0] + "_party_map.csv"
    return own if os.path.exists(own) else os.path.join(APP_DIR, "party_map.csv")


# --------------------------------------------------------------------------
# 1. READ THE RETURN (GSTR-2B or GSTR-2A JSON)
# --------------------------------------------------------------------------
def num(x):
    try:
        return round(float(x or 0), 2)
    except (TypeError, ValueError):
        return 0.0


def load_return(path, cfg=None):
    """Return a flat list of documents in one common format."""
    if path.lower().endswith((".xlsx", ".xlsm")):
        return load_excel(path, cfg or {})
    if path.lower().endswith(".xls"):
        sys.exit("Old .xls format: open it in Excel and Save As .xlsx first.")
    with open(path, encoding="utf-8-sig") as f:
        raw = json.load(f)

    docs = []
    # ---- GSTR-2B: {"data": {"docdata": {"b2b": [...], "cdnr": [...]}}}
    data = raw.get("data", raw)
    if "docdata" in data:
        dd = data["docdata"]
        for sup in dd.get("b2b", []):
            for inv in sup.get("inv", []):
                docs.append(_doc_2b(sup, inv, inv.get("inum"), "INV"))
        for sup in dd.get("cdnr", []):
            for nt in sup.get("nt", []):
                kind = "CN" if nt.get("typ", "C") == "C" else "DN"
                docs.append(_doc_2b(sup, nt, nt.get("ntnum"), kind))
        return docs, "GSTR-2B"

    # ---- GSTR-2A: {"b2b": [{"ctin":..,"inv":[{"itms":[{"itm_det":{}}]}]}]}
    if "b2b" in raw or "cdn" in raw:
        for sup in raw.get("b2b", []):
            for inv in sup.get("inv", []):
                docs.append(_doc_2a(sup, inv, inv.get("inum"), inv.get("idt"), "INV"))
        for sup in raw.get("cdn", []):
            for nt in sup.get("nt", []):
                kind = "CN" if nt.get("ntty", "C") == "C" else "DN"
                docs.append(_doc_2a(sup, nt, nt.get("nt_num"), nt.get("nt_dt"), kind))
        return docs, "GSTR-2A"

    sys.exit("Could not recognise the file. Use the JSON downloaded from the GST portal.")


def _doc_2b(sup, d, number, kind):
    items = [{
        "rate": num(i.get("rt")), "taxable": num(i.get("txval")),
        "igst": num(i.get("igst")), "cgst": num(i.get("cgst")),
        "sgst": num(i.get("sgst")), "cess": num(i.get("cess")),
    } for i in d.get("items", [])]
    return {
        "kind": kind, "gstin": sup.get("ctin", ""), "name": sup.get("trdnm", ""),
        "number": str(number), "date": d.get("dt", ""), "value": num(d.get("val")),
        "pos": d.get("pos", ""), "rcm": d.get("rev", "N") == "Y",
        "itc_available": d.get("itcavl", "Y") != "N", "items": items,
    }


def _doc_2a(sup, d, number, date, kind):
    items = []
    for it in d.get("itms", []):
        det = it.get("itm_det", {})
        items.append({
            "rate": num(det.get("rt")), "taxable": num(det.get("txval")),
            "igst": num(det.get("iamt")), "cgst": num(det.get("camt")),
            "sgst": num(det.get("samt")), "cess": num(det.get("csamt")),
        })
    return {
        "kind": kind, "gstin": sup.get("ctin", ""), "name": sup.get("ctin", ""),
        "number": str(number), "date": date or "", "value": num(d.get("val")),
        "pos": d.get("pos", ""), "rcm": d.get("rchrg", "N") == "Y",
        "itc_available": True, "items": items,
    }


# ---- EXCEL: GST portal GSTR-2B / GSTR-2A Excel, or the simple template ----
# Columns are found by words in the header, so the order and the exact
# header row on the portal download do not matter.
FIELD_WORDS = [            # (field, words that must all appear, words that must not)
    ("gstin",   ["gstin"],               []),
    ("name",    ["trade"],               []),
    ("name",    ["supplier", "name"],    ["gstin"]),
    ("name",    ["legal", "name"],       []),
    ("notetype", ["note", "type"],       []),
    ("number",  ["invoice", "number"],   []),
    ("number",  ["invoice", "no"],       []),
    ("number",  ["note", "number"],      []),
    ("number",  ["note", "no"],          []),
    ("date",    ["invoice", "date"],     []),
    ("date",    ["note", "date"],        []),
    ("value",   ["invoice", "value"],    []),
    ("value",   ["note", "value"],       []),
    ("pos",     ["place", "supply"],     []),
    ("rcm",     ["reverse", "charge"],   []),
    ("taxable", ["taxable"],             []),
    ("rate",    ["rate"],                ["applicable"]),
    ("igst",    ["integrated"],          []),
    ("igst",    ["igst"],                []),
    ("cgst",    ["central"],             []),
    ("cgst",    ["cgst"],                []),
    ("sgst",    ["state"],               ["place"]),
    ("sgst",    ["sgst"],                []),
    ("cess",    ["cess"],                []),
    ("itc",     ["itc", "avail"],        []),
    ("filed",   ["gstr", "1", "filing", "status"], []),
    ("period",  ["period"],              ["filing", "tax", "original", "amended"]),
]

CN_SHEET_WORDS = ("cdn", "credit", "note")
STD_RATES = [0, 0.1, 0.25, 1, 1.5, 3, 5, 6, 7.5, 12, 18, 28, 40]


def _has(word, text):
    """Word match at a word start ('avail' matches 'availability');
    short words must match whole ('rate' must not match 'integrated')."""
    end = r"\b" if word in ("no", "rate", "name") else ""
    return re.search(r"\b" + re.escape(word) + end, text) is not None


def _clean(v):
    return " ".join(str(v or "").replace("\n", " ").lower().split())


def _find_columns(rows):
    """Find the header row(s); return (first_data_row_index, {field: col})."""
    for i, row in enumerate(rows[:20]):
        if not any("gstin" in _clean(c) for c in row):
            continue
        # combine this row with the next one (portal uses 2-row merged headers)
        nxt = rows[i + 1] if i + 1 < len(rows) else []
        top, heads = "", []
        for c in range(max(len(row), len(nxt))):
            a = _clean(row[c]) if c < len(row) else ""
            b = _clean(nxt[c]) if c < len(nxt) else ""
            top = a or top
            heads.append(f"{top} {b}".strip() if b else a)
        two_rows = any(_clean(x) for x in nxt) and not any(
            isinstance(x, (int, float)) for x in nxt if x is not None)
        if not two_rows:
            heads = [_clean(x) for x in row]
        cols = {}
        for field, must, mustnot in FIELD_WORDS:
            if field in cols:
                continue
            for c, h in enumerate(heads):
                if c in cols.values():
                    continue
                if all(_has(w, h) for w in must) and not any(_has(w, h) for w in mustnot):
                    cols[field] = c
                    break
        return i + (2 if two_rows else 1), cols
    return None, {}


def _excel_date(v):
    if isinstance(v, datetime):
        return v.strftime("%d-%m-%Y")
    s = str(v or "").strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s.split(" ")[0], fmt).strftime("%d-%m-%Y")
        except ValueError:
            pass
    return s


def _yes(v, default):
    s = _clean(v)
    if not s:
        return default
    return s[0] == "y"


def infer_rate(taxable, tax):
    """2B Excel has no rate column: work it out from tax / taxable value."""
    if not taxable:
        return 0.0
    r = tax / taxable * 100
    best = min(STD_RATES, key=lambda s: abs(s - r))
    return best if abs(best - r) <= 0.05 else round(r, 2)   # non-standard -> CHECK


def load_excel(path, cfg):
    from openpyxl import load_workbook
    # Full mode, not read_only: GST portal files record a wrong sheet size and
    # read_only mode then stops after the header rows.
    wb = load_workbook(path, data_only=True)
    docs, used = {}, []
    for ws in wb.worksheets:
        title = ws.title.lower()
        short = title.replace("-", "").replace(" ", "")
        if any(w in title for w in ("summary", "read me", "readme", "isd", "impg", "amend", "eco")) \
                or (short.startswith(("b2b", "cdn")) and short.endswith("a")):
            continue   # amendment / other sections: handle manually
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        start, cols = _find_columns(rows)
        need = {"gstin", "number", "taxable"}
        if start is None or not need <= cols.keys():
            continue
        used.append(ws.title)
        is_cn_sheet = any(w in title for w in CN_SHEET_WORDS)
        g = lambda r, f: r[cols[f]] if f in cols and cols[f] < len(r) else None
        for r in rows[start:]:
            gstin = str(g(r, "gstin") or "").strip().upper()
            if len(gstin) != 15:
                continue          # blank / total / sub-heading rows
            kind = "INV"
            nt = _clean(g(r, "notetype"))
            if is_cn_sheet or nt:
                kind = "DN" if nt.startswith("d") else "CN"
            number = g(r, "number")
            if isinstance(number, float) and number.is_integer():
                number = int(number)
            number = str(number or "").strip()
            key = (gstin, kind, number)
            d = docs.get(key)
            if not d:
                d = docs[key] = {
                    "kind": kind, "gstin": gstin,
                    "name": str(g(r, "name") or gstin).strip(),
                    "number": number, "date": _excel_date(g(r, "date")),
                    "value": abs(num(g(r, "value"))), "pos": str(g(r, "pos") or ""),
                    "period": re.sub(r"\s+", "", str(g(r, "period") or "")),
                    "not_filed": "filed" in cols and _clean(g(r, "filed")).startswith("n"),
                    "rcm": _yes(g(r, "rcm"), False),
                    "itc_available": _yes(g(r, "itc"), True), "items": [],
                }
            # 2A Excel shows credit / debit notes as negative figures: use the size only
            item = {k: abs(num(g(r, k))) for k in ("taxable", "igst", "cgst", "sgst", "cess")}
            if "rate" in cols and g(r, "rate") not in (None, ""):
                item["rate"] = num(g(r, "rate"))
            else:
                item["rate"] = infer_rate(item["taxable"],
                                          item["igst"] + item["cgst"] + item["sgst"])
            d["items"].append(item)
    if not docs:
        sys.exit("No invoice rows found in the Excel. The sheet needs columns for at least "
                 "GSTIN, Invoice number and Taxable value (see Purchase_Template.xlsx).")
    print(f"Excel sheets read: {', '.join(used)}")
    return list(docs.values()), "Excel"


# --------------------------------------------------------------------------
# 2. TALLY COMMUNICATION
# --------------------------------------------------------------------------
def tally_post(cfg, xml_text, timeout=60):
    req = urllib.request.Request(
        cfg["tally_url"], data=xml_text.encode("utf-8"),
        headers={"Content-Type": "text/xml; charset=utf-8"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8", errors="replace")


def fetch_open_companies(cfg, timeout=10):
    """Names of the companies currently open in Tally (safe, light request)."""
    req = """<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>
<TYPE>Collection</TYPE><ID>GST2TallyCompanies</ID></HEADER><BODY><DESC>
<STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT></STATICVARIABLES>
<TDL><TDLMESSAGE><COLLECTION NAME="GST2TallyCompanies" ISMODIFY="No">
<TYPE>Company</TYPE><FETCH>NAME</FETCH></COLLECTION></TDLMESSAGE></TDL>
</DESC></BODY></ENVELOPE>"""
    root = ET.fromstring(tally_post(cfg, req, timeout))
    names = []
    for c in root.iter("COMPANY"):
        n = c.get("NAME") or c.findtext("NAME") or ""
        if n.strip():
            names.append(n.strip())
    return names


def connect_tally(cfg, timeout):
    """Check Tally is running and the client's company is open.
    Returns (ok, message). Matching ignores capital/small letters."""
    try:
        open_cos = fetch_open_companies(cfg, timeout)
    except Exception as e:
        return False, (f"Tally is not reachable at {cfg['tally_url']} ({e}).\n"
                       "Open Tally and check F1 > Settings > Connectivity: acts as Both, port 9000.")
    want = cfg["company_name"].strip().lower()
    for n in open_cos:
        if n.lower() == want:
            cfg["company_name"] = n          # use Tally's exact spelling
            return True, ""
    shown = "\n".join(f"   - {n}" for n in open_cos) or "   (none)"
    return False, (f"Company '{cfg['company_name']}' is not open in Tally.\n"
                   f"Companies open now:\n{shown}\n"
                   "Open the right company in Tally, or correct company_name in the client "
                   "settings file.")


def fetch_tally_ledgers(cfg, timeout=60):
    """Return {ledger_name_lower: name} and {gstin: name} from the open company."""
    req = f"""<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>
<TYPE>Collection</TYPE><ID>GST2TallyLedgers</ID></HEADER><BODY><DESC>
<STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>
<SVCURRENTCOMPANY>{escape(cfg['company_name'])}</SVCURRENTCOMPANY></STATICVARIABLES>
<TDL><TDLMESSAGE><COLLECTION NAME="GST2TallyLedgers" ISMODIFY="No">
<TYPE>Ledger</TYPE><FETCH>NAME,PARTYGSTIN</FETCH>
</COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"""
    root = ET.fromstring(tally_post(cfg, req, timeout))
    by_name, by_gstin = {}, {}
    for led in root.iter("LEDGER"):
        name = led.get("NAME") or (led.findtext("NAME") or "")
        if not name:
            continue
        by_name[name.lower()] = name
        g = (led.findtext("PARTYGSTIN") or "").strip().upper()
        if g:
            by_gstin[g] = name
    return by_name, by_gstin


def fetch_tally_bills(cfg, from_date="20170701", to_date="20991231"):
    """Set of (party ledger, supplier invoice no.) already in Tally's Purchase /
    Debit Note vouchers - catches entries made on any PC, or entered by hand."""
    req = f"""<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST>
<TYPE>Collection</TYPE><ID>GST2TallyBills</ID></HEADER><BODY><DESC>
<STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>
<SVCURRENTCOMPANY>{escape(cfg['company_name'])}</SVCURRENTCOMPANY>
<SVFROMDATE>{from_date}</SVFROMDATE><SVTODATE>{to_date}</SVTODATE></STATICVARIABLES>
<TDL><TDLMESSAGE><COLLECTION NAME="GST2TallyBills" ISMODIFY="No">
<TYPE>Voucher</TYPE><FETCH>REFERENCE,PARTYLEDGERNAME,VOUCHERTYPENAME</FETCH>
</COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"""
    root = ET.fromstring(tally_post(cfg, req))
    bills = set()
    for v in root.iter("VOUCHER"):
        ref = (v.findtext("REFERENCE") or "").strip().upper()
        party = (v.findtext("PARTYLEDGERNAME") or "").strip().lower()
        if ref and party:
            bills.add((party, ref))
    return bills


def parse_response(resp):
    try:
        root = ET.fromstring(resp)
    except ET.ParseError:
        return {"created": 0, "altered": 0, "errors": 1, "msg": resp[:300]}
    g = lambda t: int(root.findtext(f".//{t}") or 0)
    msgs = [e.text for e in root.iter("LINEERROR") if e.text]
    return {"created": g("CREATED"), "altered": g("ALTERED"),
            "errors": g("ERRORS"), "msg": " | ".join(msgs)}


def envelope(cfg, report, body):
    return f"""<ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER>
<BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>{report}</REPORTNAME>
<STATICVARIABLES><SVCURRENTCOMPANY>{escape(cfg['company_name'])}</SVCURRENTCOMPANY>
</STATICVARIABLES></REQUESTDESC><REQUESTDATA>
{body}
</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"""


# --------------------------------------------------------------------------
# 3. BUILD XML
# --------------------------------------------------------------------------
def party_ledger_xml(cfg, name, gstin):
    state = STATE_CODES.get(gstin[:2], "")
    if cfg.get("tally_prime_3_plus"):
        gst = f"""<LEDGSTREGDETAILS.LIST>
  <APPLICABLEFROM>20170701</APPLICABLEFROM>
  <GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>
  <STATE>{escape(state)}</STATE><GSTIN>{gstin}</GSTIN>
</LEDGSTREGDETAILS.LIST>
<LEDMAILINGDETAILS.LIST><APPLICABLEFROM>20170701</APPLICABLEFROM>
  <MAILINGNAME>{escape(name)}</MAILINGNAME><STATE>{escape(state)}</STATE>
  <COUNTRY>India</COUNTRY></LEDMAILINGDETAILS.LIST>"""
    else:  # Tally ERP 9 / TallyPrime 1.x-2.x
        gst = f"""<PARTYGSTIN>{gstin}</PARTYGSTIN>
<GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>
<LEDSTATENAME>{escape(state)}</LEDSTATENAME><COUNTRYNAME>India</COUNTRYNAME>"""
    return f"""<TALLYMESSAGE xmlns:UDF="TallyUDF">
<LEDGER NAME="{escape(name)}" ACTION="Create">
<NAME.LIST><NAME>{escape(name)}</NAME></NAME.LIST>
<PARENT>{escape(cfg['party_group'])}</PARENT>
<ISBILLWISEON>Yes</ISBILLWISEON>
{gst}
</LEDGER></TALLYMESSAGE>"""


def ledger_line(name, amount_dr):
    """amount_dr > 0 means Debit. Tally: Dr = deemed positive + negative amount."""
    dr = amount_dr > 0
    return f"""<ALLLEDGERENTRIES.LIST>
<LEDGERNAME>{escape(name)}</LEDGERNAME>
<ISDEEMEDPOSITIVE>{'Yes' if dr else 'No'}</ISDEEMEDPOSITIVE>
<AMOUNT>{-amount_dr:.2f}</AMOUNT>
</ALLLEDGERENTRIES.LIST>"""


def tax_ledger(cfg, tax, rate_key, problems):
    """Rate-wise input tax ledger (e.g. 'Input CGST @ 2.5%' for 5% purchases) when
    'igst/cgst/sgst_ledger_by_rate' is filled in the client settings; otherwise the
    single ledger in 'igst/cgst/sgst_ledger'."""
    by_rate = cfg.get(f"{tax}_ledger_by_rate") or {}
    if not by_rate:
        return cfg[f"{tax}_ledger"]
    led = by_rate.get(rate_key)
    if not led:
        problems.append(f"No {tax.upper()} ledger set for {rate_key}% in client settings "
                        f"({tax}_ledger_by_rate)")
        led = f"Input {tax.upper()} @ {rate_key}% (UNMAPPED)"
    return led


def build_lines(cfg, doc, party):
    """Return [(ledger, debit_amount)] - positive Dr, negative Cr - plus problems."""
    is_note = doc["kind"] == "CN"          # supplier credit note -> our Debit Note
    sign = -1 if is_note else 1             # invoices: purchase & tax Dr
    rate_map = cfg["purchase_return_ledger_by_rate" if is_note else "purchase_ledger_by_rate"]
    lines, problems = {}, []

    def add(led, amt):
        if amt:
            lines[led] = round(lines.get(led, 0) + amt, 2)

    for it in doc["items"]:
        key = str(int(it["rate"])) if it["rate"] == int(it["rate"]) else str(it["rate"])
        led = rate_map.get(key)
        if it["rate"] not in STD_RATES:
            problems.append(f"Rate works out to {key}% - invoice probably has more than one "
                            "GST rate. Use the JSON file (it has rate-wise detail) or enter manually")
            led = f"Purchase @ {key}% (UNMAPPED)"
        elif not led:
            problems.append(f"No ledger mapped for rate {key}%")
            led = f"Purchase @ {key}% (UNMAPPED)"
        add(led, sign * it["taxable"])
        for tax in ("igst", "cgst", "sgst"):
            if it[tax]:
                add(tax_ledger(cfg, tax, key, problems), sign * it[tax])
        add(cfg["cess_ledger"], sign * it["cess"])

    computed = round(sum(lines.values()), 2)            # signed total
    doc_total = sign * doc["value"] if doc["value"] else computed
    diff = round(doc_total - computed, 2)
    limit = float(cfg.get("round_off_limit", 1))
    if diff and abs(diff) <= limit:
        add(cfg["round_off_ledger"], diff)
    elif diff:
        items_total = abs(computed)
        if doc["value"] > items_total:
            problems.append(
                f"Invoice value {doc['value']:.2f} is Rs {doc['value'] - items_total:.2f} MORE than "
                f"taxable + tax ({items_total:.2f}). Invoice may have exempt / non-GST items "
                "not shown in the return. Check the invoice and enter manually")
        else:
            problems.append(
                f"Invoice value {doc['value']:.2f} is Rs {items_total - doc['value']:.2f} LESS than "
                f"taxable + tax ({items_total:.2f}). Supplier probably reported a wrong invoice "
                "value. Check the invoice and enter manually")
        doc_total = computed
    out = [(party, -doc_total)] + list(lines.items())
    return out, problems


def voucher_xml(cfg, doc, party, lines, source, book_date=None):
    vtype = cfg["debit_note_voucher_type"] if doc["kind"] == "CN" else cfg["purchase_voucher_type"]
    ref_dt = to_tally_date(doc["date"])          # supplier invoice date
    dt = to_tally_date(book_date) if book_date else ref_dt
    narration = f"{cfg['narration_prefix']} ({source}) - {doc['gstin']} - {doc['number']}"
    party_amt = lines[0][1]
    bill = f"""<BILLALLOCATIONS.LIST><NAME>{escape(doc['number'])}</NAME>
<BILLTYPE>New Ref</BILLTYPE>
<AMOUNT>{-party_amt:.2f}</AMOUNT></BILLALLOCATIONS.LIST>"""
    party_entry = ledger_line(party, party_amt).replace(
        "</ALLLEDGERENTRIES.LIST>", bill + "\n</ALLLEDGERENTRIES.LIST>")
    others = "\n".join(ledger_line(l, a) for l, a in lines[1:])
    return f"""<TALLYMESSAGE xmlns:UDF="TallyUDF">
<VOUCHER VCHTYPE="{escape(vtype)}" ACTION="Create" OBJVIEW="Accounting Voucher View">
<DATE>{dt}</DATE><EFFECTIVEDATE>{dt}</EFFECTIVEDATE>
<VOUCHERTYPENAME>{escape(vtype)}</VOUCHERTYPENAME>
<PARTYLEDGERNAME>{escape(party)}</PARTYLEDGERNAME>
<PARTYGSTIN>{doc['gstin']}</PARTYGSTIN>
<REFERENCE>{escape(doc['number'])}</REFERENCE><REFERENCEDATE>{ref_dt}</REFERENCEDATE>
<NARRATION>{escape(narration)}</NARRATION>
<ISINVOICE>No</ISINVOICE>
{party_entry}
{others}
</VOUCHER></TALLYMESSAGE>"""


def to_tally_date(d):
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(d, fmt).strftime("%Y%m%d")
        except ValueError:
            pass
    return d


# --------------------------------------------------------------------------
# 4. REVIEW SHEET
# --------------------------------------------------------------------------
def write_review(rows, path="Review.xlsx"):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Review"
    head = ["Status", "Type", "GSTIN", "Supplier", "Tally Ledger", "Doc No", "Date",
            "Taxable", "IGST", "CGST", "SGST", "Cess", "Doc Value", "Remarks"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    red = PatternFill("solid", fgColor="F8CBAD")
    for r in rows:
        ws.append(r)
        if r[0] != "READY":
            for c in ws[ws.max_row]:
                c.fill = red
    for col, w in zip("ABCDEFGHIJKLMN", (9, 6, 17, 30, 30, 16, 11, 13, 11, 11, 11, 9, 13, 45)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    try:
        wb.save(path)
    except PermissionError:               # Review.xlsx still open in Excel
        path = path[:-5] + datetime.now().strftime("_%H%M%S.xlsx")
        wb.save(path)
    return path


# --------------------------------------------------------------------------
# 5. MAIN
# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="GSTR-2B/2A JSON/Excel to Tally purchase entries")
    ap.add_argument("file", nargs="?")
    ap.add_argument("--config", help="use this settings file instead of Default_Settings.json")
    ap.add_argument("--company", help="Tally company to post into, when several are open")
    ap.add_argument("--partymap")
    ap.add_argument("--post", action="store_true", help="post to Tally without asking")
    ap.add_argument("--preview", action="store_true", help="preview only, without asking")
    ap.add_argument("--period", help="only this return period, e.g. Nov-26 "
                    "(for a 2A Excel covering several months). Several: Oct-26,Nov-26")
    ap.add_argument("--date", help="book all vouchers on this date (DD-MM-YYYY), e.g. "
                    "the last day of the 2B month. Default: supplier invoice date")
    a = ap.parse_args()

    interactive = not (a.post or a.preview)   # opened by a person: ask questions
    if interactive:
        print("GST2Tally - GSTR-2B / 2A to Tally purchase entries\n")
    if not a.file:
        a.file = ask("Drag the GSTR-2B/2A file into this window and press Enter:\n> ")
    if not a.file or not os.path.exists(a.file):
        sys.exit(f"File not found: {a.file}")
    if interactive:
        a.post = ask("\n1 = Preview only   2 = Post to Tally\nChoice [1]: ") == "2"
        if a.post:
            a.date = ask("Book all entries on one date? DD-MM-YYYY, "
                         "or press Enter for invoice dates: ") or None

    owner_gstin, owner_names = file_owner(a.file)
    owner = " ".join(x for x in (owner_gstin, f"({' / '.join(owner_names)})" if owner_names else "") if x)
    if owner:
        print(f"GST file of : {owner}")

    # The company is taken from Tally - nobody types it
    if a.config:
        base = _read_json(a.config)
    elif os.path.exists(DEFAULTS_FILE):
        base = _read_json(DEFAULTS_FILE)
    else:
        base = {"tally_url": "http://localhost:9000"}
    try:
        open_cos = fetch_open_companies(base, timeout=10 if a.post else 5)
    except Exception as e:
        open_cos = None
        if a.post:
            sys.exit(f"Tally is not reachable at {base.get('tally_url')} ({e}).\n"
                     "Open Tally with the client's company, and check F1 > Settings > "
                     "Connectivity: acts as Both, port 9000.")
    if open_cos == [] and a.post:
        sys.exit("Tally is running but no company is open. Open the client's company and try again.")
    company = pick_company(open_cos, a.company, interactive) if open_cos else None
    cfg, used, own_file = load_settings(company, a.config)
    a.partymap = a.partymap or default_partymap(own_file or DEFAULTS_FILE)
    print(f"Tally company: {company or '(Tally not open - preview only)'}")
    print(f"Settings    : {' + '.join(used)}")
    if company and owner_names and all(names_look_different(n, company) for n in owner_names):
        print(f"\n*** WARNING: the GST file is of '{owner_names[0]}' but the Tally company is "
              f"'{company}'. Check you opened the right company. ***\n")
    ok, msg = (True, "") if company else (False, "Tally not open")

    out_dir = os.path.dirname(os.path.abspath(a.file))   # results next to the GST file
    review_path = os.path.join(out_dir, "Review.xlsx")
    docs, source = load_return(a.file, cfg)
    print(f"{source}: {len(docs)} documents read")
    docs = pick_periods(docs, a.period, interactive)

    # GSTIN -> ledger mapping: manual file first, then Tally, else supplier name
    party_map = {}
    if os.path.exists(a.partymap):
        with open(a.partymap, encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                party_map[row["GSTIN"].strip().upper()] = row["LedgerName"].strip()
    tally_names, tally_gstins, tally_bills = {}, {}, set()
    tally_online = ok
    if not ok:
        print("Preview without Tally: " + msg.splitlines()[0])
    else:
        tally_names, tally_gstins = fetch_tally_ledgers(cfg)
        print(f"Tally company '{cfg['company_name']}': {len(tally_names)} ledgers")
        if not tally_names:
            if a.post:
                sys.exit("Tally returned no ledgers for this company - nothing posted.")
            tally_online = False
        # existing bills, only for the dates in this file (keeps the request light)
        dates = sorted(to_tally_date(d["date"]) for d in docs if d["date"])
        dates = [x for x in dates if x.isdigit()]
        if tally_online and dates:
            to = max(dates[-1], datetime.now().strftime("%Y%m%d"))
            try:
                tally_bills = fetch_tally_bills(cfg, dates[0], to)
                print(f"Existing bills in Tally for these dates: {len(tally_bills)}")
            except Exception as e:
                ok, _ = connect_tally(cfg, timeout=10)
                if not ok:
                    sys.exit("Tally stopped responding while reading existing vouchers. "
                             "Nothing was posted. Reopen Tally and try again.")
                print(f"WARNING: could not read existing vouchers ({e}). "
                      "Duplicate check will use the GST2Tally log only.")

    log_path = posted_log_path(cfg) if cfg["company_name"] else None
    posted = {}
    if log_path and os.path.exists(log_path):
        with open(log_path, encoding="utf-8") as f:
            posted = json.load(f)

    rows, vouchers, new_parties = [], [], {}
    for d in docs:
        key = f"{d['gstin']}|{d['kind']}|{d['number']}"
        party = party_map.get(d["gstin"]) or tally_gstins.get(d["gstin"]) \
            or (d["name"] or d["gstin"]).strip()
        tax = lambda k: round(sum(i[k] for i in d["items"]), 2)
        base = [d["kind"], d["gstin"], d["name"], party, d["number"], d["date"],
                tax("taxable"), tax("igst"), tax("cgst"), tax("sgst"), tax("cess"), d["value"]]

        skip = None
        if key in posted:
            skip = f"Already posted earlier ({posted[key]})"
        elif (party.lower(), d["number"].strip().upper()) in tally_bills:
            skip = "Already in Tally (same party and supplier invoice no.)"
        elif d["kind"] == "DN":
            skip = "Supplier debit note - enter manually"
        elif d["rcm"] and cfg["skip_reverse_charge"]:
            skip = "Reverse charge - enter manually"
        elif not d["itc_available"] and cfg["skip_itc_not_available"]:
            skip = "ITC not available as per 2B"
        if skip:
            rows.append(["SKIPPED"] + base + [skip])
            continue

        lines, problems = build_lines(cfg, d, party)
        if tally_names:                 # Tally open: every ledger must exist there
            for led, _ in lines[1:]:
                if led.lower() not in tally_names and "(UNMAPPED)" not in led:
                    problems.append(f"Ledger '{led}' not found in Tally - create it or "
                                    "correct the name in client settings")
        notes = ["Supplier has not filed GSTR-1 yet"] if d.get("not_filed") else []
        if party.lower() not in tally_names and d["gstin"] not in tally_gstins \
                and d["gstin"] not in party_map:
            new_parties[party] = d["gstin"]
            problems_note = "New party ledger will be created" if tally_online else \
                "Party: will be matched by GSTIN in Tally when posting (new ledger if not found)"
        else:
            problems_note = ""
        status = "CHECK" if problems else "READY"
        rows.append([status] + base + ["; ".join(problems + notes + ([problems_note] if problems_note else []))])
        if not problems:
            vouchers.append((key, voucher_xml(cfg, d, party, lines, source, a.date)))

    review_path = write_review(rows, review_path)
    ledgers_xml = "\n".join(party_ledger_xml(cfg, n, g) for n, g in new_parties.items())
    with open(os.path.join(out_dir, "Masters.xml"), "w", encoding="utf-8") as f:
        f.write(envelope(cfg, "All Masters", ledgers_xml))
    with open(os.path.join(out_dir, "Vouchers.xml"), "w", encoding="utf-8") as f:
        f.write(envelope(cfg, "Vouchers", "\n".join(v for _, v in vouchers)))
    print(f"Ready: {len(vouchers)}  |  New parties: {len(new_parties)}  |  "
          f"Skipped/Check: {len(rows) - len(vouchers)}")
    print(f"Review sheet: {review_path}")

    if not a.post:
        print("Preview only - nothing posted. Check the Review sheet, then run again and choose Post.")
        if hasattr(os, "startfile"):          # Windows: open the review sheet
            try:
                os.startfile(review_path)
            except OSError:
                pass
        return

    if not vouchers:
        print("Nothing to post.")
        return
    if interactive:
        periods = sorted({d.get("period", "") for d in docs if d.get("period")}, key=_period_key)
        print(f"\nAbout to post {len(vouchers)} vouchers"
              f"{' and create ' + str(len(new_parties)) + ' party ledgers' if new_parties else ''}"
              + (f"\n   from GST file of   : {owner}" if owner else "")
              + f"\n   into Tally company : {cfg['company_name']}"
              + (f"\n   periods            : {', '.join(periods)}" if periods else ""))
        if ask("Type Y to post, anything else to cancel: ").lower() != "y":
            print("Cancelled - nothing posted.")
            return

    if new_parties and cfg["create_missing_party_ledgers"]:
        r = parse_response(tally_post(cfg, envelope(cfg, "All Masters", ledgers_xml)))
        print(f"Party ledgers -> created {r['created']}, errors {r['errors']} {r['msg']}")

    os.makedirs(LOG_DIR, exist_ok=True)
    user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    ok = 0
    for key, vxml in vouchers:            # one at a time, so one bad entry
        r = parse_response(tally_post(cfg, envelope(cfg, "Vouchers", vxml)))
        if r["created"]:                  # does not stop the rest
            ok += 1
            posted[key] = f"{datetime.now().isoformat(timespec='seconds')} {user}".strip()
            with open(log_path, "w", encoding="utf-8") as f:   # saved after every entry
                json.dump(posted, f, indent=1)
        else:
            print(f"FAILED {key}: {r['msg']}")
    print(f"Posted {ok} of {len(vouchers)} vouchers into Tally.")


def run():
    """Entry point: keeps the window open when the .exe is double-clicked."""
    interactive = not ({"--post", "--preview"} & set(sys.argv))
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(f"\nERROR: {e.code}")
    except Exception as e:                  # show the problem instead of closing
        print(f"\nERROR: {type(e).__name__}: {e}")
    if interactive:
        ask("\nPress Enter to close.")


if __name__ == "__main__":
    run()
