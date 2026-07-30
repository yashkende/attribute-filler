"""
engine.py — parses the template, fills from the feed (direct maps + derivations + AI judgment),
applies the yellow QA highlights, and writes the FILLED TEMPLATE (Bulk Product Data tab) back out.
"""
import re, json, csv, io
import openpyxl
from openpyxl.styles import PatternFill
import config as C

YELLOW = PatternFill("solid", fgColor="FFFF00")

# ---------- helpers ----------
def norm(t): return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9\s]", " ", str(t or "").lower())).strip()
def hkey(h): return norm(str(h).rstrip("*"))
try:
    from rapidfuzz import fuzz
    def cratio(a, b): return fuzz.ratio(norm(a), norm(b))
except Exception:
    import difflib
    def cratio(a, b): return round(difflib.SequenceMatcher(None, norm(a), norm(b)).ratio()*100)

def exact(x, vals):
    n = norm(x); return next((v for v in vals if norm(v) == n), None)
def best_match(raw, vals):
    if not raw: return None
    m = exact(raw, vals)
    if m: return m
    best, sc = None, 0
    for v in vals:
        s = cratio(v, raw)
        if s > sc: best, sc = v, s
    return best if sc >= C.FUZZY_VALIDATE else None

# ---------- template ----------
def parse_template(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    names = wb.sheetnames
    bulk = next((n for n in names if re.search(r"bulk|product data|template", n, re.I)), names[0])
    cat  = next((n for n in names if n != bulk and not re.search(r"report|instruction|definition|example", n, re.I)), names[-1])
    brows = list(wb[bulk].iter_rows(values_only=True))
    headers = [str(x).strip() if x is not None else "" for x in brows[0]]
    # grey detection needs styles -> reopen without data_only
    wb2 = openpyxl.load_workbook(path); ws2 = wb2[bulk]; grey = {}
    for c in range(1, ws2.max_column+1):
        v = ws2.cell(row=1, column=c).value
        if v is None: continue
        fg = ws2.cell(row=1, column=c).fill.fgColor
        grey[str(v).strip()] = (fg.type == "indexed" and fg.indexed == 22)
    crows = list(wb[cat].iter_rows(values_only=True))
    dd = {}
    for c, raw in enumerate(crows[0]):
        if raw is None or not str(raw).strip(): continue
        name = str(raw).strip()
        meta = crows[1][c] if len(crows) > 1 else None
        mx = 1
        if meta and "Max Selections" in str(meta):
            m = re.search(r"Max Selections\s+(\d+)", str(meta)); mx = int(m.group(1)) if m else C.EDITORIAL_CAP
        vals = [str(crows[r][c]).strip() for r in range(2, len(crows)) if c < len(crows[r]) and crows[r][c] not in (None, "")]
        real = [v for v in vals if v.upper() not in C.FREE_TEXT_MARKERS]
        dd[hkey(name)] = {"name": name.rstrip("*").strip(), "max": mx, "values": real, "is_dropdown": len(real) > 0}
    return {"path": path, "bulk_sheet": bulk, "headers": headers, "dropdowns": dd, "grey": grey}

def allowed(schema, h):
    return h.startswith("Additional Image") or h.startswith("Bullet Feature") or not schema["grey"].get(h, False)
def dd_for(schema, h): return schema["dropdowns"].get(hkey(h))
def is_human_only(h): return any(hkey(h) == hkey(x) for x in C.HUMAN_ONLY)

# ---------- feed ----------
def read_feed(path):
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8", errors="replace") as f:
            rows = list(csv.reader(f))
    else:
        ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
        rows = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    hdr = [str(h).strip().lstrip("\ufeff") if h is not None else "" for h in rows[0]]
    out = []
    for r in rows[1:]:
        d = {}
        for i, h in enumerate(hdr):
            v = r[i] if i < len(r) else None
            if h and v not in (None, "", "None"): d.setdefault(h, str(v).strip())
        if len(d) >= 3: out.append(d)
    return hdr, out

def categories(feed):
    key = next((k for k in feed[0] if "category info" in k.lower()), None) if feed else None
    if not key: return None, []
    return key, sorted({p[key] for p in feed if p.get(key)})

def gv(row, aliases):
    for a in aliases:
        for k, v in row.items():
            if k.lower() == a.lower(): return v
    for a in aliases:                         # loose contains
        for k, v in row.items():
            if a.lower() in k.lower(): return v
    return ""

# ---------- derivations ----------
def digits(s): return re.sub(r"\D", "", str(s))
def find_dims(t):
    m = re.search(r"(\d+\.?\d*)\s*x\s*(\d+\.?\d*)", t)
    if m: return m.group(1), m.group(2)
    m = re.search(r"(\d+\.?\d*)\s*(?:inches|inch|in|\")", t.lower()); return (m.group(1), "") if m else ("", "")
def set_of_n(t):
    m = re.search(r"set of (\d+)", t.lower()); return m.group(1) if m else ""
def import_desc(origin):
    o = origin.lower()
    if not o: return ""
    return "made in the USA" if ("united states" in o or o == "us" or "usa" in o) else "imported"

# ---------- AI judgment layer ----------
def ai_dropdowns(row, title, schema, api_key):
    fields = {}
    for h in schema["headers"]:
        if not h or not allowed(schema, h) or is_human_only(h): continue
        d = dd_for(schema, h)
        if d and d["is_dropdown"]:
            fields[d["name"]] = {"max": min(d["max"], C.EDITORIAL_CAP) if d["max"] > 3 else d["max"],
                                 "allowed": d["values"]}
    if not fields or not api_key: return {}
    ctx = "\n".join(f"{k}: {v}" for k, v in row.items() if len(str(v)) < 300)
    prompt = (
        "You are filling a Target product listing. For each FIELD choose ONLY values from its allowed "
        "list (never invent). Rules:\n"
        "- Trust the product TITLE over feed columns when they conflict (feed columns are often wrong: "
        "e.g. material 'Resin' on a ceramic/glass item, color 'Multi' on a solid, random theme values).\n"
        "- Respect each field's max; for descriptive multi-selects pick the 2-3 most central.\n"
        "- Leave a field out entirely if nothing in the allowed list is genuinely supported.\n\n"
        f"TITLE: {title}\n\nPRODUCT DATA:\n{ctx}\n\nFIELDS:\n" +
        "\n".join(f"{n} (max {d['max']}): {json.dumps(d['allowed'][:400])}" for n, d in fields.items()) +
        '\n\nReturn ONLY JSON: {"Field Name": ["value", ...]}'
    )
    try:
        import anthropic
        msg = anthropic.Anthropic(api_key=api_key).messages.create(
            model=C.MODEL, max_tokens=1500, messages=[{"role": "user", "content": prompt}])
        text = "".join(b.text for b in msg.content if b.type == "text")
        data = json.loads(re.sub(r"```json|```", "", text).strip())
    except Exception:
        return {}
    out = {}
    for n, d in fields.items():
        picks, seen = [], set()
        for v in data.get(n, []):
            c = exact(v, d["allowed"])
            if c and c not in seen: seen.add(c); picks.append(c)
        if picks: out[hkey(n)] = C.DELIMITER.join(picks[:d["max"]])
    return out

# ---------- assemble one product ----------
def build_row(row, schema, api_key=None):
    title = gv(row, C.DIRECT_ALIASES["Product Title"])
    vals = {}
    def put(h, v):
        if v not in ("", None) and allowed(schema, h) and not is_human_only(h):
            vals[hkey(h)] = v
    # direct
    for h, al in C.DIRECT_ALIASES.items():
        v = gv(row, al)
        if h == "Barcode": v = digits(v)
        put(h, v)
    for i in range(1, 9):
        for tmpl in C.IMAGE_ALIASES:
            v = gv(row, [tmpl.format(i)])
            if v: put(f"Additional Image {i}", v); break
    for i in range(1, 6):
        for tmpl in C.BULLET_ALIASES:
            v = gv(row, [tmpl.format(i)] + ([ "Key Features (+)"] if i==1 else []))
            if v: put(f"Bullet Feature {i}", v); break
    for h, al in C.PACKAGE_ALIASES.items(): put(h, gv(row, al))
    put("Relationship (VAP, VC, SA)", "SA")
    # derivations (only if the header exists & non-grey)
    hset = {hkey(h) for h in schema["headers"] if h}
    put("Import Description", import_desc(gv(row, ["country_of_origin", "Country of Origin"])))
    a, b = find_dims(title)
    if a: put("Product Height", a); put("Product Length", a)
    if b: put("Product Width", b)
    son = set_of_n(title)
    if son: put("number of pieces", son); put("Service For", son)
    oz = re.search(r"(\d+\.?\d*)\s*ounce", title.lower())
    if oz: put("Capacity: Volume", oz.group(1))
    # AI dropdowns
    for hk_, v in ai_dropdowns(row, title, schema, api_key).items():
        h = next((x for x in schema["headers"] if hkey(x) == hk_), None)
        if h and allowed(schema, h) and not is_human_only(h): vals[hk_] = v
    return vals, title

# ---------- QA ----------
def qa_flags(vals, schema):
    """Return list of header names to highlight yellow + reasons."""
    def g(h): return vals.get(hkey(h), "")
    flags = []
    if C.QA["require_main_plus_4_images"]:
        if not g("Main Image"): flags.append(("Main Image", "missing main image"))
        for i in range(1, 5):
            if not g(f"Additional Image {i}"): flags.append((f"Additional Image {i}", "missing (need main + 4)"))
    if C.QA["require_5_bullets"]:
        for i in range(1, 6):
            if not g(f"Bullet Feature {i}"): flags.append((f"Bullet Feature {i}", "missing (need 5)"))
    if C.QA["title_max_150"] and len(g("Product Title")) > 150:
        flags.append(("Product Title", f"{len(g('Product Title'))} chars > 150"))
    if C.QA["description_min_150"] and 0 < len(g("Description")) < 150:
        flags.append(("Description", f"{len(g('Description'))} chars < 150"))
    if C.QA["barcode_must_be_12_digits"]:
        bc = g("Barcode")
        if not (bc.isdigit() and len(bc) == 12): flags.append(("Barcode", f"'{bc}' not 12 digits"))
    return flags

# ---------- write filled template ----------
def write_filled(schema, products, out_path):
    """products = list of (vals, title). Writes into the template's Bulk Product Data tab."""
    wb = openpyxl.load_workbook(schema["path"]); ws = wb[schema["bulk_sheet"]]
    headers = schema["headers"]
    col = {h: i+1 for i, h in enumerate(headers) if h}
    all_flags = []
    for pi, (vals, title) in enumerate(products):
        row = 3 + pi
        for h in headers:
            if h and hkey(h) in vals and allowed(schema, h):
                ws.cell(row=row, column=col[h]).value = vals[hkey(h)]
        for h, reason in qa_flags(vals, schema):
            if h in col: ws.cell(row=row, column=col[h]).fill = YELLOW
            all_flags.append((pi, h, reason))
    wb.save(out_path)
    return out_path, all_flags
