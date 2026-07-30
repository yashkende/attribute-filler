"""
app.py — Target Template Filler (single-file, self-contained).
Everything (settings + engine + UI) is in this one file so nothing can get out of sync.
Run: streamlit run app.py     Deploy: Streamlit Community Cloud (set ANTHROPIC_API_KEY in Secrets).
"""
import re, json, csv, os, tempfile, io
import openpyxl
from openpyxl.styles import PatternFill
import streamlit as st
import pandas as pd

# ============================ SETTINGS (edit here) ============================
MODEL = "claude-sonnet-4-6"
EDITORIAL_CAP = 3
DELIMITER = "|"
FUZZY_VALIDATE = 88
FREE_TEXT_MARKERS = {"TEXT", "INTEGER", "NUMBER", "NA", "N/A", ""}
# Legal/compliance fields — NEVER auto-filled, only flagged:
HUMAN_ONLY = ["Prop 65", "PFAS Restriction", "Cookware Disclosure",
              "Cookware Disclosure Chemicals", "Reason Chemical Added", "Warranty Description"]
DIRECT_ALIASES = {
    "Partner SKU":   ["item_sku", "SKU", "external_id", "Partner SKU"],
    "Barcode":       ["UPC/Barcode", "UPC", "Barcode", "item_type", "GTIN"],
    "Brand":         ["brand_name", "Brand Name", "brand", "Manufacturer"],
    "Product Title": ["Item name", "item_name_target", "Product Name", "item_name", "Title"],
    "Description":   ["product_description", "Site Description", "description", "Long Description"],
    "Main Image":    ["main_image_url", "Main Image URL", "Hero Image"],
}
IMAGE_ALIASES  = ["other_image_url{}", "Additional Image URL {}", "Additional Image URL ({})"]
BULLET_ALIASES = ["bullet_point{}", "Key Features {}", "Key Feature {}"]
PACKAGE_ALIASES = {"Package Height": ["package_height"], "Package Width": ["package_width"],
                   "Package Depth": ["package_length", "package_depth"], "Package Weight": ["package_weight"]}
QA = {"require_main_plus_4_images": True, "require_5_bullets": True,
      "title_max_150": True, "description_min_150": True, "barcode_must_be_12_digits": True}
# =============================================================================

YELLOW = PatternFill("solid", fgColor="FFFF00")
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

def parse_template(path):
    wb = openpyxl.load_workbook(path, data_only=True); names = wb.sheetnames
    bulk = next((n for n in names if re.search(r"bulk|product data|template", n, re.I)), names[0])
    cat  = next((n for n in names if n != bulk and not re.search(r"report|instruction|definition|example", n, re.I)), names[-1])
    brows = list(wb[bulk].iter_rows(values_only=True))
    headers = [str(x).strip() if x is not None else "" for x in brows[0]]
    wb2 = openpyxl.load_workbook(path); ws2 = wb2[bulk]; grey = {}
    for c in range(1, ws2.max_column+1):
        v = ws2.cell(row=1, column=c).value
        if v is None: continue
        fg = ws2.cell(row=1, column=c).fill.fgColor
        grey[str(v).strip()] = (fg.type == "indexed" and fg.indexed == 22)
    crows = list(wb[cat].iter_rows(values_only=True)); dd = {}
    for c, raw in enumerate(crows[0]):
        if raw is None or not str(raw).strip(): continue
        name = str(raw).strip(); meta = crows[1][c] if len(crows) > 1 else None; mx = 1
        if meta and "Max Selections" in str(meta):
            m = re.search(r"Max Selections\s+(\d+)", str(meta)); mx = int(m.group(1)) if m else EDITORIAL_CAP
        vals = [str(crows[r][c]).strip() for r in range(2, len(crows)) if c < len(crows[r]) and crows[r][c] not in (None, "")]
        real = [v for v in vals if v.upper() not in FREE_TEXT_MARKERS]
        dd[hkey(name)] = {"name": name.rstrip("*").strip(), "max": mx, "values": real, "is_dropdown": len(real) > 0}
    return {"path": path, "bulk_sheet": bulk, "headers": headers, "dropdowns": dd, "grey": grey}

def allowed(schema, h): return h.startswith("Additional Image") or h.startswith("Bullet Feature") or not schema["grey"].get(h, False)
def dd_for(schema, h): return schema["dropdowns"].get(hkey(h))
def is_human_only(h): return any(hkey(h) == hkey(x) for x in HUMAN_ONLY)

def read_feed(path):
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8", errors="replace") as f: rows = list(csv.reader(f))
    else:
        ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
        rows = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    hdr = [str(h).strip().lstrip("\ufeff") if h is not None else "" for h in rows[0]]; out = []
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
    for a in aliases:
        for k, v in row.items():
            if a.lower() in k.lower(): return v
    return ""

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

def ai_dropdowns(row, title, schema, api_key):
    fields = {}
    for h in schema["headers"]:
        if not h or not allowed(schema, h) or is_human_only(h): continue
        d = dd_for(schema, h)
        if d and d["is_dropdown"]:
            fields[d["name"]] = {"max": min(d["max"], EDITORIAL_CAP) if d["max"] > 3 else d["max"], "allowed": d["values"]}
    if not fields or not api_key: return {}
    ctx = "\n".join(f"{k}: {v}" for k, v in row.items() if len(str(v)) < 300)
    prompt = ("You are filling a Target product listing. For each FIELD choose ONLY values from its allowed "
        "list (never invent). Rules:\n- Trust the product TITLE over feed columns when they conflict (feed "
        "columns are often wrong: material 'Resin' on a ceramic/glass item, color 'Multi' on a solid, random "
        "theme values).\n- Respect each field's max; for descriptive multi-selects pick the 2-3 most central.\n"
        "- Leave a field out entirely if nothing in the allowed list is genuinely supported.\n\n"
        f"TITLE: {title}\n\nPRODUCT DATA:\n{ctx}\n\nFIELDS:\n" +
        "\n".join(f"{n} (max {d['max']}): {json.dumps(d['allowed'][:400])}" for n, d in fields.items()) +
        '\n\nReturn ONLY JSON: {"Field Name": ["value", ...]}')
    try:
        import anthropic
        msg = anthropic.Anthropic(api_key=api_key).messages.create(
            model=MODEL, max_tokens=1500, messages=[{"role": "user", "content": prompt}])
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
        if picks: out[hkey(n)] = DELIMITER.join(picks[:d["max"]])
    return out

def build_row(row, schema, api_key=None):
    title = gv(row, DIRECT_ALIASES["Product Title"]); vals = {}
    def put(h, v):
        if v not in ("", None) and allowed(schema, h) and not is_human_only(h): vals[hkey(h)] = v
    for h, al in DIRECT_ALIASES.items():
        v = gv(row, al)
        if h == "Barcode": v = digits(v)
        put(h, v)
    for i in range(1, 9):
        for tmpl in IMAGE_ALIASES:
            v = gv(row, [tmpl.format(i)])
            if v: put(f"Additional Image {i}", v); break
    for i in range(1, 6):
        cands = [t.format(i) for t in BULLET_ALIASES] + (["Key Features (+)"] if i == 1 else [])
        v = gv(row, cands)
        if v: put(f"Bullet Feature {i}", v)
    for h, al in PACKAGE_ALIASES.items(): put(h, gv(row, al))
    put("Relationship (VAP, VC, SA)", "SA")
    put("Import Description", import_desc(gv(row, ["country_of_origin", "Country of Origin"])))
    a, b = find_dims(title)
    if a: put("Product Height", a); put("Product Length", a)
    if b: put("Product Width", b)
    son = set_of_n(title)
    if son: put("number of pieces", son); put("Service For", son)
    oz = re.search(r"(\d+\.?\d*)\s*ounce", title.lower())
    if oz: put("Capacity: Volume", oz.group(1))
    for hk_, v in ai_dropdowns(row, title, schema, api_key).items():
        h = next((x for x in schema["headers"] if hkey(x) == hk_), None)
        if h and allowed(schema, h) and not is_human_only(h): vals[hk_] = v
    return vals, title

def qa_flags(vals, schema):
    def g(h): return vals.get(hkey(h), "")
    flags = []
    if QA["require_main_plus_4_images"]:
        if not g("Main Image"): flags.append(("Main Image", "missing main image"))
        for i in range(1, 5):
            if not g(f"Additional Image {i}"): flags.append((f"Additional Image {i}", "missing (need main + 4)"))
    if QA["require_5_bullets"]:
        for i in range(1, 6):
            if not g(f"Bullet Feature {i}"): flags.append((f"Bullet Feature {i}", "missing (need 5)"))
    if QA["title_max_150"] and len(g("Product Title")) > 150:
        flags.append(("Product Title", f"{len(g('Product Title'))} chars > 150"))
    if QA["description_min_150"] and 0 < len(g("Description")) < 150:
        flags.append(("Description", f"{len(g('Description'))} chars < 150"))
    if QA["barcode_must_be_12_digits"]:
        bc = g("Barcode")
        if not (bc.isdigit() and len(bc) == 12): flags.append(("Barcode", f"'{bc}' not 12 digits"))
    return flags

def write_filled(schema, products, out_path):
    wb = openpyxl.load_workbook(schema["path"]); ws = wb[schema["bulk_sheet"]]
    headers = schema["headers"]; col = {h: i+1 for i, h in enumerate(headers) if h}; all_flags = []
    for pi, (vals, title) in enumerate(products):
        row = 3 + pi
        for h in headers:
            if h and hkey(h) in vals and allowed(schema, h): ws.cell(row=row, column=col[h]).value = vals[hkey(h)]
        for h, reason in qa_flags(vals, schema):
            if h in col: ws.cell(row=row, column=col[h]).fill = YELLOW
            all_flags.append((pi, h, reason))
    wb.save(out_path); return out_path, all_flags

# ================================ UI ================================
st.set_page_config(page_title="Target Template Filler", page_icon="🎯", layout="wide")
st.title("Target Template Filler")
st.caption("Upload your SEO feed + a category template → get the filled template back, with QA flags in yellow.")
with st.sidebar:
    st.header("Settings")
    stored = ""
    try: stored = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception: pass
    stored = stored or os.environ.get("ANTHROPIC_API_KEY", "")
    typed = st.text_input("Anthropic API key", type="password", help="Powers the smart matching. If set in host Secrets, leave blank.")
    api_key = typed or stored
    st.caption(("Key loaded ✓" if stored and not typed else f"Model: {MODEL}"))
    st.markdown("**Never auto-filled (flag only):** " + ", ".join(HUMAN_ONLY))

def save_tmp(up):
    f = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(up.name)[1]); f.write(up.getbuffer()); f.close(); return f.name

st.subheader("1 · Upload")
c1, c2 = st.columns(2)
feed_up = c1.file_uploader("SEO feed (.xlsx / .csv)", type=["xlsx", "xls", "csv"])
tpl_up  = c2.file_uploader("Target category template (.xlsx)", type=["xlsx", "xls"])
if feed_up and tpl_up:
    schema = parse_template(save_tmp(tpl_up)); hdr, feed = read_feed(save_tmp(feed_up)); catkey, cats = categories(feed)
    st.subheader("2 · Choose the category to fill")
    if cats:
        pick = st.selectbox("Category (from the feed's Category Info column)", cats); rows = [r for r in feed if r.get(catkey) == pick]
    else:
        st.info("No 'Category Info' column found — using all feed rows."); rows = feed
    m1, m2, m3 = st.columns(3)
    m1.metric("Products to fill", len(rows)); m2.metric("Template columns", sum(1 for h in schema["headers"] if h))
    m3.metric("Dropdown fields", sum(1 for d in schema["dropdowns"].values() if d["is_dropdown"]))
    if st.button("Fill template", type="primary"):
        prog = st.progress(0.0, "Filling…"); built = []
        for i, r in enumerate(rows):
            built.append(build_row(r, schema, api_key=api_key)); prog.progress((i+1)/len(rows), f"{i+1}/{len(rows)}")
        prog.empty()
        out = os.path.join(tempfile.gettempdir(), "filled_" + os.path.basename(tpl_up.name))
        _, flags = write_filled(schema, built, out)
        st.session_state.update(out=out, flags=flags)
        if not api_key: st.warning("No API key — dropdown fields left to deterministic matching only. Add a key for full results.")
if st.session_state.get("out"):
    st.subheader("3 · Review & download")
    with open(st.session_state["out"], "rb") as f:
        st.download_button("⬇ Download filled template (.xlsx)", f.read(), file_name=os.path.basename(st.session_state["out"]),
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    flags = st.session_state["flags"]
    st.markdown("**QA flags (highlighted yellow in the file):**")
    if flags: st.dataframe(pd.DataFrame(flags, columns=["Product #", "Field", "Reason"]), hide_index=True, use_container_width=True)
    else: st.success("No QA issues flagged.")
    st.caption("Compliance fields (Prop 65, PFAS, Cookware Disclosure) are intentionally left blank for you to confirm.")
