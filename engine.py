"""
engine.py  —  the core. You rarely edit this; edit config.py instead.

Pipeline:
  parse_template()  read the Target xlsx -> schema (bulk headers, dropdown values, max, type)
  parse_seo()       read the SEO xlsx    -> list of product dicts
  fill_products()   for each product, produce {header: FilledValue} + audit
  write_workbook()  write filled rows back into a copy of the template (validation preserved)
"""
import re, json, copy
import openpyxl
import config as C

# ---------- normalisation & fuzzy ----------
def norm(t):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9\s]", " ", str(t or "").lower())).strip()

def token_ratio(value, blob):
    v = norm(value)
    if not v:
        return 0
    if v in blob:
        return 100
    toks = [t for t in v.split() if t]
    hit = sum(1 for t in toks if re.search(r"\b" + re.escape(t) + r"\b", blob))
    return round(hit / len(toks) * 100) if toks else 0

try:
    from rapidfuzz import fuzz
    def cratio(a, b):
        return fuzz.ratio(norm(a), norm(b))
except Exception:                       # fallback if rapidfuzz missing
    import difflib
    def cratio(a, b):
        return round(difflib.SequenceMatcher(None, norm(a), norm(b)).ratio() * 100)

def best_dropdown_match(raw, values):
    """Return the canonical dropdown value that best matches raw, or None."""
    best, score = None, 0
    for v in values:
        s = 100 if norm(v) == norm(raw) else cratio(v, raw)
        if s > score:
            best, score = v, s
    return best if score >= C.FUZZY_VALIDATE else None

def header_key(h):
    return norm(str(h).rstrip("*"))

def lookup(d, header):
    """Match a config dict keyed by display header against an actual header, loosely."""
    hk = header_key(header)
    for k, v in d.items():
        if header_key(k) == hk:
            return v
    return None

# ---------- parsing ----------
def parse_template(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    names = wb.sheetnames
    bulk = next((n for n in names if re.search(r"bulk|product data|template", n, re.I)), names[0])
    cat = next((n for n in names if n != bulk and not re.search(r"report|instruction|definition|example", n, re.I)), names[-1])

    # bulk headers (row 1) + internal ids (row 2)
    bulk_rows = list(wb[bulk].iter_rows(values_only=True))
    bulk_headers = [str(x).strip() if x is not None else "" for x in bulk_rows[0]]

    # category tab: row1 = names, row2 = "Max Selections N", row3+ = values
    cat_rows = list(wb[cat].iter_rows(values_only=True))
    dropdowns = {}
    for c, raw in enumerate(cat_rows[0]):
        if raw is None or not str(raw).strip():
            continue
        name = str(raw).strip()
        meta = cat_rows[1][c] if len(cat_rows) > 1 else None
        mx = 1
        if meta and "Max Selections" in str(meta):
            m = re.search(r"Max Selections\s+(\d+)", str(meta))
            mx = int(m.group(1)) if m else C.EDITORIAL_CAP
        vals = []
        for r in range(2, len(cat_rows)):
            v = cat_rows[r][c] if c < len(cat_rows[r]) else None
            if v is not None and str(v).strip():
                vals.append(str(v).strip())
        real = [v for v in vals if v.upper() not in C.FREE_TEXT_MARKERS]
        is_dropdown = len(real) > 0
        dropdowns[header_key(name)] = {
            "name": name.rstrip("*").strip(), "max": mx,
            "values": real, "is_dropdown": is_dropdown,
        }
    return {"path": path, "bulk_sheet": bulk, "cat_sheet": cat,
            "bulk_headers": bulk_headers, "dropdowns": dropdowns}

def parse_seo(path):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hdr = [str(h) if h is not None else "" for h in rows[0]]
    out = []
    for r in range(1, len(rows)):
        d = {}
        for i, h in enumerate(hdr):
            v = rows[r][i] if i < len(rows[r]) else None
            if h and v is not None and str(v).strip() and str(v) != "None":
                d.setdefault(h, str(v).strip())   # first wins for duplicate headers
        if len(d) >= 3:   # keep any row that carries real data (schema-agnostic)
            out.append(d)
    return out

def dropdown_for(schema, header):
    return schema["dropdowns"].get(header_key(header))

def blob_of(seo):
    return norm(" ".join(seo.get(k, "") for k in C.SEO_TEXT_FIELDS))

# ---------- derivations (named in config.DERIVED) ----------
def gender_from_title(seo, dd):
    t = (seo.get("item_name_target", "") + " " + seo.get("generic_keywords", "")).lower()
    has_men, has_women = re.search(r"\bmen\b|male", t), re.search(r"\bwomen\b|female", t)
    if has_men and has_women: return "Gender Neutral"
    if has_women: return "Women"
    if has_men: return "Men"
    return "Gender Neutral"

def import_from_origin(seo, dd):
    origin = seo.get("country_of_origin", "").lower()
    if not origin: return None
    return "made in the USA" if ("united states" in origin or "usa" in origin) else "imported"

def brand_from_title(seo, dd):
    return (seo.get("item_name_target", "").split() or [""])[0] or None

def warnings_from_safety(seo, dd):
    """Match the product's OWN safety text to the warning dropdown (product-specific,
    not a blanket default) — the turmeric/liver lesson."""
    if not dd or not dd["is_dropdown"]:
        return None
    src = norm(" ".join([seo.get("safety_warning", ""), seo.get("directions", ""),
                         seo.get("product_description", "")]))
    scored = sorted(((v, token_ratio(v, src)) for v in dd["values"]), key=lambda x: -x[1])
    picks = [v for v, s in scored if s >= 60][:dd["max"]]
    return C.DELIMITER.join(picks) if picks else None

DERIVATIONS = {
    "gender_from_title": gender_from_title,
    "import_from_origin": import_from_origin,
    "brand_from_title": brand_from_title,
    "warnings_from_safety": warnings_from_safety,
}

# ---------- semantic (closed-set) pass ----------
def semantic_pass(seo, schema, api_key):
    """One Claude call per product covering all SEMANTIC_FIELDS. Returns
    {header_key: [ {value, evidence, type} ]}. Falls back to {} on any failure."""
    fields = {}
    for header in C.SEMANTIC_FIELDS:
        dd = dropdown_for(schema, header)
        if dd and dd["is_dropdown"]:
            cap = C.SEMANTIC_FIELDS[header] or C.EDITORIAL_CAP
            fields[dd["name"]] = {"max": min(cap, dd["max"]), "allowed": dd["values"]}
    if not fields or not api_key:
        return {}
    prompt = (
        "You map a product's SEO copy onto a marketplace category's fixed dropdowns.\n"
        "Choose ONLY from each field's allowed values — never invent one. Weight the TITLE and\n"
        "KEYWORDS most; pick what is most central to the product. Respect each field's max.\n"
        "Return [] for a field if nothing is genuinely supported.\n\n"
        "PRODUCT\n" + "\n".join(f"{k}: {seo.get(k,'')}" for k in C.SEO_TEXT_FIELDS if seo.get(k)) +
        "\n\nFIELDS\n" + "\n".join(
            f"{name} -> max {d['max']}, allowed: {json.dumps(d['allowed'])}" for name, d in fields.items()) +
        '\n\nRespond with ONLY JSON: {"Field Name":[{"value":"...","evidence":"short quote","type":"explicit|implied"}]}'
    )
    try:
        import anthropic
        client = anthropic.Anthropic(api_key=api_key)
        msg = client.messages.create(model=C.MODEL, max_tokens=1200,
                                     messages=[{"role": "user", "content": prompt}])
        text = "".join(b.text for b in msg.content if b.type == "text")
        data = json.loads(re.sub(r"```json|```", "", text).strip())
    except Exception:
        return {}
    out = {}
    for name, d in fields.items():
        dd = schema["dropdowns"].get(header_key(name))
        allow = {norm(v): v for v in dd["values"]}
        seen, picks = set(), []
        for p in data.get(name, []):
            canon = allow.get(norm(p.get("value", "")))
            if canon and canon not in seen:
                seen.add(canon)
                picks.append({"value": canon, "type": "ai",
                              "conf": 96 if p.get("type") == "explicit" else 80,
                              "why": p.get("evidence", "semantic match")})
        out[header_key(name)] = picks[:d["max"]]
    return out

# ---------- deterministic fallback for a semantic field ----------
def deterministic_pick(header, schema, seo):
    dd = dropdown_for(schema, header)
    if not dd or not dd["is_dropdown"]:
        return []
    blob = blob_of(seo)
    cap = (C.SEMANTIC_FIELDS.get(header) or C.EDITORIAL_CAP)
    scored = sorted(((v, token_ratio(v, blob)) for v in dd["values"]), key=lambda x: -x[1])
    hits = [(v, s) for v, s in scored if s >= 85][:min(cap, dd["max"])]
    return [{"value": v, "conf": s, "type": "explicit" if s == 100 else "implied",
             "why": _evidence(v, seo)} for v, s in hits]

def _evidence(value, seo):
    src = " · ".join(seo.get(k, "") for k in C.SEO_TEXT_FIELDS if seo.get(k))
    first = norm(value).split(" ")[0]
    i = src.lower().find(first)
    if i < 0: return src[:90] + ("…" if len(src) > 90 else "")
    s, e = max(0, i - 35), min(len(src), i + 55)
    return ("…" if s else "") + src[s:e].strip() + ("…" if e < len(src) else "")

# ---------- assemble one product ----------
def fill_product(seo, schema, api_key=None):
    ai = semantic_pass(seo, schema, api_key)
    result = {}   # header_key -> {"value": str, "cells":[{value,type,conf,why}], "source": str}

    for header in schema["bulk_headers"]:
        if not header:
            continue
        hk = header_key(header)
        if lookup({h: 1 for h in C.SKIP}, header):
            continue
        dd = dropdown_for(schema, header)

        # a) constant
        const = lookup(C.CONSTANTS, header)
        if const is not None:
            _put(result, hk, [{"value": const, "type": "const", "conf": 100, "why": "fixed rule"}], "constant")
            continue

        # b) derived rule
        rule = lookup(C.DERIVED, header)
        if rule and rule in DERIVATIONS:
            val = DERIVATIONS[rule](seo, dd)
            if val:
                _put(result, hk, [{"value": p, "type": "derived", "conf": 90, "why": rule} for p in str(val).split(C.DELIMITER)], "derived:" + rule)
            continue

        # c) semantic dropdown field
        if header in C.SEMANTIC_FIELDS or hk in {header_key(x) for x in C.SEMANTIC_FIELDS}:
            cells = ai.get(hk) or deterministic_pick(header, schema, seo)
            if cells:
                _put(result, hk, cells, "semantic")
            continue

        # d) direct map from a SEO column
        seo_col = lookup(C.DIRECT_MAPS, header)
        if seo_col and seo.get(seo_col):
            raw = seo[seo_col]
            force_text = lookup({h: 1 for h in C.FORCE_FREE_TEXT}, header)
            if dd and dd["is_dropdown"] and not force_text:
                # validate against dropdown with fuzzy tolerance (UK/US spelling etc.)
                canon = best_dropdown_match(raw, dd["values"])
                if canon:
                    _put(result, hk, [{"value": canon, "type": "explicit", "conf": 100, "why": f"SEO.{seo_col}"}], "direct→dropdown")
                # not a valid dropdown value -> leave blank (safer)
            else:
                _put(result, hk, [{"value": raw, "type": "text", "conf": 100, "why": f"SEO.{seo_col}"}], "direct")
    return result

def _put(result, hk, cells, source):
    result[hk] = {"value": C.DELIMITER.join(c["value"] for c in cells),
                  "cells": cells, "source": source}

# ---------- write ----------
def write_workbook(schema, products_results, out_path):
    wb = openpyxl.load_workbook(schema["path"])      # keeps validation/formatting
    ws = wb[schema["bulk_sheet"]]
    start = 3   # row1 headers, row2 ids, data from row3
    # clear existing data rows we will use
    for r in range(start, start + len(products_results)):
        for c in range(1, len(schema["bulk_headers"]) + 1):
            ws.cell(row=r, column=c).value = None
    for pi, res in enumerate(products_results):
        for c, header in enumerate(schema["bulk_headers"]):
            if not header:
                continue
            cell = res.get(header_key(header))
            if cell and cell["value"]:
                ws.cell(row=start + pi, column=c + 1).value = cell["value"]
    wb.save(out_path)
    return out_path
