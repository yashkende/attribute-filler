"""
app.py  —  Streamlit front-end for the Target attribute filler.
Run:  streamlit run app.py
"""
import tempfile, os
import streamlit as st
import pandas as pd
import engine as E
import config as C

st.set_page_config(page_title="Attribute Filler — Target", page_icon="🎯", layout="wide")

st.markdown("""
<style>
  .stApp { background:#f5f6f4; }
  h1,h2,h3 { font-family:'Space Grotesk','Inter',sans-serif; letter-spacing:-.01em; }
  .tagline { color:#565c66; margin-top:-8px; }
  .src { font-family:ui-monospace,monospace; font-size:11px; color:#8a9099; }
  div[data-testid="stMetricValue"]{ font-family:'Space Grotesk',sans-serif; }
</style>""", unsafe_allow_html=True)

st.title("Attribute Filler")
st.markdown('<p class="tagline">SEO copy → review-ready Target attributes, with the evidence behind every pick.</p>',
            unsafe_allow_html=True)

# ---------- sidebar ----------
with st.sidebar:
    st.header("Settings")
    stored = ""
    try:
        stored = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception:
        pass
    stored = stored or os.environ.get("ANTHROPIC_API_KEY", "")
    typed = st.text_input("Anthropic API key", type="password",
                          help="Enables the semantic matching pass. If set in the host's Secrets, leave this blank.")
    api_key = typed or stored
    use_ai = st.toggle("Use AI for implied matches & ranking", value=True)
    st.caption(("Key loaded from host ✓" if stored and not typed else "Model: `%s`" % C.MODEL)
               + " · edit mappings in `config.py`")

# ---------- helpers ----------
def save_tmp(uploaded):
    suffix = os.path.splitext(uploaded.name)[1]
    f = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    f.write(uploaded.getbuffer()); f.close()
    return f.name

# ---------- inputs ----------
st.subheader("1 · Load files")
c1, c2 = st.columns(2)
seo_up = c1.file_uploader("SEO data (.xlsx / .csv)", type=["xlsx", "xls", "csv"])
tpl_up = c2.file_uploader("Target category template (.xlsx)", type=["xlsx", "xls"])

if seo_up and tpl_up:
    seo_path, tpl_path = save_tmp(seo_up), save_tmp(tpl_up)
    schema = E.parse_template(tpl_path)
    seo = E.parse_seo(seo_path)
    st.session_state.update(schema=schema, seo=seo)

    nd = sum(1 for d in schema["dropdowns"].values() if d["is_dropdown"])
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Category", schema["cat_sheet"])
    m2.metric("Products", len(seo))
    m3.metric("Dropdown fields", nd)
    m4.metric("Bulk columns", sum(1 for h in schema["bulk_headers"] if h))

    st.subheader("2 · Fill attributes")
    if st.button("Fill attributes", type="primary"):
        key = api_key if use_ai else None
        prog = st.progress(0.0, "Filling…")
        results = []
        for i, s in enumerate(seo):
            results.append(E.fill_product(s, schema, api_key=key))
            prog.progress((i + 1) / len(seo), f"Filled {i+1}/{len(seo)}")
        prog.empty()
        st.session_state["results"] = results
        if use_ai and not api_key:
            st.info("No API key provided — used deterministic matching only. Add a key for smarter picks.")

# ---------- review ----------
if st.session_state.get("results"):
    schema = st.session_state["schema"]; seo = st.session_state["seo"]; results = st.session_state["results"]
    headers = [h for h in schema["bulk_headers"] if h]

    filled = sum(1 for r in results for h in headers if r.get(E.header_key(h)))
    total = len(results) * len(headers)
    st.subheader("3 · Review & edit")
    st.progress(filled / total, f"{filled}/{total} cells filled ({round(filled/total*100)}%)")

    edited_all = {}
    for pi, res in enumerate(results):
        title = seo[pi].get("item_name_target", f"Product {pi+1}")[:70]
        with st.expander(f"**{seo[pi].get('SKUs','SKU '+str(pi+1))}** — {title}", expanded=(pi == 0)):
            rows = []
            for h in headers:
                cell = res.get(E.header_key(h))
                dd = E.dropdown_for(schema, h)
                rows.append({
                    "Attribute": h,
                    "Value": cell["value"] if cell else "",
                    "Source": cell["source"] if cell else "",
                    "Evidence": "  ·  ".join(c.get("why", "") for c in cell["cells"]) if cell else "",
                    "Max": dd["max"] if dd else 1,
                })
            df = pd.DataFrame(rows)
            edited = st.data_editor(
                df, hide_index=True, use_container_width=True, key=f"ed{pi}",
                disabled=["Attribute", "Source", "Evidence", "Max"],
                column_config={"Value": st.column_config.TextColumn("Value", width="large")})
            edited_all[pi] = edited

    # ---------- export ----------
    st.subheader("4 · Export")
    if st.button("Build filled Target file", type="primary"):
        products_results = []
        for pi in range(len(results)):
            ed = edited_all[pi]
            products_results.append({E.header_key(r["Attribute"]): {"value": str(r["Value"]) if r["Value"] else ""}
                                     for _, r in ed.iterrows()})
        out = os.path.join(tempfile.gettempdir(), "target-filled.xlsx")
        E.write_workbook(schema, products_results, out)
        with open(out, "rb") as f:
            st.download_button("⬇ Download target-filled.xlsx", f.read(),
                               file_name="target-filled.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.success("Built with your template's tabs and dropdown validation preserved.")
else:
    st.caption("Upload both files to begin. Everything about *how* fields map lives in config.py — edit it any time.")
