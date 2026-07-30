"""
app.py — Streamlit UI for the Target template filler (v2).
Run: streamlit run app.py
"""
import tempfile, os
import streamlit as st
import pandas as pd
import engine as E
import config as C

st.set_page_config(page_title="Target Template Filler", page_icon="🎯", layout="wide")
st.title("Target Template Filler")
st.caption("Upload your SEO feed + a category template → get the filled template back, with QA flags in yellow.")

with st.sidebar:
    st.header("Settings")
    stored = ""
    try: stored = st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception: pass
    stored = stored or os.environ.get("ANTHROPIC_API_KEY", "")
    typed = st.text_input("Anthropic API key", type="password",
                          help="Powers the smart dropdown matching. If set in host Secrets, leave blank.")
    api_key = typed or stored
    st.caption(("Key loaded ✓" if stored and not typed else f"Model: {C.MODEL}") + " · rules in config.py")
    st.markdown("**Never auto-filled (flag only):** " + ", ".join(C.HUMAN_ONLY))

def save_tmp(up):
    f = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(up.name)[1])
    f.write(up.getbuffer()); f.close(); return f.name

st.subheader("1 · Upload")
c1, c2 = st.columns(2)
feed_up = c1.file_uploader("SEO feed (.xlsx / .csv)", type=["xlsx", "xls", "csv"])
tpl_up  = c2.file_uploader("Target category template (.xlsx)", type=["xlsx", "xls"])

if feed_up and tpl_up:
    feed_path, tpl_path = save_tmp(feed_up), save_tmp(tpl_up)
    schema = E.parse_template(tpl_path)
    hdr, feed = E.read_feed(feed_path)
    catkey, cats = E.categories(feed)

    st.subheader("2 · Choose the category to fill")
    if cats:
        pick = st.selectbox("Category (from the feed's Category Info column)", cats)
        rows = [r for r in feed if r.get(catkey) == pick]
    else:
        st.info("No 'Category Info' column found — using all feed rows.")
        rows = feed
    nd = sum(1 for d in schema["dropdowns"].values() if d["is_dropdown"])
    m1, m2, m3 = st.columns(3)
    m1.metric("Products to fill", len(rows)); m2.metric("Template columns", sum(1 for h in schema["headers"] if h))
    m3.metric("Dropdown fields", nd)

    if st.button("Fill template", type="primary"):
        prog = st.progress(0.0, "Filling…"); built = []
        for i, r in enumerate(rows):
            built.append(E.build_row(r, schema, api_key=api_key))
            prog.progress((i+1)/len(rows), f"{i+1}/{len(rows)}")
        prog.empty()
        out = os.path.join(tempfile.gettempdir(), "filled_" + os.path.basename(tpl_up.name))
        _, flags = E.write_filled(schema, built, out)
        st.session_state.update(out=out, flags=flags, built=built, schema=schema, rows=rows)
        if api_key == "": st.warning("No API key — dropdown fields were left to deterministic matching only. Add a key for full results.")

if st.session_state.get("out"):
    schema = st.session_state["schema"]; built = st.session_state["built"]; flags = st.session_state["flags"]
    st.subheader("3 · Review & download")
    with open(st.session_state["out"], "rb") as f:
        st.download_button("⬇ Download filled template (.xlsx)", f.read(),
                           file_name=os.path.basename(st.session_state["out"]),
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.markdown("**QA flags (highlighted yellow in the file):**")
    if flags:
        st.dataframe(pd.DataFrame(flags, columns=["Product #", "Field", "Reason"]), hide_index=True, use_container_width=True)
    else:
        st.success("No QA issues flagged.")
    st.caption("Compliance fields (Prop 65, PFAS, Cookware Disclosure) are intentionally left blank for you to confirm.")
else:
    st.caption("Upload both files, choose a category, then Fill. The download is your template with the Bulk Product Data tab filled in.")
