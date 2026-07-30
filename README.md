# Target Template Filler (v2)

Upload your SEO feed (.xlsx/.csv) and a Target category template (.xlsx), pick the category,
and download the **filled template** (Bulk Product Data tab), with QA issues highlighted yellow.

## What it does
- Fills only NON-grey template columns (+ images & bullets), per Target's color coding.
- Matches dropdown values from the template's own lists (never invents a value).
- Trusts the product TITLE over feed columns when they conflict.
- Leaves compliance fields (Prop 65, PFAS Restriction, Cookware Disclosure) BLANK and flags them.
- QA (all yellow): main + 4 images required, 5 bullets required, title >150, description <150, barcode not 12 digits.

## Run / deploy
pip install -r requirements.txt ; streamlit run app.py
Deploy free on Streamlit Community Cloud from a GitHub repo; set ANTHROPIC_API_KEY in Secrets.

## Edit rules
Everything adjustable is in `config.py` (aliases, human-only fields, QA toggles). No other file needs editing.
