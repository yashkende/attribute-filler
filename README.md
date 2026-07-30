# Attribute Filler — Target

Turns an SEO data file into a filled Target category template. Every dropdown value is
chosen only from the template's own allowed values, capped per field, joined with `|`.
Descriptive multi-selects (e.g. Health Application) are picked by a semantic pass; free-text
fields (package dimensions, images, bullets) are filled directly from the SEO columns.

## Setup

```bash
pip install -r requirements.txt
export ANTHROPIC_API_KEY=sk-...      # optional; can also paste it in the sidebar
streamlit run app.py
```

Open the URL Streamlit prints, upload your **SEO file** and your **Target template**, click
**Fill attributes**, review/edit inline, then **Download**.

## How it works

| File | Role |
|---|---|
| `app.py` | Streamlit UI — upload, review grid, export. |
| `engine.py` | Core: parse template + SEO, match, derive, write. Rarely needs editing. |
| `config.py` | **All mapping rules. This is the file you edit.** |

The template parser expects the category tab in the format your file uses: row 1 = attribute
name (`*` = required), row 2 = `Max Selections N (use | as delimiter)` for multi-selects,
row 3+ = allowed values. `TEXT` / `INTEGER` / `NUMBER` / `NA` mark a field as free-text.

## Updating mappings (the common case)

Everything lives in `config.py`, matched by header name (case/spacing/`*` ignored):

- **New direct field** → add to `DIRECT_MAPS`: `"Target Header": "seo_column"`.
- **A measurement/quantity that shouldn't check the dropdown** → add its header to `FORCE_FREE_TEXT`.
- **A fixed value for every product** → add to `CONSTANTS`.
- **A field the AI should pick from the dropdown** → add to `SEMANTIC_FIELDS` (`None` = default cap).
- **Change how many values a descriptive field gets** → `EDITORIAL_CAP`, or a per-field number in `SEMANTIC_FIELDS`.
- **A field needing custom logic** → add to `DERIVED` and implement the function in `engine.DERIVATIONS`.
- **Delimiter with spaces** → set `DELIMITER = " | "`.
- **Different model** → set `MODEL`.

No other file needs to change for any of the above.

## Notes

- Without an API key the tool still runs, using deterministic matching only (noisier on
  descriptive fields). Add the key for the semantic pass.
- Compliance warnings are matched from each product's own `safety_warning` text, not a blanket
  default, so product-specific cautions (e.g. turmeric → liver) are picked up when present.
- The exported file reloads your original template, so its tabs and cell validation are preserved.
