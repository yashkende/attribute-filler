"""
config.py  —  THE FILE YOU EDIT.
=================================
Everything about *how* SEO data maps onto a Target template lives here.
The engine (engine.py) reads these rules; you should almost never need to touch engine.py.

Header names below are matched loosely (case / punctuation / spacing ignored),
so "Health Application", "health_application" and "Health  Application*" all match.

To adjust behaviour later, edit the dicts/lists in THIS file only.
"""

# 1) MODEL used for the semantic (closed-set) matching pass.
#    Change this string if you want a different Claude model.
MODEL = "claude-sonnet-4-6"

# 2) EDITORIAL_CAP — for descriptive multi-selects (e.g. Health Application) the
#    template may allow up to 15, but we deliberately keep it tight. Default here.
EDITORIAL_CAP = 3

# 3) SEO_TEXT_FIELDS — the SEO columns that get concatenated into the "evidence blob"
#    the semantic matcher reads. Order doesn't matter; missing columns are skipped.
SEO_TEXT_FIELDS = [
    "item_name_target", "product_benefit",
    "bullet_point1", "bullet_point2", "bullet_point3", "bullet_point4", "bullet_point5",
    "generic_keywords", "product_description",
    "specific_uses_for_product", "recommended_uses_for_product",
]

# 4) DIRECT_MAPS — Target header  ->  SEO column.
#    Copied verbatim from the SEO file. Used for BOTH free-text fields (package dims,
#    title, images...) AND dropdown fields whose value comes straight from a SEO column
#    (Product Form, primary flavors...). For dropdown fields the engine validates the
#    value against the allowed list before writing.
DIRECT_MAPS = {
    "Partner SKU": "SKUs",
    "Barcode": "item_type",
    "Description": "product_description",
    "Main Image": "main_image_url",
    "Product Title": "item_name_target",
    "Product Form": "item_form",
    "primary flavors": "flavor_name",
    "primary dietary ingredient": "primary_supplement_type1",
    "Package Depth": "package_length",
    "Package Height": "package_height",
    "Package Width": "package_width",
    "Package Weight": "package_weight",
    "Package Quantity": "unit_count",
    "Net Contents Quantity": "unit_count",
    # bullets
    "Bullet Feature 1": "bullet_point1", "Bullet Feature 2": "bullet_point2",
    "Bullet Feature 3": "bullet_point3", "Bullet Feature 4": "bullet_point4",
    "Bullet Feature 5": "bullet_point5",
    # additional images (positional)
    "Additional Image 1": "other_image_url1", "Additional Image 2": "other_image_url2",
    "Additional Image 3": "other_image_url3", "Additional Image 4": "other_image_url4",
    "Additional Image 5": "other_image_url5", "Additional Image 6": "other_image_url6",
    "Additional Image 7": "other_image_url7", "Additional Image 8": "other_image_url8",
}

# 5) CONSTANTS — Target header -> fixed value written for every product.
CONSTANTS = {
    "Relationship (VAP, VC, SA)": "SA",
    "Listing Action (List or Unlist)": "List",
    "Legally Required Information": "Healthcare Disclaimer",
    "Manufacturer Suggested Age": "Adult",
    "Targeted Audience": "Adult",
    "Prop 65": "No",
    "allergy statement, contains": "Does Not Contain Any of the 9 Major Allergens",
}

# 6) SEMANTIC_FIELDS — dropdown headers filled by the AI closed-set matcher.
#    value = per-field cap (None -> use EDITORIAL_CAP).
SEMANTIC_FIELDS = {
    "Health Application": None,
    "food features undefined by FDA/USDA": None,
    "food claims defined by FDA/USDA": None,
    "health and beauty subtype": None,
}

# 7) DERIVED — headers filled by a named rule in engine.py (see RULES there).
#    Add a header here and implement its function in engine.DERIVATIONS.
DERIVED = {
    "Gender": "gender_from_title",           # Women/Men -> Gender Neutral, else Men/Women
    "Import Description": "import_from_origin",  # country_of_origin -> imported / made in the USA
    "Brand": "brand_from_title",             # first word(s) of the title / brand column
    "product warning": "warnings_from_safety",   # match SEO safety text to warning dropdown
}

# 8) SKIP — headers to always leave blank (huge irrelevant lists, or human-only fields).
SKIP = ["License Personality", "License Property", "Variation Theme", "Variation Value",
        "Parent SKU", "Parent Image", "Parent Title", "Secondary Brand"]

# 9) DELIMITER for multi-select cells. Target says "use | as delimiter".
#    Set to " | " if you prefer spaces around the pipe.
DELIMITER = "|"

# 10) Free-text markers in the dropdown tab — a header whose only "values" are these
#     is treated as free-text (fill directly, no closed-set check).
FREE_TEXT_MARKERS = {"TEXT", "INTEGER", "NUMBER", "NA", "N/A", ""}

# 11) FORCE_FREE_TEXT — headers to always write directly from SEO, even though the
#     category tab lists something for them. Use for measurement/quantity fields where
#     the "dropdown" is really just the UNIT (Inches, Pounds, mg...), not a value list.
FORCE_FREE_TEXT = [
    "Package Depth", "Package Height", "Package Width", "Package Weight",
    "Package Quantity", "Net Contents Quantity", "net weight",
]

# 12) Fuzzy threshold (0-100) for validating a direct-mapped value against a dropdown,
#     so "Unflavoured" (UK) still matches "Unflavored" (US). Lower = more lenient.
FUZZY_VALIDATE = 88
