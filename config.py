"""
config.py  —  settings you can edit. No product values are hardcoded here.
"""
MODEL = "claude-sonnet-4-6"          # Claude model for the judgment layer
EDITORIAL_CAP = 3                    # max picks for descriptive multi-selects
DELIMITER = "|"
FUZZY_VALIDATE = 88                  # spelling-tolerance when matching feed value -> dropdown
FREE_TEXT_MARKERS = {"TEXT", "INTEGER", "NUMBER", "NA", "N/A", ""}

# Fields that are legal/compliance attestations — NEVER auto-filled. Left blank + flagged.
HUMAN_ONLY = [
    "Prop 65", "PFAS Restriction", "Cookware Disclosure",
    "Cookware Disclosure Chemicals", "Reason Chemical Added", "Warranty Description",
]

# Direct field mapping: Target header  ->  list of possible feed column names (first match wins).
# Covers DEMDACO / Walmart / Amazon style feeds. Add aliases here anytime.
DIRECT_ALIASES = {
    "Partner SKU":   ["item_sku", "SKU", "external_id", "Partner SKU"],
    "Barcode":       ["UPC/Barcode", "UPC", "Barcode", "item_type", "GTIN"],
    "Brand":         ["brand_name", "Brand Name", "brand", "Manufacturer"],
    "Product Title": ["Item name", "item_name_target", "Product Name", "item_name", "Title"],
    "Description":   ["product_description", "Site Description", "description", "Long Description"],
    "Main Image":    ["main_image_url", "Main Image URL", "Hero Image"],
}
# positional groups: Target header prefix -> ordered feed column name templates
IMAGE_ALIASES  = ["other_image_url{}", "Additional Image URL {}", "Additional Image URL ({})"]
BULLET_ALIASES = ["bullet_point{}", "Key Features {}", "Key Feature {}"]
PACKAGE_ALIASES = {
    "Package Height": ["package_height"], "Package Width": ["package_width"],
    "Package Depth":  ["package_length", "package_depth"], "Package Weight": ["package_weight"],
}

# QA highlight rules (all yellow). Toggle any off by setting False.
QA = {
    "require_main_plus_4_images": True,   # Main + Additional 1-4 must be present
    "require_5_bullets": True,
    "title_max_150": True,
    "description_min_150": True,
    "barcode_must_be_12_digits": True,
}
