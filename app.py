import base64
import copy
import datetime
import io
import json
import os
import re
import zipfile
import rarfile
import openpyxl
import pandas as pd
from PIL import Image
from pydantic import BaseModel, Field
from rapidfuzz import fuzz, process
import requests
import streamlit as st
from google import genai
from google.genai import types

DB_FILE = "catalog_db.json"

st.set_page_config(page_title="Apparel Multi-Marketplace Hub V3 (AI-Powered)", layout="wide")


# ==============================================================================
# PYDANTIC SCHEMAS FOR STRUCTURED AI OUTPUT & 2-PASS VERIFICATION
# ==============================================================================
class ColorVariantAI(BaseModel):
    color_name: str = Field(description="Specific color name from allowed colors list, e.g., Navy Blue, Maroon, Mustard")
    color_map: str = Field(description="Standard Amazon color map bucket, e.g., Blue, Red, Yellow")


class OverridePair(BaseModel):
    column_name: str = Field(description="Exact column header name from the marketplace template")
    value: str = Field(description="Prefilled value matching allowed options or free text")


class FieldConfidence(BaseModel):
    field_name: str = Field(description="Field name: fabric, top_pattern, print_type, neck, sleeve_length, shape, top_length, weave, wash_care, occasion, package_contains, mrp, selling_price")
    confidence: float = Field(description="Confidence score between 0.0 and 1.0")
    reason: str = Field(description="Short visual or text reason for this confidence score")


class Pass1ExtractionSchema(BaseModel):
    design_code: str = Field(description="SKU or Design code extracted from text notes or archive filename")
    title_core: str = Field(description="Unique, SEO-rich core product title without brand name (e.g., 'Floral Cotton Embroidered Kurta Set with Pants')")
    fabric: str
    top_pattern: str
    print_type: str
    neck: str
    sleeve_length: str
    shape: str
    top_length: str
    weave: str
    wash_care: str
    occasion: str
    mrp: int = Field(default=3999)
    selling_price: int = Field(default=1499)
    hsn: str = Field(default="62114210")
    package_contains: str
    sizes: list[str] = Field(default_factory=lambda: ["M", "L", "XL", "2XL", "3XL"])
    description: str = Field(description="Unique, conversion-focused 4-5 sentence product description tailored specifically to this garment's visual details")
    bullet_points: list[str] = Field(description="4 to 5 unique, compelling Amazon feature-benefit bullet points specific to this style")
    detected_colors: list[ColorVariantAI]
    field_confidences: list[FieldConfidence]
    amazon_overrides: list[OverridePair] = Field(default_factory=list)
    myntra_overrides: list[OverridePair] = Field(default_factory=list)


class Pass2VerificationCorrection(BaseModel):
    field_name: str = Field(description="Core field name being verified or corrected")
    verified_value: str = Field(description="Verified or corrected value after close visual inspection")
    confidence: float = Field(description="Updated confidence score between 0.0 and 1.0")
    verification_note: str = Field(description="Explanation of why the value was confirmed or changed based on the garment photos")


class Pass2VerificationSchema(BaseModel):
    verification_summary: str = Field(description="1-2 sentence summary of the visual verification pass")
    corrections_and_confidences: list[Pass2VerificationCorrection]
    refined_title_core: str = Field(description="Refined title_core incorporating any visual corrections")


# ==============================================================================
# GITHUB PERSISTENT SYNC (SECRETS-ENABLED)
# ==============================================================================
def get_github_headers():
    token = st.secrets.get("GITHUB_TOKEN", None)
    if token:
        return {
            "Authorization": f"token {token}",
            "Accept": "application/vnd.github.v3+json",
        }
    return None


DEFAULT_BULLETS = [
    "1. Elegant Design: Features sophisticated embroidery and styling for everyday and festive elegance.",
    "2. Soft & Breathable Fabric: Crafted from lightweight fabric offering all-day comfort.",
    "3. Versatile Occasion: Ideal for casual outings, office wear, family gatherings, and celebrations.",
    "4. Easy Care & Lasting Style: Durable stitching and long-lasting fabric quality.",
]

SEO_RESEARCHED_GENERIC_KEYWORDS = (
    "two piece suit set coord dress stylish co ord sets cord coords dresses a line neck ords "
    "long salwar trendy new printed latest design traditional suits ladies daily rayon festive "
    "kutis indian kutties v kurthi fashion mul weddings floral print"
)

# Default Meesho Size Chart (per size in inches; Dupatta Length in meters)
MEESHO_DEFAULT_SIZE_CHART = {
    "S": {
        "Variation": "S",
        "Bust Size": "36",
        "Kurta Waist Size": "33",
        "Kurta Hip Size": "38",
        "Shoulder Size": "14",
        "Kurta Length Size": "44",
        "Top Length Size": "44",
        "Bottom Length Size": "37",
        "Bottom Waist Size": "28",
        "Bottom Hip Size": "38",
        "Dupatta Length Size": "2.1",
    },
    "M": {
        "Variation": "M",
        "Bust Size": "38",
        "Kurta Waist Size": "35",
        "Kurta Hip Size": "40",
        "Shoulder Size": "14.5",
        "Kurta Length Size": "44",
        "Top Length Size": "44",
        "Bottom Length Size": "37",
        "Bottom Waist Size": "30",
        "Bottom Hip Size": "40",
        "Dupatta Length Size": "2.1",
    },
    "L": {
        "Variation": "L",
        "Bust Size": "40",
        "Kurta Waist Size": "37",
        "Kurta Hip Size": "42",
        "Shoulder Size": "15",
        "Kurta Length Size": "44",
        "Top Length Size": "44",
        "Bottom Length Size": "37",
        "Bottom Waist Size": "32",
        "Bottom Hip Size": "42",
        "Dupatta Length Size": "2.1",
    },
    "XL": {
        "Variation": "XL",
        "Bust Size": "42",
        "Kurta Waist Size": "39",
        "Kurta Hip Size": "44",
        "Shoulder Size": "15.5",
        "Kurta Length Size": "44",
        "Top Length Size": "44",
        "Bottom Length Size": "37",
        "Bottom Waist Size": "34",
        "Bottom Hip Size": "44",
        "Dupatta Length Size": "2.1",
    },
    "2XL": {
        "Variation": "XXL",
        "Bust Size": "44",
        "Kurta Waist Size": "41",
        "Kurta Hip Size": "46",
        "Shoulder Size": "16",
        "Kurta Length Size": "44",
        "Top Length Size": "44",
        "Bottom Length Size": "37",
        "Bottom Waist Size": "36",
        "Bottom Hip Size": "46",
        "Dupatta Length Size": "2.1",
    },
    "3XL": {
        "Variation": "3XL",
        "Bust Size": "46",
        "Kurta Waist Size": "43",
        "Kurta Hip Size": "48",
        "Shoulder Size": "16.5",
        "Kurta Length Size": "44",
        "Top Length Size": "44",
        "Bottom Length Size": "37",
        "Bottom Waist Size": "38",
        "Bottom Hip Size": "48",
        "Dupatta Length Size": "2.1",
    },
}


def build_default_myntra_style_note(brand: str, raw_fabric: str, neck: str) -> str:
    return (
        f"Step into elegance with this mesmerizing Kurta set by {brand}. "
        f"Whether you are heading to a family dinner or a festive celebration, the lush {raw_fabric} fabric "
        f"creates a look that is both traditional and trendy. The {neck or 'classic'} neckline adds a touch of modern grace, "
        f"while the flattering silhouette ensures you stay comfortable all day long. "
        f"Pair this ensemble with oxidized jewelry and block heels for a complete festive look."
    )


def normalize_db_records(data):
    for k, v in data.items():
        if "color_variants" not in v:
            v["color_variants"] = [
                {
                    "color_name": v.get("color", "White"),
                    "color_map": v.get("color", "White"),
                    "images": v.get("images", []),
                }
            ]
        if "top_length" not in v:
            v["top_length"] = "Knee Length"
        if "bullet_points" not in v or not isinstance(v["bullet_points"], list) or not v["bullet_points"]:
            v["bullet_points"] = list(DEFAULT_BULLETS)
        if "field_confidences" not in v or not isinstance(v["field_confidences"], dict):
            v["field_confidences"] = {}
        if "amazon_overrides" not in v:
            v["amazon_overrides"] = {}
        if "myntra_overrides" not in v:
            v["myntra_overrides"] = {}
        if "meesho_overrides" not in v:
            v["meesho_overrides"] = {}

        for ovr_key in ("amazon_overrides", "myntra_overrides", "meesho_overrides"):
            v[ovr_key] = {
                k2: val
                for k2, val in v.get(ovr_key, {}).items()
                if not str(val).strip().upper().startswith("INDIRECT(")
            }
    return data


def load_db():
    headers = get_github_headers()
    if headers and "REPO_NAME" in st.secrets:
        repo = st.secrets["REPO_NAME"]
        fpath = st.secrets.get("FILE_PATH", "catalog_db.json")
        branch = st.secrets.get("BRANCH", "main")
        url = f"https://api.github.com/repos/{repo}/contents/{fpath}?ref={branch}"
        try:
            r = requests.get(url, headers=headers, timeout=10)
            if r.status_code == 200:
                content_b64 = r.json().get("content", "")
                data_str = base64.b64decode(content_b64).decode("utf-8")
                return normalize_db_records(json.loads(data_str))
        except Exception:
            pass

    if os.path.exists(DB_FILE):
        with open(DB_FILE, "r") as f:
            try:
                return normalize_db_records(json.load(f))
            except Exception:
                return {}
    return {}


def save_db(data):
    with open(DB_FILE, "w") as f:
        json.dump(data, f, indent=2)

    headers = get_github_headers()
    if headers and "REPO_NAME" in st.secrets:
        repo = st.secrets["REPO_NAME"]
        fpath = st.secrets.get("FILE_PATH", "catalog_db.json")
        branch = st.secrets.get("BRANCH", "main")
        url = f"https://api.github.com/repos/{repo}/contents/{fpath}"
        try:
            r_get = requests.get(url + f"?ref={branch}", headers=headers, timeout=10)
            sha = r_get.json().get("sha", None) if r_get.status_code == 200 else None

            content_str = json.dumps(data, indent=2)
            content_b64 = base64.b64encode(content_str.encode("utf-8")).decode("utf-8")

            payload = {
                "message": "Auto-sync catalog update from Streamlit Hub V3",
                "content": content_b64,
                "branch": branch,
            }
            if sha:
                payload["sha"] = sha

            r_put = requests.put(url, headers=headers, json=payload, timeout=10)
            if r_put.status_code in [200, 201]:
                st.toast("✅ Saved permanently to GitHub!", icon="🎉")
            else:
                st.error(f"GitHub Sync Error: {r_put.status_code} - {r_put.text}")
        except Exception as e:
            st.error(f"GitHub Sync Connection Failed: {e}")


db = load_db()

# ==============================================================================
# BASE MAPPERS & FALLBACK DROPDOWNS
# ==============================================================================
COLOR_MAPPER = {
    "White": "White", "Off White": "Off White", "Cream": "Off White",
    "Beige": "Beige", "Black": "Black", "Navy Blue": "Blue", "Blue": "Blue",
    "Teal": "Turquoise", "Turquoise Blue": "Turquoise", "Green": "Green",
    "Olive": "Green", "Mehendi Green": "Green", "Sea Green": "Green",
    "Lime Green": "Green", "Mustard": "Yellow", "Yellow": "Yellow",
    "Maroon": "Red", "Red": "Red", "Burgundy": "Red", "Wine": "Red",
    "Rust": "Orange", "Orange": "Orange", "Coral": "Pink", "Peach": "Pink",
    "Pink": "Pink", "Rani Pink": "Pink", "Fuchsia": "Pink", "Magenta": "Pink",
    "Purple": "Purple", "Lavender": "Purple", "Mauve": "Purple",
    "Brown": "Brown", "Coffee Brown": "Brown", "Charcoal": "Grey",
    "Grey": "Grey", "Gold": "Gold", "Silver": "Silver", "Bronze": "Bronze",
    "Copper": "Bronze", "Multi": "Multicolor", "Other / Custom...": "Other / Custom...",
}

FABRIC_MAPPER = {
    "Pure Cotton": "Cotton", "Cotton Blend": "Cotton Blend",
    "Cotton Silk": "Silk Blend", "Silk Blend": "Silk Blend",
    "Georgette": "Georgette", "Chanderi": "Chanderi", "Rayon": "Rayon",
    "Organza": "Organza", "Tissue": "Tissue", "Modal": "Modal",
    "Satin": "Satin", "Linen Blend": "Linen Blend",
}

LENGTH_MAPPER = {
    "Knee Length": ("Knee Length", "Knee Length"),
    "Calf Length": ("Calf Length", "Calf Length"),
    "Above Knee": ("Above Knee", "Mid Thigh Length"),
    "Floor Length": ("Floor Length", "Floor Length"),
    "Ankle Length": ("Calf Length", "Ankle Length"),
    "Short / Hip Length": ("Short", "Hip Length"),
    "Other / Custom...": ("Knee Length", "Knee Length"),
}

AMAZON_SIZE_MAP = {
    "XS": "XS (x_s)", "S": "S (s)", "M": "M (m)", "L": "L (l)",
    "XL": "XL", "2XL": "2XL (2x_l)", "XXL": "2XL (2x_l)",
    "3XL": "3XL", "4XL": "4XL", "5XL": "5XL"
}

AMAZON_EXACT_DESCRIPTION = (
    "Elevate your ethnic with this elegant Women's Kurta , designed to blend comfort with timeless style. "
    "Made from a soft and breathable  fabric, this Kurta featuring delicate white floral embroidery on the sleeves and neckline, "
    "for a refined look. The neck design, 3/4 elasticated sleeves, provide effortless comfort while maintaining a flattering look. "
    "Whether you're dressing for work, casual outings, festive occasions, family gatherings, or travel, this kurta keeps you looking "
    "polished throughout the day. Style it with statement earrings, bangles, and sandals for a graceful ethnic, or keep it minimal for a chic everyday look."
)

DROPDOWNS = {
    "colors": list(COLOR_MAPPER.keys()),
    "amazon_color_maps": [
        "Beige", "Black", "Blue", "Bronze", "Brown", "Clear", "Gold",
        "Green", "Grey", "Metallic", "Multicolor", "Off White", "Orange",
        "Pink", "Purple", "Red", "Silver", "Turquoise", "White", "Yellow",
    ],
    "top_lengths": list(LENGTH_MAPPER.keys()),
    "fabrics": list(FABRIC_MAPPER.keys()) + ["Other / Custom..."],
    "top_patterns": [
        "Embroidered", "Printed", "Solid", "Woven Design", "Yoke Design",
        "Self Design", "Striped", "Checked", "Colourblocked", "Other / Custom...",
    ],
    "print_types": [
        "Floral", "Geometric", "Paisley", "Ethnic Motifs", "Abstract", "Solid",
        "Tribal", "Chevron", "Tie and Dye", "Polka Dot", "Other / Custom...",
    ],
    "neck_styles": [
        "V-Neck", "Round Neck", "Mandarin Collar", "Sweetheart Neck", "Boat Neck",
        "Square Neck", "Halter Neck", "Shirt Collar", "Scoop Neck", "Keyhole Neck",
        "Other / Custom...",
    ],
    "sleeve_lengths": [
        "Three-Quarter Sleeves", "Short Sleeves", "Long Sleeves", "Sleeveless",
        "Other / Custom...",
    ],
    "shapes": [
        "Straight", "A-Line", "Anarkali", "Flared", "Kaftan", "Pathani",
        "Other / Custom...",
    ],
    "weave_types": [
        "Machine Weave", "Handloom", "Regular", "Knitted", "Powerloom",
        "Other / Custom...",
    ],
    "wash_cares": [
        "Dry Clean", "Hand Wash", "Machine Wash", "Dry Clean Only",
        "Hand Wash Only", "Other / Custom...",
    ],
    "occasions": [
        "Festive", "Casual", "Daily", "Party", "Wedding", "Fusion", "Work",
        "Other / Custom...",
    ],
    "packages": [
        "1 Kurta, 1 Pant", "1 Kurta, 1 Pant, 1 Dupatta", "1 Kurta",
        "1 Kurta, 1 Salwar", "1 Kurta, 1 Palazzo", "1 Kurta, 1 Sharara, 1 Dupatta",
        "Other / Custom...",
    ],
}

BLANK_MARKER = "__BLANK__"
BLANK_LABEL = "⛔ Leave blank"
CUSTOM_LABEL = "✏️ Custom value..."
BLANK_TEXT = "[blank]"

LOW_CONFIDENCE_THRESHOLD = 0.80


# ==============================================================================
# DYNAMIC TEMPLATE INTROSPECTION & DROPDOWN EXTRACTOR (AMAZON, MYNTRA, MEESHO)
# ==============================================================================
def _cells_from_range(ws, rng):
    rng = rng.replace("$", "")
    got = ws[rng]
    if not isinstance(got, tuple):
        got = ((got,),)
    out = []
    for row in got:
        for c in (row if isinstance(row, tuple) else (row,)):
            if c.value is not None and str(c.value).strip() != "":
                out.append(str(c.value).strip())
    return out


def _values_from_reference(wb, ref):
    ref = str(ref).strip()
    if ref.startswith("="):
        ref = ref[1:]
    if ref in wb.defined_names:
        ref = wb.defined_names[ref].attr_text
    if "!" not in ref:
        return []
    sheet_part, range_part = ref.rsplit("!", 1)
    sheet_name = sheet_part.strip("'").replace("''", "'")
    if sheet_name not in wb.sheetnames:
        return []
    try:
        vals = _cells_from_range(wb[sheet_name], range_part)
    except Exception:
        return []
    return list(dict.fromkeys(vals))


def resolve_excel_range(wb, formula_str, product_type="KURTA"):
    if not formula_str:
        return []
    f = str(formula_str).strip()
    if f.startswith("="):
        f = f[1:]

    if f.startswith('"') and f.endswith('"'):
        return [o.strip() for o in f[1:-1].split(",") if o.strip()]

    if f.upper().startswith("INDIRECT("):
        m = re.search(r'&\s*"([^"]+)"\s*\)\s*$', f)
        if not m:
            return []
        pt = (product_type or "").replace("-", "_").replace(" ", "")
        if pt[:1].isdigit():
            pt = "_" + pt
        return _values_from_reference(wb, pt + m.group(1))

    return _values_from_reference(wb, f)


def _locate_meesho_fill_sheet(wb, template_subtype=""):
    fill_sheets = [s for s in wb.sheetnames if "fill this" in s.lower()]
    if not fill_sheets:
        return wb.active
    if template_subtype and "dupatta" in template_subtype.lower():
        for s in fill_sheets:
            if "dupatta" in s.lower():
                return wb[s]
    if template_subtype and "bottomwear" in template_subtype.lower():
        for s in fill_sheets:
            if "dupatta" not in s.lower():
                return wb[s]
    return wb[fill_sheets[0]]


def _extract_meesho_validation_options(wb):
    """Maps clean Meesho field names -> dropdown option lists from 'Validation Sheet' or data validations."""
    opts_by_field = {}
    val_sheets = [s for s in wb.sheetnames if "validation" in s.lower() or "master" in s.lower()]
    for sname in val_sheets:
        v_ws = wb[sname]
        for c in range(1, v_ws.max_column + 1):
            h1 = str(v_ws.cell(1, c).value or "").strip()
            h2 = str(v_ws.cell(2, c).value or "").strip()
            header_key = h1 if h1 and not h1.lower().startswith("field type") else h2
            if not header_key:
                continue
            start_r = 3 if (h1 and not h1.lower().startswith("field type")) else 2
            vals = [
                str(v_ws.cell(r, c).value).strip()
                for r in range(start_r, v_ws.max_row + 1)
                if v_ws.cell(r, c).value is not None and str(v_ws.cell(r, c).value).strip() != ""
            ]
            if vals and header_key not in opts_by_field:
                opts_by_field[header_key] = list(dict.fromkeys(vals))
    return opts_by_field


def parse_marketplace_template(uploaded_file, platform="Amazon", meesho_subtype=""):
    uploaded_file.seek(0)
    wb = openpyxl.load_workbook(uploaded_file, data_only=True)

    if platform == "Meesho":
        ws = _locate_meesho_fill_sheet(wb, meesho_subtype)
        header_row = 3
        product_type = ""
    elif platform == "Myntra":
        ws = wb["Kurta Sets"] if "Kurta Sets" in wb.sheetnames else (wb["Kurtas"] if "Kurtas" in wb.sheetnames else wb.active)
        header_row = 3
        product_type = ""
    else:
        ws = wb["Template"] if "Template" in wb.sheetnames else wb.active
        header_row = 4
        product_type = "KURTA"

    schema = {}
    col_to_header = {}

    for col in range(1, ws.max_column + 1):
        raw_val = ws.cell(row=header_row, column=col).value
        if raw_val:
            h_name = str(raw_val).strip().splitlines()[0].strip() if platform == "Meesho" else str(raw_val).strip()
            if h_name and h_name not in schema and not h_name.lower().startswith("fields + description"):
                schema[h_name] = {"col_idx": col, "options": []}
                col_to_header[col] = h_name

    if platform == "Meesho":
        val_map = _extract_meesho_validation_options(wb)
        for h_name, meta in schema.items():
            if h_name in val_map:
                meta["options"] = val_map[h_name]
            elif val_map:
                m = process.extractOne(h_name, list(val_map.keys()), scorer=fuzz.WRatio)
                if m and m[1] >= 88:
                    meta["options"] = val_map[m[0]]
    else:
        if ws.data_validations and ws.data_validations.dataValidation:
            for dv in ws.data_validations.dataValidation:
                if dv.type == "list" and dv.formula1:
                    opts = resolve_excel_range(wb, dv.formula1, product_type)
                    if opts:
                        for cell_range in dv.sqref.ranges:
                            for c_idx in range(cell_range.min_col, cell_range.max_col + 1):
                                if c_idx in col_to_header:
                                    h_name = col_to_header[c_idx]
                                    if not schema[h_name]["options"]:
                                        schema[h_name]["options"] = opts

        for sname in wb.sheetnames:
            if any(w in sname.lower() for w in ["valid", "drop", "master", "value"]):
                v_ws = wb[sname]
                for col in range(1, min(v_ws.max_column + 1, 150)):
                    v_head = v_ws.cell(row=1, column=col).value or v_ws.cell(row=2, column=col).value
                    if v_head:
                        v_head_clean = str(v_head).strip()
                        matched_key = None
                        if v_head_clean in schema:
                            matched_key = v_head_clean
                        elif schema:
                            m = process.extractOne(v_head_clean, list(schema.keys()), scorer=fuzz.WRatio)
                            if m and m[1] >= 90:
                                matched_key = m[0]
                        if matched_key and not schema[matched_key]["options"]:
                            opts = []
                            for r in range(2, min(v_ws.max_row + 1, 500)):
                                cval = v_ws.cell(row=r, column=col).value
                                if cval is not None and str(cval).strip() and str(cval).strip() != v_head_clean:
                                    opts.append(str(cval).strip())
                            if opts:
                                schema[matched_key]["options"] = list(dict.fromkeys(opts))

    uploaded_file.seek(0)
    return schema


def snap_to_valid_option(target_val: str, options: list) -> str:
    if target_val is None or str(target_val).strip() == "":
        return ""
    target_str = str(target_val).strip()
    if not options:
        return target_str

    if target_str in options:
        return target_str

    lower_map = {o.lower(): o for o in options}
    if target_str.lower() in lower_map:
        return lower_map[target_str.lower()]

    best = process.extractOne(target_str, options, scorer=fuzz.WRatio)
    if best and best[1] >= 60:
        return best[0]
    return ""


def match_value_to_list(val: str, options: list, default_val: str = "") -> str:
    if not val or not options:
        return default_val
    clean_opts = [o for o in options if o != "Other / Custom..."]
    snapped = snap_to_valid_option(val, clean_opts)
    return snapped if snapped else default_val


# ==============================================================================
# PRE-EXPORT TEMPLATE DROPDOWN VALIDATOR & NEAREST-MATCH SANITIZER
# ==============================================================================
DOMAIN_DROPDOWN_FALLBACKS = {
    "occasion": ["Daily", "Ethnic", "Festive", "Party", "Casual"],
    "weave type": ["Machine Weave", "Handloom", "Knitted", "NA"],
    "top pattern": ["Printed", "Embroidered", "Solid", "Self Design", "Woven Design"],
    "bottom pattern": ["Solid", "Printed", "Embroidered", "Self Design", "NA"],
    "wash care": ["Hand Wash", "Machine Wash", "Dry Clean"],
    "net quantity (n)": ["Single", "Pack of 2", "Pack of 3"],
    "stitch type": ["Stitched", "Semi-Stitched", "Unstitched"],
}


def extract_column_allowed_options(wb, ws, header_row, product_type="KURTA"):
    """Collects allowed dropdown lists per header name from data validations and master/validation sheets."""
    col_to_header = {}
    header_options = {}

    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=header_row, column=col).value
        if val is not None and str(val).strip() != "":
            h_name = str(val).strip().splitlines()[0].strip()
            if h_name and not h_name.lower().startswith("fields + description"):
                col_to_header[col] = h_name
                header_options.setdefault(h_name, [])

    if ws.data_validations and ws.data_validations.dataValidation:
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list" and dv.formula1:
                opts = resolve_excel_range(wb, dv.formula1, product_type)
                if opts:
                    for cell_range in dv.sqref.ranges:
                        for c_idx in range(cell_range.min_col, cell_range.max_col + 1):
                            h_name = col_to_header.get(c_idx)
                            if h_name and not header_options[h_name]:
                                header_options[h_name] = list(dict.fromkeys(opts))

    for sname in wb.sheetnames:
        if sname == ws.title:
            continue
        if any(w in sname.lower() for w in ["master", "valid", "drop", "value", "lookup"]):
            m_ws = wb[sname]
            for m_col in range(1, m_ws.max_column + 1):
                h1 = str(m_ws.cell(1, m_col).value or "").strip()
                h2 = str(m_ws.cell(2, m_col).value or "").strip()
                md_hdr = h1 if h1 and not h1.lower().startswith("field type") else h2
                start_r = 3 if (h1 and not h1.lower().startswith("field type")) else 2
                vals = [
                    str(m_ws.cell(r, m_col).value).strip()
                    for r in range(start_r, m_ws.max_row + 1)
                    if m_ws.cell(r, m_col).value is not None and str(m_ws.cell(r, m_col).value).strip() != ""
                ]
                if not vals:
                    continue
                unique_vals = list(dict.fromkeys(vals))

                for h_name, existing_opts in header_options.items():
                    if existing_opts:
                        continue
                    h_low = h_name.lower()
                    matched = False
                    if md_hdr and md_hdr.lower() == h_low:
                        matched = True
                    elif h_low in DOMAIN_DROPDOWN_FALLBACKS:
                        overlap = len(
                            set(v.lower() for v in unique_vals)
                            & set(x.lower() for x in DOMAIN_DROPDOWN_FALLBACKS[h_low])
                        )
                        if overlap >= 1:
                            matched = True
                    if matched:
                        header_options[h_name] = unique_vals

    return {k: v for k, v in header_options.items() if v}


def find_nearest_dropdown_value(raw_val, allowed_options, field_hint=""):
    """Returns exact or nearest valid value from allowed_options, or None if no safe match exists."""
    if not allowed_options:
        return raw_val
    val_str = str(raw_val).strip()
    if not val_str:
        return raw_val

    if val_str in allowed_options:
        return val_str

    lower_map = {opt.lower(): opt for opt in allowed_options}
    if val_str.lower() in lower_map:
        return lower_map[val_str.lower()]

    hint_key = str(field_hint).strip().lower()
    for cand in DOMAIN_DROPDOWN_FALLBACKS.get(hint_key, []):
        if cand in allowed_options:
            if hint_key == "occasion" and val_str.lower() in {"casual", "everyday", "work"}:
                return cand
            if hint_key == "weave type" and val_str.lower() in {"regular", "normal", "standard"}:
                return cand

    best = process.extractOne(val_str, allowed_options, scorer=fuzz.WRatio)
    if best and best[1] >= 65:
        return best[0]

    best_sort = process.extractOne(val_str, allowed_options, scorer=fuzz.token_sort_ratio)
    if best_sort and best_sort[1] >= 65:
        return best_sort[0]

    for fallback_tok in ("NA", "Other", "Free Size"):
        if fallback_tok in allowed_options:
            return fallback_tok

    return None


def sanitize_workbook_against_dropdowns(wb, ws, header_row, start_row, end_row, product_type="KURTA"):
    """Validates and snaps all generated rows against allowed dropdown options before export."""
    col_options = {}
    col_headers = {}
    header_to_opts = extract_column_allowed_options(wb, ws, header_row, product_type=product_type)

    for col in range(1, ws.max_column + 1):
        h_val = ws.cell(row=header_row, column=col).value
        if h_val is not None:
            h_name = str(h_val).strip().splitlines()[0].strip()
            col_headers[col] = h_name
            if h_name in header_to_opts:
                col_options[col] = header_to_opts[h_name]

    fixes = []
    for r in range(start_row, end_row + 1):
        for col, allowed_opts in col_options.items():
            cell_val = ws.cell(row=r, column=col).value
            if cell_val is None or str(cell_val).strip() == "":
                continue
            snapped = find_nearest_dropdown_value(cell_val, allowed_opts, field_hint=col_headers.get(col, ""))
            if snapped is not None and str(snapped) != str(cell_val):
                ws.cell(row=r, column=col).value = snapped
                fixes.append({
                    "Row": r,
                    "Column": col_headers.get(col, f"Col {col}"),
                    "Original": str(cell_val),
                    "Snapped To": str(snapped),
                })
            elif snapped is None:
                ws.cell(row=r, column=col).value = None
                fixes.append({
                    "Row": r,
                    "Column": col_headers.get(col, f"Col {col}"),
                    "Original": str(cell_val),
                    "Snapped To": "<Cleared: No valid dropdown match>",
                })
    return fixes


# ==============================================================================
# ONE-WAY REACTIVE CASCADE: CORE ATTRIBUTES -> AMAZON, MYNTRA & MEESHO
# ==============================================================================
def compute_baseline_template_maps(core_dict, meesho_subtype="Kurta with Dupatta & Bottomwear"):
    d_code = core_dict.get("design_code", "NewStyle")
    t_core = core_dict.get("title_core", "Floral Cotton Embroidered Kurta Set with Pants")
    raw_fab = core_dict.get("fabric", "Pure Cotton")
    amz_fab = FABRIC_MAPPER.get(raw_fab, raw_fab)
    pat = core_dict.get("top_pattern", "Embroidered")
    prt = core_dict.get("print_type", "Floral")
    nck = core_dict.get("neck", "V-Neck")
    slv = core_dict.get("sleeve_length", "Three-Quarter Sleeves")
    amz_slv = "3/4 Sleeve" if "Three" in str(slv) else str(slv)
    shp = core_dict.get("shape", "Straight")
    user_top_len = core_dict.get("top_length", "Calf Length")
    len_tuple = LENGTH_MAPPER.get(user_top_len, (user_top_len, user_top_len))
    myn_len, amz_len = len_tuple[0], len_tuple[1]
    wev = core_dict.get("weave", "Machine Weave")
    wsh = core_dict.get("wash_care", "Dry Clean")
    occ = core_dict.get("occasion", "Festive")
    mrp = str(core_dict.get("mrp", 3999))
    sp = str(core_dict.get("selling_price", 1499))
    hsn = str(core_dict.get("hsn", "62114210"))
    pkg = core_dict.get("package_contains", "1 Kurta, 1 Pant")
    desc = core_dict.get("description", AMAZON_EXACT_DESCRIPTION)

    brand = "PERVAS"
    brand_email = "pervas0007@gmail.com"
    title_full = f"{brand} Women's {raw_fab} {pat} {t_core} ({d_code})"

    amz_base = {
        "Status": "Active",
        "Title": title_full,
        "SKU": f"{brand}-{d_code}-Parent",
        "Product Type": "KURTA",
        "Listing Action": "Create or Replace (Full Update)",
        "Parentage Level": "Child",
        "Parent SKU": f"{brand}-{d_code}-Parent",
        "Variation Theme Name": "SIZE/COLOR",
        "Item Name": title_full,
        "Brand Name": brand,
        "Product Id Type": "GTIN Exempt",
        "Model Name": str(d_code),
        "Part Number": str(d_code),
        "Manufacturer": brand_email,
        "Manufacturer Contact Information": brand_email,
        "Packer Contact Information": brand_email,
        "Product Description": desc,
        "Generic Keywords": SEO_RESEARCHED_GENERIC_KEYWORDS,
        "Lifestyle": "Casual" if occ in ["Casual", "Daily", "Work"] else "Ethnic",
        "Style": shp,
        "Fit Type": "Regular",
        "Department Name": "Womens",
        "Target Gender": "Female",
        "Age Range Description": "Adult",
        "Apparel Size System": "IN",
        "Apparel Size Class": "Alpha",
        "Shirt Size System": "IN",
        "Shirt Size Class": "Alpha",
        "Shirt Body Type": "Regular",
        "Special Size": "Standard",
        "Fabric Type": amz_fab,
        "Material": amz_fab,
        "Pattern": prt,
        "Design Name": pat,
        "Item Type Name": "KURTA",
        "Item Length Description": amz_len,
        "Occasion": occ,
        "Care Instructions": wsh,
        "Collar Style": nck,
        "Neck Style": nck,
        "Sleeve Length Description": amz_slv,
        "Weave Method": "Powerloom" if wev == "Machine Weave" else wev,
        "External Product Information Entity": "HSN Code",
        "External Product Information": hsn,
        "Standard Price": sp,
        "Maximum Retail Price": mrp,
        "Your Price INR (Sell on Amazon, IN)": sp,
        "Maximum Retail Price (Sell on Amazon, IN)": mrp,
        "Item Weight": "450.0",
        "Item Weight Unit": "Grams",
        "Country of Origin": "India",
        "Skip Offer": "No",
        "Item Condition": "New",
        "Offer Condition Note": "New",
        "Fulfillment Channel Code (IN)": "AMAZON_IN",
        "Number of Items": "1",
        "Item Length Longer Edge": "46.0",
        "Item Length Unit": "Centimeters",
        "Package Length": "25.0",
        "Package Length Unit": "Centimeters",
        "Package Width": "22.0",
        "Package Width Unit": "Centimeters",
        "Package Height": "3.0",
        "Package Height Unit": "Centimeters",
        "Package Weight": "450.0",
        "Package Weight Unit": "Grams",
    }

    myn_base = {
        "brand": brand,
        "vendorArticleName": f"{brand} {t_core}",
        "productDisplayName": f"{brand} {t_core}",
        "Manufacturer Name and Address with Pincode": "Pervas, 2087, The Palladium Mall, Yogi Chowk, Surat, Gujarat - 395010",
        "Packer Name and Address with Pincode": "Pervas, 2087, The Palladium Mall, Yogi Chowk, Surat, Gujarat - 395010",
        "Country Of Origin": "India",
        "articleType": "Kurta Sets" if "Pant" in pkg or "Sharara" in pkg or "Palazzo" in pkg or "Salwar" in pkg else "Kurtas",
        "is Standard Size present on Label": "Yes",
        "HSN": hsn,
        "MRP": mrp,
        "ISP": sp,
        "AgeGroup": "Adults-Women",
        "FashionType": "Fashion",
        "Usage": "Ethnic" if occ in ["Festive", "Wedding", "Party"] else "Casual",
        "Year": str(datetime.datetime.now().year),
        "Product Details": desc,
        "styleNote": build_default_myntra_style_note(brand, raw_fab, nck),
        "materialCareDescription": wsh,
        "Top Fabric": raw_fab,
        "Top Pattern": pat,
        "Neck": nck,
        "Sleeve Length": slv,
        "Top Shape": shp,
        "Top Length": myn_len,
        "Bottom Fabric": raw_fab,
        "Bottom Pattern": pat,
        "Bottom Closure": "Elasticated",
        "Waistband": "Elasticated",
        "Print or Pattern Type": prt,
        "Occasion": occ,
        "Weave Pattern": "Regular",
        "Weave Type": wev,
        "Wash Care": wsh,
        "Stitch": "Ready to Wear",
        "Add-Ons": "NA",
        "Number of Pockets": "NA",
        "Number of Items": "1",
        "Net Quantity Unit": "Piece",
        "Package Contains": pkg,
        "Net Quantity": "1",
    }

    has_dupatta = "dupatta" in (meesho_subtype or "").lower()
    meesho_brand = "Kurti Villa"
    meesho_base = {
        "Product Name": f"{meesho_brand} - {t_core}",
        "Meesho Price": sp,
        "Wrong/Defective Return Discount(₹)": "0",
        "MRP": mrp,
        "GST %": "5",
        "HSN ID": hsn,
        "Net Weight (gms)": "350",
        "Inventory": "100",
        "Country of Origin": "India",
        "Manufacturer Name": meesho_brand,
        "Manufacturer Address": "3015, Third Floor, The Palladium Mall, Yogi Chowk, Surat, Gujarat - 395010",
        "Manufacturer Pincode": "395010",
        "Packer Name": meesho_brand,
        "Packer Address": "3015, Third Floor, The Palladium Mall, Yogi Chowk, Surat, Gujarat - 395010",
        "Packer Pincode": "395010",
        "Importer Name": "Not Required",
        "Importer Address": "Not Required",
        "Importer Pincode": "Not Required",
        "Bottom Type": "Pants",
        "Bottomwear Fabric": raw_fab,
        "Dupatta Fabric": raw_fab if has_dupatta else "NA",
        "Fit/ Shape": shp,
        "Generic Name": "Kurti With Dupatta & Bottomwear" if has_dupatta else "Kurti With Bottomwear",
        "Kurta Fabric": raw_fab,
        "Length": myn_len,
        "Neck": nck,
        "Net Quantity (N)": "Single",
        "Occasion": occ,
        "Pattern": pat,
        "Print or Pattern Type": prt,
        "Sleeve Length": slv,
        "Stitch Type": "Stitched",
        "Brand Name": meesho_brand,
        "Brand": meesho_brand,
        "Product Description": desc,
        "Set Type": "Kurta with Dupatta and Bottomwear" if has_dupatta else "Kurta with Bottomwear",
        "Sleeve Styling": "Regular",
    }

    return amz_base, myn_base, meesho_base


def set_template_widget_value(platform_prefix, field_name, raw_value, schema_dict, allow_custom=False):
    w_key = f"{platform_prefix}_gran_{field_name}"
    cust_key = w_key + "__custom"
    meta = schema_dict.get(field_name, {})
    opts = meta.get("options", [])

    if raw_value == BLANK_MARKER:
        st.session_state[w_key] = BLANK_LABEL if opts else BLANK_TEXT
        return

    if opts:
        if allow_custom and raw_value is not None and str(raw_value).strip() != "":
            raw_str = str(raw_value).strip()
            lower_map = {o.lower(): o for o in opts}
            if raw_str.lower() in lower_map:
                st.session_state[w_key] = lower_map[raw_str.lower()]
            else:
                st.session_state[w_key] = CUSTOM_LABEL
                st.session_state[cust_key] = raw_str
        else:
            snapped = snap_to_valid_option(raw_value, opts)
            st.session_state[w_key] = snapped if snapped in opts else ""
    else:
        st.session_state[w_key] = "" if raw_value is None else str(raw_value)


def render_template_field(col_ui, platform_prefix, icon, fname, fmeta):
    w_key = f"{platform_prefix}_gran_{fname}"
    cust_key = w_key + "__custom"
    opts = fmeta.get("options", [])

    if opts:
        full_opts = ["", BLANK_LABEL] + opts + [CUSTOM_LABEL]
        if w_key not in st.session_state or st.session_state[w_key] not in full_opts:
            st.session_state[w_key] = ""
        choice = col_ui.selectbox(
            f"{icon} {fname}",
            options=full_opts,
            key=w_key,
            format_func=lambda x: "(auto)" if x == "" else x,
        )
        if choice == BLANK_LABEL:
            return BLANK_MARKER
        if choice == CUSTOM_LABEL:
            if cust_key not in st.session_state:
                st.session_state[cust_key] = ""
            return col_ui.text_input(f"↳ custom value for {fname}", key=cust_key).strip()
        return choice

    if w_key not in st.session_state:
        st.session_state[w_key] = ""
    txt = col_ui.text_input(f"{icon} {fname}", key=w_key, help=f"Type {BLANK_TEXT} to force this cell to stay empty.")
    if str(txt).strip().lower() == BLANK_TEXT:
        return BLANK_MARKER
    return txt


def get_current_core_values():
    def resolve_custom(sel_key, cust_key, default_v):
        sel = st.session_state.get(sel_key, default_v)
        return st.session_state.get(cust_key, default_v) if sel == "Other / Custom..." else sel

    raw_bullets = st.session_state.get("core_bullets_text", "\n".join(DEFAULT_BULLETS))
    bullets_list = [b.strip() for b in str(raw_bullets).splitlines() if b.strip()]
    if not bullets_list:
        bullets_list = list(DEFAULT_BULLETS)

    return {
        "design_code": st.session_state.get("core_design_code", "NewStyle"),
        "title_core": st.session_state.get("core_title_core", "Floral Cotton Embroidered Kurta Set with Pants"),
        "fabric": resolve_custom("core_fabric_sel", "core_fabric_cust", "Pure Cotton"),
        "top_pattern": resolve_custom("core_pattern_sel", "core_pattern_cust", "Embroidered"),
        "print_type": resolve_custom("core_print_sel", "core_print_cust", "Floral"),
        "neck": resolve_custom("core_neck_sel", "core_neck_cust", "V-Neck"),
        "sleeve_length": resolve_custom("core_sleeve_sel", "core_sleeve_cust", "Three-Quarter Sleeves"),
        "shape": resolve_custom("core_shape_sel", "core_shape_cust", "Straight"),
        "top_length": resolve_custom("core_length_sel", "core_length_cust", "Calf Length"),
        "weave": resolve_custom("core_weave_sel", "core_weave_cust", "Machine Weave"),
        "wash_care": resolve_custom("core_wash_sel", "core_wash_cust", "Dry Clean"),
        "occasion": resolve_custom("core_occ_sel", "core_occ_cust", "Festive"),
        "mrp": st.session_state.get("core_mrp", 3999),
        "selling_price": st.session_state.get("core_sp", 1499),
        "hsn": st.session_state.get("core_hsn", "62114210"),
        "package_contains": resolve_custom("core_pkg_sel", "core_pkg_cust", "1 Kurta, 1 Pant"),
        "sizes": st.session_state.get("core_sizes", ["M", "L", "XL", "2XL", "3XL"]),
        "description": st.session_state.get("core_desc", AMAZON_EXACT_DESCRIPTION),
        "bullet_points": bullets_list,
        "field_confidences": st.session_state.get("active_field_confidences", {}),
    }


def sync_all_core_to_templates(amz_schema, myn_schema, meesho_schema=None, ai_amz_ovr=None, ai_myn_ovr=None, ai_meesho_ovr=None, trust_custom=False):
    meesho_schema = meesho_schema or {}
    core_now = get_current_core_values()
    amz_base, myn_base, meesho_base = compute_baseline_template_maps(core_now)
    amz_ovr_keys = set(ai_amz_ovr.keys()) if (trust_custom and ai_amz_ovr) else set()
    myn_ovr_keys = set(ai_myn_ovr.keys()) if (trust_custom and ai_myn_ovr) else set()
    meesho_ovr_keys = set(ai_meesho_ovr.keys()) if (trust_custom and ai_meesho_ovr) else set()

    if ai_amz_ovr:
        for k, v in ai_amz_ovr.items():
            if v is not None and str(v).strip() != "":
                amz_base[k] = v

    if ai_myn_ovr:
        for k, v in ai_myn_ovr.items():
            if v is not None and str(v).strip() != "":
                myn_base[k] = v

    if ai_meesho_ovr:
        for k, v in ai_meesho_ovr.items():
            if v is not None and str(v).strip() != "":
                meesho_base[k] = v

    if not trust_custom:
        amz_base["Generic Keywords"] = SEO_RESEARCHED_GENERIC_KEYWORDS
        myn_base["styleNote"] = build_default_myntra_style_note("PERVAS", core_now.get("fabric", "Pure Cotton"), core_now.get("neck", "V-Neck"))

    for fname in amz_schema.keys():
        val_to_set = amz_base.get(fname, None)
        if val_to_set is None:
            m = process.extractOne(fname, list(amz_base.keys()), scorer=fuzz.token_sort_ratio)
            if m and m[1] >= 88:
                val_to_set = amz_base[m[0]]
        if val_to_set is not None:
            set_template_widget_value("amz", fname, val_to_set, amz_schema, allow_custom=(fname in amz_ovr_keys))

    for fname in myn_schema.keys():
        val_to_set = myn_base.get(fname, None)
        if val_to_set is None:
            m = process.extractOne(fname, list(myn_base.keys()), scorer=fuzz.token_sort_ratio)
            if m and m[1] >= 88:
                val_to_set = myn_base[m[0]]
        if val_to_set is not None:
            set_template_widget_value("myn", fname, val_to_set, myn_schema, allow_custom=(fname in myn_ovr_keys))

    for fname in meesho_schema.keys():
        val_to_set = meesho_base.get(fname, None)
        if val_to_set is None:
            m = process.extractOne(fname, list(meesho_base.keys()), scorer=fuzz.token_sort_ratio)
            if m and m[1] >= 88:
                val_to_set = meesho_base[m[0]]
        if val_to_set is not None:
            set_template_widget_value("meesho", fname, val_to_set, meesho_schema, allow_custom=(fname in meesho_ovr_keys))


def on_core_field_change(core_field_name):
    amz_schema = st.session_state.get("amz_schema", {})
    myn_schema = st.session_state.get("myn_schema", {})
    meesho_schema = st.session_state.get("meesho_schema", {})
    core_now = get_current_core_values()
    amz_base, myn_base, meesho_base = compute_baseline_template_maps(core_now)

    CORE_TO_AMZ_MAP = {
        "design_code": ["SKU", "Parent SKU", "Model Name", "Part Number", "Title", "Item Name"],
        "title_core": ["Title", "Item Name"],
        "fabric": ["Fabric Type", "Material", "Title", "Item Name"],
        "top_pattern": ["Design Name", "Title", "Item Name"],
        "print_type": ["Pattern"],
        "neck": ["Neck Style", "Collar Style"],
        "sleeve_length": ["Sleeve Length Description"],
        "shape": ["Style"],
        "top_length": ["Item Length Description"],
        "weave": ["Weave Method"],
        "wash_care": ["Care Instructions"],
        "occasion": ["Occasion", "Lifestyle"],
        "mrp": ["Maximum Retail Price", "Maximum Retail Price (Sell on Amazon, IN)"],
        "selling_price": ["Standard Price", "Your Price INR (Sell on Amazon, IN)"],
        "hsn": ["External Product Information"],
        "description": ["Product Description"],
    }

    CORE_TO_MYN_MAP = {
        "title_core": ["vendorArticleName", "productDisplayName"],
        "fabric": ["Top Fabric", "Bottom Fabric", "styleNote"],
        "top_pattern": ["Top Pattern", "Bottom Pattern"],
        "print_type": ["Print or Pattern Type"],
        "neck": ["Neck", "styleNote"],
        "sleeve_length": ["Sleeve Length"],
        "shape": ["Top Shape"],
        "top_length": ["Top Length"],
        "weave": ["Weave Type"],
        "wash_care": ["Wash Care", "materialCareDescription"],
        "occasion": ["Occasion", "Usage"],
        "mrp": ["MRP"],
        "selling_price": ["ISP"],
        "hsn": ["HSN"],
        "package_contains": ["Package Contains", "articleType"],
        "description": ["Product Details"],
    }

    CORE_TO_MEESHO_MAP = {
        "title_core": ["Product Name"],
        "fabric": ["Kurta Fabric", "Bottomwear Fabric", "Dupatta Fabric"],
        "top_pattern": ["Pattern"],
        "print_type": ["Print or Pattern Type"],
        "neck": ["Neck"],
        "sleeve_length": ["Sleeve Length"],
        "shape": ["Fit/ Shape"],
        "top_length": ["Length"],
        "occasion": ["Occasion"],
        "mrp": ["MRP"],
        "selling_price": ["Meesho Price"],
        "hsn": ["HSN ID"],
        "description": ["Product Description"],
    }

    for target_amz_col in CORE_TO_AMZ_MAP.get(core_field_name, []):
        if target_amz_col in amz_base:
            for s_col in amz_schema.keys():
                if s_col == target_amz_col or fuzz.token_sort_ratio(s_col, target_amz_col) >= 90:
                    set_template_widget_value("amz", s_col, amz_base[target_amz_col], amz_schema)

    for target_myn_col in CORE_TO_MYN_MAP.get(core_field_name, []):
        if target_myn_col in myn_base:
            for s_col in myn_schema.keys():
                if s_col == target_myn_col or fuzz.token_sort_ratio(s_col, target_myn_col) >= 90:
                    set_template_widget_value("myn", s_col, myn_base[target_myn_col], myn_schema)

    for target_m_col in CORE_TO_MEESHO_MAP.get(core_field_name, []):
        if target_m_col in meesho_base:
            for s_col in meesho_schema.keys():
                if s_col == target_m_col or fuzz.token_sort_ratio(s_col, target_m_col) >= 90:
                    set_template_widget_value("meesho", s_col, meesho_base[target_m_col], meesho_schema)


def load_record_into_session_state(record, amz_schema, myn_schema, meesho_schema=None, from_db=False):
    meesho_schema = meesho_schema or {}
    st.session_state["core_design_code"] = record.get("design_code", "NewStyle")
    st.session_state["core_title_core"] = record.get("title_core", "Floral Cotton Embroidered Kurta Set with Pants")
    st.session_state["core_fabric_sel"] = match_value_to_list(record.get("fabric", "Pure Cotton"), DROPDOWNS["fabrics"], "Pure Cotton")
    st.session_state["core_pattern_sel"] = match_value_to_list(record.get("top_pattern", "Embroidered"), DROPDOWNS["top_patterns"], "Embroidered")
    st.session_state["core_print_sel"] = match_value_to_list(record.get("print_type", "Floral"), DROPDOWNS["print_types"], "Floral")
    st.session_state["core_neck_sel"] = match_value_to_list(record.get("neck", "V-Neck"), DROPDOWNS["neck_styles"], "V-Neck")
    st.session_state["core_sleeve_sel"] = match_value_to_list(record.get("sleeve_length", "Three-Quarter Sleeves"), DROPDOWNS["sleeve_lengths"], "Three-Quarter Sleeves")
    st.session_state["core_shape_sel"] = match_value_to_list(record.get("shape", "Straight"), DROPDOWNS["shapes"], "Straight")
    st.session_state["core_length_sel"] = match_value_to_list(record.get("top_length", "Calf Length"), DROPDOWNS["top_lengths"], "Calf Length")
    st.session_state["core_weave_sel"] = match_value_to_list(record.get("weave", "Machine Weave"), DROPDOWNS["weave_types"], "Machine Weave")
    st.session_state["core_wash_sel"] = match_value_to_list(record.get("wash_care", "Dry Clean"), DROPDOWNS["wash_cares"], "Dry Clean")
    st.session_state["core_occ_sel"] = match_value_to_list(record.get("occasion", "Festive"), DROPDOWNS["occasions"], "Festive")
    st.session_state["core_mrp"] = int(record.get("mrp", 3999))
    st.session_state["core_sp"] = int(record.get("selling_price", 1499))
    st.session_state["core_hsn"] = str(record.get("hsn", "62114210"))
    st.session_state["core_pkg_sel"] = match_value_to_list(record.get("package_contains", "1 Kurta, 1 Pant"), DROPDOWNS["packages"], "1 Kurta, 1 Pant")
    valid_sz = ["XS", "S", "M", "L", "XL", "2XL", "3XL"]
    st.session_state["core_sizes"] = [s for s in record.get("sizes", ["M", "L", "XL", "2XL", "3XL"]) if s in valid_sz] or ["M", "L", "XL", "2XL"]
    st.session_state["core_desc"] = record.get("description", AMAZON_EXACT_DESCRIPTION)

    bullets = record.get("bullet_points", DEFAULT_BULLETS)
    if isinstance(bullets, list):
        st.session_state["core_bullets_text"] = "\n".join(bullets)
    else:
        st.session_state["core_bullets_text"] = str(bullets)

    st.session_state["active_field_confidences"] = record.get("field_confidences", {})
    st.session_state["active_verification_summary"] = record.get("verification_summary", "")

    c_vars = record.get("color_variants", [{"color_name": "White", "color_map": "White", "images": []}])
    st.session_state["temp_colors"] = [
        {
            "color_name": c.get("color_name", "White"),
            "color_map": c.get("color_map", "White"),
            "images": "\n".join(c.get("images", [])) if isinstance(c.get("images"), list) else str(c.get("images", "")),
        }
        for c in c_vars
    ]
    for idx_c, c_var in enumerate(st.session_state["temp_colors"]):
        st.session_state[f"cname_{idx_c}"] = match_value_to_list(c_var["color_name"], DROPDOWNS["colors"], "White")
        st.session_state[f"cmap_{idx_c}"] = match_value_to_list(c_var["color_map"], DROPDOWNS["amazon_color_maps"], "White")
        st.session_state[f"cimg_{idx_c}"] = c_var["images"]

    sync_all_core_to_templates(
        amz_schema,
        myn_schema,
        meesho_schema=meesho_schema,
        ai_amz_ovr=record.get("amazon_overrides", {}),
        ai_myn_ovr=record.get("myntra_overrides", {}),
        ai_meesho_ovr=record.get("meesho_overrides", {}),
        trust_custom=from_db,
    )


# ==============================================================================
# V3 ENGINE: ZIP/RAR ARCHIVE EXTRACTOR + 2-PASS STRUCTURED GEMINI AI
# ==============================================================================
def extract_archive(uploaded_archive):
    texts = []
    images = []
    raw_bytes = io.BytesIO(uploaded_archive.read())
    is_rar = uploaded_archive.name.lower().endswith(".rar")
    archive_cls = rarfile.RarFile if is_rar else zipfile.ZipFile

    with archive_cls(raw_bytes) as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            fname = info.filename
            lower_name = fname.lower()
            if "__macosx" in lower_name or os.path.basename(fname).startswith("."):
                continue

            if lower_name.endswith((".txt", ".md", ".csv", ".json")):
                content = z.read(fname).decode("utf-8", errors="ignore")
                texts.append(f"[{os.path.basename(fname)}]:\n{content}")
            elif lower_name.endswith((".jpg", ".jpeg", ".png", ".webp")):
                img_data = z.read(fname)
                img = Image.open(io.BytesIO(img_data)).convert("RGB")
                images.append((os.path.basename(fname), img))

    uploaded_archive.seek(0)
    return "\n\n".join(texts), images


class Pass1FlatSchema(BaseModel):
    design_code: str = Field(description="SKU or Design code from text notes or archive filename")
    title_core: str = Field(description="Unique core product title without brand name")
    fabric: str
    top_pattern: str
    print_type: str
    neck: str
    sleeve_length: str
    shape: str
    top_length: str
    weave: str
    wash_care: str
    occasion: str
    mrp: int = Field(default=3999)
    selling_price: int = Field(default=1499)
    hsn: str = Field(default="62114210")
    package_contains: str
    sizes: list[str] = Field(default_factory=lambda: ["M", "L", "XL", "2XL", "3XL"])
    description: str = Field(description="Unique 4-5 sentence product description for this garment")
    bullet_points: list[str] = Field(description="4 to 5 unique Amazon bullet points for this style")
    detected_color_names: list[str] = Field(description="List of color names seen in photos, e.g. ['Navy Blue', 'Maroon']")
    low_confidence_fields: list[str] = Field(default_factory=list, description="Field names with confidence below 0.75")
    confidence_notes: str = Field(default="", description="Brief note on confidence and any uncertain attributes")


class Pass2FlatVerificationSchema(BaseModel):
    verification_summary: str = Field(description="1-2 sentence summary of visual verification")
    refined_title_core: str = Field(default="", description="Refined title_core if visual check changed details")
    neck: str = Field(default="")
    sleeve_length: str = Field(default="")
    top_pattern: str = Field(default="")
    print_type: str = Field(default="")
    shape: str = Field(default="")
    top_length: str = Field(default="")
    package_contains: str = Field(default="")
    low_confidence_fields: list[str] = Field(default_factory=list)
    verification_notes: str = Field(default="")


def run_gemini_two_pass_analysis(api_key, model_name, raw_text, images, amz_schema, myn_schema, archive_name=""):
    client = genai.Client(api_key=api_key)

    compressed_imgs = []
    for _, img in images[:6]:
        im_copy = img.copy()
        im_copy.thumbnail((800, 800))
        compressed_imgs.append(im_copy)

    pass1_prompt = f"""
    You are an expert Indian ethnic wear catalog manager for Amazon.in, Myntra, and Meesho.
    Analyze the attached product images and raw text notes from the archive '{archive_name}'.

    RAW TEXT NOTES FROM ARCHIVE:
    {raw_text[:2000] if raw_text else "No text file found. Infer all details from the archive name and product images."}

    BASE CATALOG DROPDOWN OPTIONS:
    - fabrics: {DROPDOWNS['fabrics'][:-1]}
    - top_patterns: {DROPDOWNS['top_patterns'][:-1]}
    - print_types: {DROPDOWNS['print_types'][:-1]}
    - neck_styles: {DROPDOWNS['neck_styles'][:-1]}
    - sleeve_lengths: {DROPDOWNS['sleeve_lengths'][:-1]}
    - shapes: {DROPDOWNS['shapes'][:-1]}
    - top_lengths: {DROPDOWNS['top_lengths'][:-1]}
    - weave_types: {DROPDOWNS['weave_types'][:-1]}
    - wash_cares: {DROPDOWNS['wash_cares'][:-1]}
    - occasions: {DROPDOWNS['occasions'][:-1]}
    - packages: {DROPDOWNS['packages'][:-1]}
    - colors: {DROPDOWNS['colors'][:-1]}

    CRITICAL INSTRUCTIONS:
    1. Extract 'design_code' from SKU/Design name in text or archive filename (cleanly formatted, e.g., 'Bansari').
    2. Identify ALL distinct color variants shown across the uploaded images in 'detected_color_names'.
    3. Write a UNIQUE, specific 'title_core', 'description', and 4-5 'bullet_points' tailored to the exact visual details in the photos.
    4. Put uncertain or hard-to-verify field names in 'low_confidence_fields' and explain in 'confidence_notes'.
    """

    resp1 = client.models.generate_content(
        model=model_name,
        contents=[pass1_prompt] + compressed_imgs,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=Pass1FlatSchema,
            temperature=0.15,
        ),
    )
    p1 = Pass1FlatSchema.model_validate_json(resp1.text)

    low_set = set(p1.low_confidence_fields or [])
    conf_map = {
        fname: {
            "confidence": 0.55 if fname in low_set else 0.90,
            "reason": p1.confidence_notes or ("Flagged as uncertain" if fname in low_set else "Verified in Pass 1"),
        }
        for fname in [
            "fabric", "top_pattern", "print_type", "neck", "sleeve_length",
            "shape", "top_length", "weave", "wash_care", "occasion", "package_contains"
        ]
    }

    color_variants = []
    for cname_raw in (p1.detected_color_names or ["White"]):
        cname = match_value_to_list(cname_raw, DROPDOWNS["colors"], "White")
        cmap = COLOR_MAPPER.get(cname, "White")
        if cmap not in DROPDOWNS["amazon_color_maps"]:
            cmap = match_value_to_list(cmap, DROPDOWNS["amazon_color_maps"], "White")
        color_variants.append({"color_name": cname, "color_map": cmap, "images": []})

    draft_record = {
        "design_code": p1.design_code,
        "title_core": p1.title_core,
        "fabric": p1.fabric,
        "top_pattern": p1.top_pattern,
        "print_type": p1.print_type,
        "neck": p1.neck,
        "sleeve_length": p1.sleeve_length,
        "shape": p1.shape,
        "top_length": p1.top_length,
        "weave": p1.weave,
        "wash_care": p1.wash_care,
        "occasion": p1.occasion,
        "mrp": p1.mrp,
        "selling_price": p1.selling_price,
        "hsn": p1.hsn,
        "package_contains": p1.package_contains,
        "sizes": p1.sizes,
        "description": p1.description,
        "bullet_points": p1.bullet_points,
        "color_variants": color_variants,
        "field_confidences": conf_map,
        "amazon_overrides": {},
        "myntra_overrides": {},
        "meesho_overrides": {},
        "verification_summary": "Pass 1 complete.",
    }

    if compressed_imgs:
        pass2_prompt = f"""
        You are performing a strict SECOND-PASS VISUAL QUALITY AUDIT on an AI-generated apparel listing.
        Carefully inspect the attached garment photos and verify the Pass 1 choices below:

        PASS 1 EXTRACTED ATTRIBUTES:
        {json.dumps({k: draft_record[k] for k in ["title_core", "neck", "sleeve_length", "top_pattern", "print_type", "shape", "top_length", "package_contains"]}, indent=2)}

        AUDIT CHECKLIST:
        1. Look closely at the neckline (e.g. V-Neck vs Round Neck vs Keyhole Neck vs Mandarin Collar).
        2. Check sleeve length (Sleeveless vs Short vs Three-Quarter vs Long Sleeves).
        3. Check if a Dupatta or Bottom (Pant/Palazzo/Sharara) is visible in the photos or mentioned in notes: '{raw_text[:300]}'.
        4. Check whether the garment surface has actual embroidery/sequin work ('Embroidered') or flat print ('Printed').
        5. Check silhouette ('Straight' vs 'A-Line' vs 'Anarkali' vs 'Flared') and length ('Short / Hip Length' vs 'Knee Length' vs 'Calf Length').
        Return any corrected values and list uncertain fields in 'low_confidence_fields'.
        """
        try:
            resp2 = client.models.generate_content(
                model=model_name,
                contents=[pass2_prompt] + compressed_imgs,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=Pass2FlatVerificationSchema,
                    temperature=0.1,
                ),
            )
            p2 = Pass2FlatVerificationSchema.model_validate_json(resp2.text)
            draft_record["verification_summary"] = p2.verification_summary
            if p2.refined_title_core:
                draft_record["title_core"] = p2.refined_title_core

            for fld in ["neck", "sleeve_length", "top_pattern", "print_type", "shape", "top_length", "package_contains"]:
                val2 = getattr(p2, fld, "")
                if val2:
                    draft_record[fld] = val2

            p2_low = set(p2.low_confidence_fields or [])
            for fld in draft_record["field_confidences"]:
                is_low = fld in p2_low
                draft_record["field_confidences"][fld] = {
                    "confidence": 0.55 if is_low else 0.92,
                    "reason": p2.verification_notes or draft_record["verification_summary"],
                }
        except Exception as e:
            draft_record["verification_summary"] = f"Pass 1 complete (Pass 2 fallback: {e})"

    return draft_record


def render_conf_badge(field_key: str) -> str:
    conf_dict = st.session_state.get("active_field_confidences", {})
    if field_key not in conf_dict:
        return ""
    info = conf_dict[field_key]
    score = info.get("confidence", 1.0) if isinstance(info, dict) else float(info)
    pct = int(score * 100)
    if score < LOW_CONFIDENCE_THRESHOLD:
        return f" ⚠️ Low Confidence ({pct}%)"
    return f" ✅ ({pct}%)"


def save_current_form_to_db():
    core_final = get_current_core_values()
    d_code = core_final["design_code"].strip() or "NewStyle"
    sz_list = core_final["sizes"]

    std_measurements = {
        "XS": {"Across Shoulder": 13.5, "Bust": 34.0, "Chest": 34.0, "Front Length": 29.0, "Hips": 32.0, "Waist": 28.0, "Inseam Length": 25.0},
        "S": {"Across Shoulder": 14.0, "Bust": 36.0, "Chest": 36.0, "Front Length": 29.0, "Hips": 34.0, "Waist": 30.0, "Inseam Length": 25.0},
        "M": {"Across Shoulder": 14.5, "Bust": 38.0, "Chest": 38.0, "Front Length": 29.0, "Hips": 36.0, "Waist": 32.0, "Inseam Length": 24.8},
        "L": {"Across Shoulder": 15.0, "Bust": 40.0, "Chest": 40.0, "Front Length": 29.0, "Hips": 38.0, "Waist": 34.0, "Inseam Length": 24.3},
        "XL": {"Across Shoulder": 15.5, "Bust": 42.0, "Chest": 42.0, "Front Length": 29.0, "Hips": 40.0, "Waist": 36.0, "Inseam Length": 23.8},
        "2XL": {"Across Shoulder": 16.0, "Bust": 44.0, "Chest": 44.0, "Front Length": 29.0, "Hips": 42.0, "Waist": 38.0, "Inseam Length": 22.0},
        "3XL": {"Across Shoulder": 16.5, "Bust": 46.0, "Chest": 46.0, "Front Length": 29.0, "Hips": 44.0, "Waist": 40.0, "Inseam Length": 22.0},
    }

    updated_color_variants = []
    for idx in range(len(st.session_state.get("temp_colors", []))):
        col_name_sel = st.session_state.get(f"cname_{idx}", "White")
        col_name = st.session_state.get(f"ccustom_{idx}", "White") if col_name_sel == "Other / Custom..." else col_name_sel
        col_map_choice = st.session_state.get(f"cmap_{idx}", "White")
        img_text = st.session_state.get(f"cimg_{idx}", "")
        updated_color_variants.append({
            "color_name": col_name,
            "color_map": col_map_choice,
            "images": [u.strip() for u in str(img_text).splitlines() if u.strip()],
        })

    amz_schema_now = st.session_state.get("amz_schema", {})
    myn_schema_now = st.session_state.get("myn_schema", {})
    meesho_schema_now = st.session_state.get("meesho_schema", {})

    existing_amz_ovr = db.get(d_code, {}).get("amazon_overrides", {})
    existing_myn_ovr = db.get(d_code, {}).get("myntra_overrides", {})
    existing_meesho_ovr = db.get(d_code, {}).get("meesho_overrides", {})

    amz_override_inputs = st.session_state.get("current_amz_override_inputs", {})
    myn_override_inputs = st.session_state.get("current_myn_override_inputs", {})
    meesho_override_inputs = st.session_state.get("current_meesho_override_inputs", {})

    clean_amz_ovr = (
        {k: v for k, v in amz_override_inputs.items() if str(v).strip() != ""}
        if amz_schema_now else existing_amz_ovr
    )
    clean_myn_ovr = (
        {k: v for k, v in myn_override_inputs.items() if str(v).strip() != ""}
        if myn_schema_now else existing_myn_ovr
    )
    clean_meesho_ovr = (
        {k: v for k, v in meesho_override_inputs.items() if str(v).strip() != ""}
        if meesho_schema_now else existing_meesho_ovr
    )

    db[d_code] = {
        **core_final,
        "net_qty": 1,
        "measurements": {sz: std_measurements.get(sz, {}) for sz in sz_list},
        "color_variants": updated_color_variants,
        "amazon_overrides": clean_amz_ovr,
        "myntra_overrides": clean_myn_ovr,
        "meesho_overrides": clean_meesho_ovr,
    }
    save_db(db)
    return d_code


# ==============================================================================
# SIDEBAR: AI STUDIO KEY & GLOBAL TEMPLATE SCHEMA LOADER
# ==============================================================================
with st.sidebar:
    st.header("🤖 AI & Template Engine (V3)")

    default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
    gemini_api_key = st.text_input(
        "Gemini API Key (Google AI Studio)",
        value=default_key,
        type="password",
        help="Get a free key from aistudio.google.com or store GEMINI_API_KEY in Streamlit Secrets.",
    )

    model_choice = st.selectbox(
        "Gemini Vision Model",
        [
            "gemini-3.5-flash-lite",
            "gemini-3.8-flash",
            "gemini-4-hydrogen",
            "Custom Model ID...",
        ],
        index=0,
        help="Supports multimodal vision + structured JSON outputs.",
    )
    if model_choice == "Custom Model ID...":
        gemini_model = st.text_input("Enter Custom Model ID", value="gemini-3.5-flash-lite")
    else:
        gemini_model = model_choice

    st.markdown("---")
    st.subheader("📑 Load Master Templates")
    st.caption("Upload Amazon, Myntra, and Meesho templates here so dropdowns and fields are available across the app.")

    tpl_amz_sidebar = st.file_uploader("Amazon Master Template (.xlsm/.xlsx)", type=["xlsm", "xlsx"], key="sb_amz_tpl")
    tpl_myn_sidebar = st.file_uploader("Myntra Master Template (.xlsx)", type=["xlsx"], key="sb_myn_tpl")
    tpl_meesho_sidebar = st.file_uploader("Meesho Template (.xlsx)", type=["xlsx"], key="sb_meesho_tpl")

    if tpl_amz_sidebar:
        if st.session_state.get("loaded_amz_tpl_name") != tpl_amz_sidebar.name:
            with st.spinner("Extracting Amazon columns & dropdowns..."):
                st.session_state["amz_schema"] = parse_marketplace_template(tpl_amz_sidebar, "Amazon")
                st.session_state["loaded_amz_tpl_name"] = tpl_amz_sidebar.name
        st.success(f"Amazon: {len(st.session_state.get('amz_schema', {}))} fields loaded")

    if tpl_myn_sidebar:
        if st.session_state.get("loaded_myn_tpl_name") != tpl_myn_sidebar.name:
            with st.spinner("Extracting Myntra columns & dropdowns..."):
                st.session_state["myn_schema"] = parse_marketplace_template(tpl_myn_sidebar, "Myntra")
                st.session_state["loaded_myn_tpl_name"] = tpl_myn_sidebar.name
        st.success(f"Myntra: {len(st.session_state.get('myn_schema', {}))} fields loaded")

    if tpl_meesho_sidebar:
        if st.session_state.get("loaded_meesho_tpl_name") != tpl_meesho_sidebar.name:
            with st.spinner("Extracting Meesho columns & dropdowns..."):
                st.session_state["meesho_schema"] = parse_marketplace_template(tpl_meesho_sidebar, "Meesho")
                st.session_state["loaded_meesho_tpl_name"] = tpl_meesho_sidebar.name
        st.success(f"Meesho: {len(st.session_state.get('meesho_schema', {}))} fields loaded")

amz_schema = st.session_state.get("amz_schema", {})
myn_schema = st.session_state.get("myn_schema", {})
meesho_schema = st.session_state.get("meesho_schema", {})

st.title("👗 Apparel Catalog & Multi-Marketplace Hub (V3 AI)")

# ==============================================================================
# FEATURE 1: BULK ARCHIVE INGESTION (10-20 ARCHIVES) & QUEUE MANAGER
# ==============================================================================
if "draft_queue" not in st.session_state:
    st.session_state["draft_queue"] = []
if "queue_idx" not in st.session_state:
    st.session_state["queue_idx"] = 0

with st.expander("🚀 **Bulk AI Archive Ingestion (Drop 10–20 `.zip` / `.rar` Folders at Once)**", expanded=len(st.session_state["draft_queue"]) > 0):
    b_col1, b_col2 = st.columns([3.2, 1.2])
    with b_col1:
        bulk_archives = st.file_uploader(
            "Drop 1 to 20+ Product Archives (.zip or .rar with photos & optional text notes)",
            type=["zip", "rar"],
            accept_multiple_files=True,
            key="bulk_archive_uploader",
        )
    with b_col2:
        st.write("")
        st.write("")
        process_bulk_btn = st.button(
            f"🪄 Process {len(bulk_archives) if bulk_archives else ''} Archive(s) into Queue",
            type="primary",
            width="stretch",
            disabled=not bulk_archives,
        )

    if process_bulk_btn and bulk_archives:
        if not gemini_api_key:
            st.error("Please enter your Gemini API Key in the left sidebar first.")
        else:
            prog = st.progress(0, text="Starting bulk AI extraction & 2-pass visual verification...")
            new_drafts = []
            total_files = len(bulk_archives)
            for i, arch in enumerate(bulk_archives):
                prog.progress(
                    i / total_files,
                    text=f"[{i + 1}/{total_files}] Extracting & running 2-Pass Gemini Vision on `{arch.name}`...",
                )
                try:
                    raw_txt, extracted_imgs = extract_archive(arch)
                    draft_rec = run_gemini_two_pass_analysis(
                        api_key=gemini_api_key,
                        model_name=gemini_model,
                        raw_text=raw_txt,
                        images=extracted_imgs,
                        amz_schema=amz_schema,
                        myn_schema=myn_schema,
                        archive_name=arch.name,
                    )
                    new_drafts.append({
                        "archive_name": arch.name,
                        "status": "Pending Review",
                        "record": draft_rec,
                        "images": extracted_imgs,
                        "raw_text": raw_txt,
                    })
                except Exception as e:
                    st.error(f"Failed processing `{arch.name}`: {e}")

            prog.progress(1.0, text=f"✅ Completed processing {len(new_drafts)} archive(s)!")
            if new_drafts:
                st.session_state["draft_queue"].extend(new_drafts)
                st.session_state["queue_idx"] = len(st.session_state["draft_queue"]) - len(new_drafts)
                active_draft = st.session_state["draft_queue"][st.session_state["queue_idx"]]
                st.session_state["show_add_modal"] = True
                st.session_state["edit_product_key"] = None
                st.session_state["active_queue_mode"] = True
                st.session_state["last_extracted_imgs"] = active_draft["images"]
                st.session_state["last_extracted_txt"] = active_draft["raw_text"]
                load_record_into_session_state(active_draft["record"], amz_schema, myn_schema, meesho_schema)
                st.toast(f"Loaded {len(new_drafts)} drafts into the Review Queue!", icon="🚀")
                st.rerun()

    if st.session_state["draft_queue"]:
        q_list = st.session_state["draft_queue"]
        pending_cnt = sum(1 for d in q_list if d["status"] == "Pending Review")
        approved_cnt = sum(1 for d in q_list if d["status"] == "Approved")
        st.markdown(f"**📋 Active Review Queue:** `{len(q_list)}` total | ⏳ `{pending_cnt}` Pending | ✅ `{approved_cnt}` Approved & Saved")

        q_cols = st.columns([2.5, 1, 1, 1, 1])
        q_labels = [
            f"#{idx + 1} [{d['status']}] {d['record'].get('design_code', d['archive_name'])} ({d['archive_name']})"
            for idx, d in enumerate(q_list)
        ]
        selected_q_idx = q_cols[0].selectbox(
            "Jump to Draft in Queue",
            options=list(range(len(q_list))),
            index=min(st.session_state["queue_idx"], len(q_list) - 1),
            format_func=lambda i: q_labels[i],
            label_visibility="collapsed",
        )
        if selected_q_idx != st.session_state["queue_idx"]:
            st.session_state["queue_idx"] = selected_q_idx
            active_draft = q_list[selected_q_idx]
            st.session_state["show_add_modal"] = True
            st.session_state["edit_product_key"] = None
            st.session_state["active_queue_mode"] = True
            st.session_state["last_extracted_imgs"] = active_draft["images"]
            st.session_state["last_extracted_txt"] = active_draft["raw_text"]
            load_record_into_session_state(active_draft["record"], amz_schema, myn_schema, meesho_schema)
            st.rerun()

        if q_cols[1].button("⬅️ Prev Draft", width="stretch", disabled=st.session_state["queue_idx"] <= 0):
            st.session_state["queue_idx"] -= 1
            active_draft = q_list[st.session_state["queue_idx"]]
            st.session_state["show_add_modal"] = True
            st.session_state["active_queue_mode"] = True
            st.session_state["last_extracted_imgs"] = active_draft["images"]
            st.session_state["last_extracted_txt"] = active_draft["raw_text"]
            load_record_into_session_state(active_draft["record"], amz_schema, myn_schema, meesho_schema)
            st.rerun()

        if q_cols[2].button("➡️ Next Draft", width="stretch", disabled=st.session_state["queue_idx"] >= len(q_list) - 1):
            st.session_state["queue_idx"] += 1
            active_draft = q_list[st.session_state["queue_idx"]]
            st.session_state["show_add_modal"] = True
            st.session_state["active_queue_mode"] = True
            st.session_state["last_extracted_imgs"] = active_draft["images"]
            st.session_state["last_extracted_txt"] = active_draft["raw_text"]
            load_record_into_session_state(active_draft["record"], amz_schema, myn_schema, meesho_schema)
            st.rerun()

        if q_cols[3].button("🔍 Open Review", width="stretch"):
            active_draft = q_list[st.session_state["queue_idx"]]
            st.session_state["show_add_modal"] = True
            st.session_state["edit_product_key"] = None
            st.session_state["active_queue_mode"] = True
            st.session_state["last_extracted_imgs"] = active_draft["images"]
            st.session_state["last_extracted_txt"] = active_draft["raw_text"]
            load_record_into_session_state(active_draft["record"], amz_schema, myn_schema, meesho_schema)
            st.rerun()

        if q_cols[4].button("🧹 Clear Queue", width="stretch"):
            st.session_state["draft_queue"] = []
            st.session_state["queue_idx"] = 0
            st.session_state["active_queue_mode"] = False
            st.rerun()

# ==============================================================================
# TOP ACTION BAR
# ==============================================================================
col_t1, col_t2, col_t3, col_t4 = st.columns([2, 1, 1, 1])
with col_t1:
    st.subheader("📦 Master Catalog")
with col_t2:
    if st.button("➕ Add Single Product (Manual / AI)", width="stretch", type="primary"):
        st.session_state["show_add_modal"] = True
        st.session_state["edit_product_key"] = None
        st.session_state["active_queue_mode"] = False
        st.session_state["last_extracted_imgs"] = []
        st.session_state["last_extracted_txt"] = ""
        load_record_into_session_state({}, amz_schema, myn_schema, meesho_schema)
        st.rerun()
with col_t3:
    if st.button("🗑️ Delete Selected", width="stretch"):
        st.session_state["trigger_delete"] = True
with col_t4:
    catalog_json_str = json.dumps(db, indent=2)
    st.download_button(
        label="💾 Backup DB",
        data=catalog_json_str,
        file_name="catalog_db.json",
        mime="application/json",
        width="stretch",
    )


# ==============================================================================
# FEATURE 2: SIDE-BY-SIDE REVIEW SCREEN + LOW CONFIDENCE HIGHLIGHTING + ADVANCED SECTION
# ==============================================================================
if st.session_state.get("show_add_modal", False) or st.session_state.get("edit_product_key", None):
    edit_key = st.session_state.get("edit_product_key", None)
    is_edit = edit_key is not None and edit_key in db
    in_queue_mode = st.session_state.get("active_queue_mode", False) and bool(st.session_state.get("draft_queue"))

    if is_edit and st.session_state.get("loaded_edit_key") != edit_key:
        curr_rec = db[edit_key]
        st.session_state["last_extracted_imgs"] = []
        st.session_state["last_extracted_txt"] = ""
        load_record_into_session_state(curr_rec, amz_schema, myn_schema, meesho_schema, from_db=True)
        st.session_state["loaded_edit_key"] = edit_key

    st.markdown("---")
    if in_queue_mode:
        q_idx = st.session_state["queue_idx"]
        q_total = len(st.session_state["draft_queue"])
        curr_d = st.session_state["draft_queue"][q_idx]
        st.info(
            f"🔎 **Queue Review [{q_idx + 1} of {q_total}]** — Archive: `{curr_d['archive_name']}` | Status: **{curr_d['status']}**"
        )
    else:
        st.info(f"✏️ **{'Editing Style: ' + edit_key if is_edit else 'Review & Add Style to Catalog'}**")

    conf_map_now = st.session_state.get("active_field_confidences", {})
    low_conf_items = [
        (k, v.get("confidence", 1.0), v.get("reason", ""))
        for k, v in conf_map_now.items()
        if isinstance(v, dict) and v.get("confidence", 1.0) < LOW_CONFIDENCE_THRESHOLD
    ]
    ver_summary = st.session_state.get("active_verification_summary", "")
    if ver_summary:
        st.caption(f"🛡️ **Pass 2 AI Visual Verification:** {ver_summary}")

    if low_conf_items:
        low_lines = [f"**`{k}`** ({int(c * 100)}% — _{r}_)" for k, c, r in low_conf_items]
        st.warning(
            "⚠️ **Low-Confidence AI Fields Flagged for Your Review:** " + "  •  ".join(low_lines)
        )

    left_pane, right_pane = st.columns([1.15, 1.85], gap="large")

    with left_pane:
        st.markdown("### 📸 Product Photos & Source")

        with st.expander("📂 Drop Single Archive (.zip / .rar) to Auto-Fill", expanded=False):
            single_arch = st.file_uploader("Upload Single .zip/.rar", type=["zip", "rar"], key="single_arch_up")
            if st.button("🪄 Run 2-Pass AI on Archive", width="stretch"):
                if not single_arch:
                    st.warning("Upload a .zip or .rar archive first.")
                elif not gemini_api_key:
                    st.error("Enter your Gemini API Key in the sidebar.")
                else:
                    with st.spinner("Running Pass 1 (Extraction + Copy) & Pass 2 (Visual Verification)..."):
                        raw_txt, extracted_imgs = extract_archive(single_arch)
                        st.session_state["last_extracted_imgs"] = extracted_imgs
                        st.session_state["last_extracted_txt"] = raw_txt
                        ai_rec = run_gemini_two_pass_analysis(
                            api_key=gemini_api_key,
                            model_name=gemini_model,
                            raw_text=raw_txt,
                            images=extracted_imgs,
                            amz_schema=amz_schema,
                            myn_schema=myn_schema,
                            archive_name=single_arch.name,
                        )
                        load_record_into_session_state(ai_rec, amz_schema, myn_schema, meesho_schema)
                        st.rerun()

        imgs_preview = st.session_state.get("last_extracted_imgs", [])
        if imgs_preview:
            img_names = [f"Photo #{i + 1}: {name}" for i, (name, _) in enumerate(imgs_preview)]
            sel_img_idx = st.radio(
                "Select Photo to Inspect",
                options=list(range(len(imgs_preview))),
                format_func=lambda i: img_names[i],
                horizontal=True,
                key="review_img_selector",
            )
            st.image(imgs_preview[sel_img_idx][1], caption=imgs_preview[sel_img_idx][0], width="stretch")

            if len(imgs_preview) > 1:
                thumb_cols = st.columns(min(len(imgs_preview), 5))
                for idx_t, (tname, tobj) in enumerate(imgs_preview[:5]):
                    thumb_cols[idx_t].image(tobj, caption=f"#{idx_t + 1}", width="stretch")
        else:
            url_list = []
            for cv in st.session_state.get("temp_colors", []):
                for u in str(cv.get("images", "")).splitlines():
                    if u.strip().startswith("http"):
                        url_list.append(u.strip())
            if url_list:
                sel_u = st.selectbox("Inspect Catalog Image URL", url_list)
                st.image(sel_u, width="stretch")
            else:
                st.info("No product photos loaded for preview. Upload an archive or add image URLs on the right.")

        if st.session_state.get("last_extracted_txt"):
            with st.expander("📄 Raw Archive Text Notes", expanded=True):
                st.code(st.session_state["last_extracted_txt"], language="text")

    with right_pane:
        st.markdown("### 🎯 AI Choices & Core Attributes")
        r1, r2, r3 = st.columns(3)
        with r1:
            st.text_input("Design Code / SKU*", key="core_design_code", on_change=on_core_field_change, args=("design_code",))
            st.selectbox(f"Fabric*{render_conf_badge('fabric')}", DROPDOWNS["fabrics"], key="core_fabric_sel", on_change=on_core_field_change, args=("fabric",))
            if st.session_state.get("core_fabric_sel") == "Other / Custom...":
                st.text_input("Custom Fabric", key="core_fabric_cust", on_change=on_core_field_change, args=("fabric",))

            st.selectbox(f"Pattern / Work*{render_conf_badge('top_pattern')}", DROPDOWNS["top_patterns"], key="core_pattern_sel", on_change=on_core_field_change, args=("top_pattern",))
            if st.session_state.get("core_pattern_sel") == "Other / Custom...":
                st.text_input("Custom Pattern", key="core_pattern_cust", on_change=on_core_field_change, args=("top_pattern",))

            st.selectbox(f"Print Type*{render_conf_badge('print_type')}", DROPDOWNS["print_types"], key="core_print_sel", on_change=on_core_field_change, args=("print_type",))
            if st.session_state.get("core_print_sel") == "Other / Custom...":
                st.text_input("Custom Print", key="core_print_cust", on_change=on_core_field_change, args=("print_type",))

            st.selectbox(f"Package Contains*{render_conf_badge('package_contains')}", DROPDOWNS["packages"], key="core_pkg_sel", on_change=on_core_field_change, args=("package_contains",))
            if st.session_state.get("core_pkg_sel") == "Other / Custom...":
                st.text_input("Custom Package", key="core_pkg_cust", on_change=on_core_field_change, args=("package_contains",))

        with r2:
            st.selectbox(f"Neck Type*{render_conf_badge('neck')}", DROPDOWNS["neck_styles"], key="core_neck_sel", on_change=on_core_field_change, args=("neck",))
            if st.session_state.get("core_neck_sel") == "Other / Custom...":
                st.text_input("Custom Neck", key="core_neck_cust", on_change=on_core_field_change, args=("neck",))

            st.selectbox(f"Sleeve Length*{render_conf_badge('sleeve_length')}", DROPDOWNS["sleeve_lengths"], key="core_sleeve_sel", on_change=on_core_field_change, args=("sleeve_length",))
            if st.session_state.get("core_sleeve_sel") == "Other / Custom...":
                st.text_input("Custom Sleeve", key="core_sleeve_cust", on_change=on_core_field_change, args=("sleeve_length",))

            st.selectbox(f"Kurta Shape*{render_conf_badge('shape')}", DROPDOWNS["shapes"], key="core_shape_sel", on_change=on_core_field_change, args=("shape",))
            if st.session_state.get("core_shape_sel") == "Other / Custom...":
                st.text_input("Custom Shape", key="core_shape_cust", on_change=on_core_field_change, args=("shape",))

            st.selectbox(f"Top Length*{render_conf_badge('top_length')}", DROPDOWNS["top_lengths"], key="core_length_sel", on_change=on_core_field_change, args=("top_length",))
            if st.session_state.get("core_length_sel") == "Other / Custom...":
                st.text_input("Custom Length", key="core_length_cust", on_change=on_core_field_change, args=("top_length",))

            st.selectbox(f"Occasion*{render_conf_badge('occasion')}", DROPDOWNS["occasions"], key="core_occ_sel", on_change=on_core_field_change, args=("occasion",))
            if st.session_state.get("core_occ_sel") == "Other / Custom...":
                st.text_input("Custom Occasion", key="core_occ_cust", on_change=on_core_field_change, args=("occasion",))

        with r3:
            st.number_input(f"MRP (₹)*{render_conf_badge('mrp')}", step=100, key="core_mrp", on_change=on_core_field_change, args=("mrp",))
            st.number_input(f"Selling Price (₹)*{render_conf_badge('selling_price')}", step=50, key="core_sp", on_change=on_core_field_change, args=("selling_price",))
            st.text_input("HSN Code*", key="core_hsn", on_change=on_core_field_change, args=("hsn",))

            st.selectbox(f"Weave Type*{render_conf_badge('weave')}", DROPDOWNS["weave_types"], key="core_weave_sel", on_change=on_core_field_change, args=("weave",))
            if st.session_state.get("core_weave_sel") == "Other / Custom...":
                st.text_input("Custom Weave", key="core_weave_cust", on_change=on_core_field_change, args=("weave",))

            st.selectbox(f"Wash Care*{render_conf_badge('wash_care')}", DROPDOWNS["wash_cares"], key="core_wash_sel", on_change=on_core_field_change, args=("wash_care",))
            if st.session_state.get("core_wash_sel") == "Other / Custom...":
                st.text_input("Custom Wash Care", key="core_wash_cust", on_change=on_core_field_change, args=("wash_care",))

            st.multiselect("Available Sizes*", ["XS", "S", "M", "L", "XL", "2XL", "3XL"], key="core_sizes")

        st.markdown("#### ✍️ Unique AI Per-Style Copy (Title, Description & Bullets)")
        st.text_input("Core Title (Without Brand)*", key="core_title_core", on_change=on_core_field_change, args=("title_core",))
        desc_col, bul_col = st.columns(2)
        with desc_col:
            st.text_area("Unique Product Description", key="core_desc", height=160, on_change=on_core_field_change, args=("description",))
        with bul_col:
            st.text_area("Unique Bullet Points (1 per line, used in Amazon export)", key="core_bullets_text", height=160)
        st.caption("🔒 *Amazon `Generic Keywords` and Myntra `styleNote` automatically use your SEO-researched defaults.*")

        st.markdown("#### 🎨 Color Variants & Image URLs")
        for idx, cv in enumerate(st.session_state.get("temp_colors", [])):
            c_col1, c_col2, c_col3 = st.columns([1.3, 1.3, 2.8])
            with c_col1:
                if f"cname_{idx}" not in st.session_state:
                    st.session_state[f"cname_{idx}"] = match_value_to_list(cv.get("color_name", "White"), DROPDOWNS["colors"], "White")
                col_name_sel = st.selectbox(f"Color #{idx + 1}", DROPDOWNS["colors"], key=f"cname_{idx}")
                if col_name_sel == "Other / Custom...":
                    st.text_input(f"Custom Color #{idx + 1}", key=f"ccustom_{idx}")
            with c_col2:
                suggested_map = COLOR_MAPPER.get(col_name_sel, cv.get("color_map", "Multicolor"))
                if f"cmap_{idx}" not in st.session_state:
                    st.session_state[f"cmap_{idx}"] = match_value_to_list(suggested_map, DROPDOWNS["amazon_color_maps"], "White")
                st.selectbox(f"Amazon Map #{idx + 1}", DROPDOWNS["amazon_color_maps"], key=f"cmap_{idx}")
            with c_col3:
                if f"cimg_{idx}" not in st.session_state:
                    st.session_state[f"cimg_{idx}"] = cv.get("images", "")
                st.text_area(f"Image URLs #{idx + 1} (1 per line)", key=f"cimg_{idx}", height=68)

        cb1, cb2 = st.columns([1, 3])
        with cb1:
            if st.button("➕ Add Colorway"):
                new_i = len(st.session_state["temp_colors"])
                st.session_state["temp_colors"].append({"color_name": "White", "color_map": "White", "images": ""})
                st.session_state[f"cname_{new_i}"] = "White"
                st.session_state[f"cmap_{new_i}"] = "White"
                st.session_state[f"cimg_{new_i}"] = ""
                st.rerun()
        with cb2:
            if len(st.session_state.get("temp_colors", [])) > 1 and st.button("➖ Remove Last Colorway"):
                st.session_state["temp_colors"].pop()
                st.rerun()

    # --------------------------------------------------------------------------
    # ADVANCED SECTION: FULL MARKETPLACE TEMPLATE FIELDS (AMAZON, MYNTRA, MEESHO)
    # --------------------------------------------------------------------------
    amz_override_inputs = {}
    myn_override_inputs = {}
    meesho_override_inputs = {}
    with st.expander(
        f"⚙️ **Advanced: Marketplace Template Fields (Amazon: {len(amz_schema)} | Myntra: {len(myn_schema)} | Meesho: {len(meesho_schema)})**",
        expanded=False,
    ):
        adv_tab_amz, adv_tab_myn, adv_tab_meesho = st.tabs([
            f"📦 All Amazon Template Fields ({len(amz_schema)})",
            f"👗 All Myntra Template Fields ({len(myn_schema)})",
            f"🛍️ All Meesho Template Fields ({len(meesho_schema)})",
        ])
        with adv_tab_amz:
            if not amz_schema:
                st.info("👈 Upload your **Amazon Master Template (.xlsm / .xlsx)** in the left sidebar to unlock all Amazon columns.")
            else:
                amz_grid = st.columns(3)
                for idx, (fname, fmeta) in enumerate(amz_schema.items()):
                    amz_override_inputs[fname] = render_template_field(amz_grid[idx % 3], "amz", "📦", fname, fmeta)

        with adv_tab_myn:
            if not myn_schema:
                st.info("👈 Upload your **Myntra Master Template (.xlsx)** in the left sidebar to unlock all Myntra columns.")
            else:
                myn_grid = st.columns(3)
                for idx, (fname, fmeta) in enumerate(myn_schema.items()):
                    myn_override_inputs[fname] = render_template_field(myn_grid[idx % 3], "myn", "👗", fname, fmeta)

        with adv_tab_meesho:
            if not meesho_schema:
                st.info("👈 Upload your **Meesho Template (.xlsx)** in the left sidebar to unlock all Meesho columns and dropdowns.")
            else:
                meesho_grid = st.columns(3)
                for idx, (fname, fmeta) in enumerate(meesho_schema.items()):
                    meesho_override_inputs[fname] = render_template_field(meesho_grid[idx % 3], "meesho", "🛍️", fname, fmeta)

    st.session_state["current_amz_override_inputs"] = amz_override_inputs
    st.session_state["current_myn_override_inputs"] = myn_override_inputs
    st.session_state["current_meesho_override_inputs"] = meesho_override_inputs

    # --------------------------------------------------------------------------
    # REVIEW SCREEN SAVE / QUEUE CONTROLS
    # --------------------------------------------------------------------------
    st.markdown("---")
    if in_queue_mode:
        qc1, qc2, qc3, qc4 = st.columns([1.8, 1.2, 1.2, 1.2])
        with qc1:
            if st.button("✅ Approve & Save to Catalog (Next)", type="primary", width="stretch"):
                saved_code = save_current_form_to_db()
                q_idx = st.session_state["queue_idx"]
                st.session_state["draft_queue"][q_idx]["status"] = "Approved"
                st.session_state["draft_queue"][q_idx]["record"] = copy.deepcopy(db[saved_code])
                st.toast(f"Approved & Saved `{saved_code}`!", icon="✅")

                next_pending = None
                for idx_look in range(q_idx + 1, len(st.session_state["draft_queue"])):
                    if st.session_state["draft_queue"][idx_look]["status"] == "Pending Review":
                        next_pending = idx_look
                        break
                if next_pending is not None:
                    st.session_state["queue_idx"] = next_pending
                    nxt_d = st.session_state["draft_queue"][next_pending]
                    st.session_state["last_extracted_imgs"] = nxt_d["images"]
                    st.session_state["last_extracted_txt"] = nxt_d["raw_text"]
                    load_record_into_session_state(nxt_d["record"], amz_schema, myn_schema, meesho_schema)
                else:
                    st.session_state["show_add_modal"] = False
                    st.session_state["active_queue_mode"] = False
                st.rerun()
        with qc2:
            if st.button("⏭️ Skip for Now", width="stretch"):
                q_idx = st.session_state["queue_idx"]
                if q_idx < len(st.session_state["draft_queue"]) - 1:
                    st.session_state["queue_idx"] += 1
                    nxt_d = st.session_state["draft_queue"][st.session_state["queue_idx"]]
                    st.session_state["last_extracted_imgs"] = nxt_d["images"]
                    st.session_state["last_extracted_txt"] = nxt_d["raw_text"]
                    load_record_into_session_state(nxt_d["record"], amz_schema, myn_schema, meesho_schema)
                st.rerun()
        with qc3:
            if st.button("🗑️ Discard Draft", width="stretch"):
                q_idx = st.session_state["queue_idx"]
                st.session_state["draft_queue"].pop(q_idx)
                if not st.session_state["draft_queue"]:
                    st.session_state["show_add_modal"] = False
                    st.session_state["active_queue_mode"] = False
                    st.session_state["queue_idx"] = 0
                else:
                    st.session_state["queue_idx"] = min(q_idx, len(st.session_state["draft_queue"]) - 1)
                    nxt_d = st.session_state["draft_queue"][st.session_state["queue_idx"]]
                    st.session_state["last_extracted_imgs"] = nxt_d["images"]
                    st.session_state["last_extracted_txt"] = nxt_d["raw_text"]
                    load_record_into_session_state(nxt_d["record"], amz_schema, myn_schema, meesho_schema)
                st.rerun()
        with qc4:
            if st.button("Close Review Screen", width="stretch"):
                st.session_state["show_add_modal"] = False
                st.session_state["edit_product_key"] = None
                st.session_state["loaded_edit_key"] = None
                st.rerun()
    else:
        save_c1, save_c2 = st.columns([1.5, 4])
        with save_c1:
            if st.button("💾 Save Product to Catalog", type="primary", width="stretch"):
                save_current_form_to_db()
                st.session_state["show_add_modal"] = False
                st.session_state["edit_product_key"] = None
                st.session_state["loaded_edit_key"] = None
                st.rerun()
        with save_c2:
            if st.button("Cancel"):
                st.session_state["show_add_modal"] = False
                st.session_state["edit_product_key"] = None
                st.session_state["loaded_edit_key"] = None
                st.rerun()


# ==============================================================================
# FEATURE 4: SEARCH, FILTER, SORT CATALOG TABLE + DUPLICATE-STYLE BUTTON
# ==============================================================================
if not db:
    st.info("No styles found in catalog. Drop archives above or click '➕ Add Single Product' to create one.")
else:
    sf1, sf2, sf3, sf4, sf5 = st.columns([2.2, 1.3, 1.3, 1.3, 1.5])
    with sf1:
        search_query = st.text_input("🔍 Search Design Code, Title, or Color", placeholder="e.g. Floral, Asmita, Maroon, Anarkali...")
    all_fabrics = sorted({item.get("fabric", "Pure Cotton") for item in db.values() if item.get("fabric")})
    all_patterns = sorted({item.get("top_pattern", "Embroidered") for item in db.values() if item.get("top_pattern")})
    all_occasions = sorted({item.get("occasion", "Festive") for item in db.values() if item.get("occasion")})

    with sf2:
        filter_fabrics = st.multiselect("Filter Fabric", all_fabrics)
    with sf3:
        filter_patterns = st.multiselect("Filter Pattern", all_patterns)
    with sf4:
        filter_occasions = st.multiselect("Filter Occasion", all_occasions)
    with sf5:
        sort_by = st.selectbox(
            "Sort Catalog By",
            ["Design Code (A→Z)", "Design Code (Z→A)", "Price (Low→High)", "Price (High→Low)", "Title (A→Z)"],
        )

    table_data = []
    for key, item in db.items():
        colors_list = [c.get("color_name", "") for c in item.get("color_variants", [])]
        colors_str = ", ".join(colors_list) if colors_list else item.get("color", "")

        if search_query:
            q_low = search_query.strip().lower()
            haystack = f"{item.get('design_code', '')} {item.get('title_core', '')} {colors_str} {item.get('shape', '')}".lower()
            if q_low not in haystack:
                continue

        if filter_fabrics and item.get("fabric") not in filter_fabrics:
            continue
        if filter_patterns and item.get("top_pattern") not in filter_patterns:
            continue
        if filter_occasions and item.get("occasion") not in filter_occasions:
            continue

        table_data.append({
            "Select": False,
            "Design Code": item.get("design_code"),
            "Title": item.get("title_core"),
            "Colors": colors_str,
            "Fabric": item.get("fabric"),
            "Pattern": item.get("top_pattern"),
            "Neck": item.get("neck"),
            "Sleeve": item.get("sleeve_length"),
            "Shape": item.get("shape"),
            "Top Length": item.get("top_length", "Knee Length"),
            "Occasion": item.get("occasion", "Festive"),
            "MRP (₹)": int(item.get("mrp", 3999)),
            "Price (₹)": int(item.get("selling_price", 1499)),
            "Sizes": ", ".join(item.get("sizes", [])),
        })

    df_catalog = pd.DataFrame(table_data)

    if not df_catalog.empty:
        if sort_by == "Design Code (A→Z)":
            df_catalog = df_catalog.sort_values(by="Design Code", ascending=True)
        elif sort_by == "Design Code (Z→A)":
            df_catalog = df_catalog.sort_values(by="Design Code", ascending=False)
        elif sort_by == "Price (Low→High)":
            df_catalog = df_catalog.sort_values(by="Price (₹)", ascending=True)
        elif sort_by == "Price (High→Low)":
            df_catalog = df_catalog.sort_values(by="Price (₹)", ascending=False)
        elif sort_by == "Title (A→Z)":
            df_catalog = df_catalog.sort_values(by="Title", ascending=True)

    st.caption(f"Showing **{len(df_catalog)}** of **{len(db)}** styles in catalog")

    edited_df = st.data_editor(
        df_catalog,
        column_config={
            "Select": st.column_config.CheckboxColumn("Select", default=False),
            "Design Code": st.column_config.TextColumn("Design Code", disabled=True),
            "Title": st.column_config.TextColumn("Title", disabled=True),
        },
        disabled=[c for c in df_catalog.columns if c != "Select"],
        hide_index=True,
        width="stretch",
    )

    selected_designs = edited_df[edited_df["Select"] == True]["Design Code"].tolist() if not edited_df.empty else []

    if st.session_state.get("trigger_delete", False):
        if not selected_designs:
            st.warning("Please tick the checkbox next to the product(s) you want to delete.")
        else:
            for d in selected_designs:
                if d in db:
                    del db[d]
            save_db(db)
            st.session_state["trigger_delete"] = False
            st.rerun()

    if len(selected_designs) == 1:
        act_c1, act_c2, _ = st.columns([1.5, 1.8, 3])
        sel_key = selected_designs[0]
        with act_c1:
            if st.button(f"✏️ Edit Selected ({sel_key})", width="stretch"):
                st.session_state["edit_product_key"] = sel_key
                st.session_state["show_add_modal"] = False
                st.session_state["active_queue_mode"] = False
                st.session_state["loaded_edit_key"] = None
                st.rerun()
        with act_c2:
            if st.button(f"📑 Duplicate Style as Variant ({sel_key})", width="stretch"):
                base_rec = copy.deepcopy(db[sel_key])
                suffix_num = 1
                new_code = f"{sel_key}-Copy"
                while new_code in db:
                    suffix_num += 1
                    new_code = f"{sel_key}-Copy{suffix_num}"
                base_rec["design_code"] = new_code
                db[new_code] = base_rec
                save_db(db)
                st.session_state["edit_product_key"] = new_code
                st.session_state["show_add_modal"] = False
                st.session_state["active_queue_mode"] = False
                st.session_state["loaded_edit_key"] = None
                st.toast(f"Duplicated `{sel_key}` -> `{new_code}`! Opening editor...", icon="📑")
                st.rerun()

    st.markdown("---")

    # ==============================================================================
    # 3. LISTING HUB (AMAZON, MYNTRA & MEESHO + DROPDOWN VALIDATION BEFORE EXPORT)
    # ==============================================================================
    st.subheader("🚀 List Selected Products")

    if not selected_designs:
        st.write("👈 *Tick one or more products in the catalog table above to configure and generate listing files.*")
    else:
        st.success(f"Selected **{len(selected_designs)}** product(s): **{', '.join(selected_designs)}**")

        c_plat, c_brand, c_tpl = st.columns([1.6, 2.0, 2.4])

        meesho_subtype = "Kurta with Dupatta & Bottomwear"
        shared_meesho_product_name = ""
        shared_meesho_mrp = ""
        shared_meesho_gst = "5"
        shared_meesho_hsn = ""
        shared_meesho_inv = "100"
        shared_meesho_coo = "India"
        shared_meesho_mfr_name = "Kurti Villa"
        shared_meesho_mfr_addr = "3015, Third Floor, The Palladium Mall, Yogi Chowk, Surat, Gujarat - 395010"
        shared_meesho_mfr_pin = "395010"
        shared_meesho_pkr_name = "Kurti Villa"
        shared_meesho_pkr_addr = "3015, Third Floor, The Palladium Mall, Yogi Chowk, Surat, Gujarat - 395010"
        shared_meesho_pkr_pin = "395010"
        shared_meesho_desc = ""

        with c_plat:
            marketplace = st.selectbox("Select Target Marketplace", ["Myntra", "Amazon.in", "Meesho"])
            if marketplace == "Meesho":
                meesho_subtype = st.selectbox(
                    "Meesho Template Type",
                    ["Kurta with Dupatta & Bottomwear", "Kurta with Bottomwear"],
                    help="Top Bottom Sets can be added next once its template is loaded.",
                )
                category_val = meesho_subtype
            else:
                default_cat = "Kurta Sets" if marketplace == "Myntra" else "KURTA"
                category_val = st.text_input("Category / Product Type", value=default_cat)

        with c_brand:
            if marketplace == "Myntra":
                selected_brands = st.multiselect(
                    "Select Brands to Generate",
                    ["KALINI", "MITERA", "PERVAS", "PERABIN"],
                    default=["KALINI", "MITERA", "PERVAS", "PERABIN"],
                )
            elif marketplace == "Amazon.in":
                selected_brands = st.multiselect(
                    "Select Brand(s)",
                    ["PERVAS", "PERABIN"],
                    default=["PERVAS"],
                )
            else:
                st.text_input("Meesho Brand", value="Kurti Villa", disabled=True)
                selected_brands = ["Kurti Villa"]

        with c_tpl:
            uploaded_template = st.file_uploader(
                f"Upload Latest {marketplace} Template (.xlsx / .xlsm)",
                type=["xlsx", "xlsm"],
            )

        if marketplace == "Meesho":
            first_prod = db[selected_designs[0]]
            with st.expander("🛍️ **Meesho Shared Export Settings (Same Across All Rows in This Export)**", expanded=True):
                m_c1, m_c2, m_c3, m_c4 = st.columns(4)
                with m_c1:
                    shared_meesho_product_name = st.text_input(
                        "Base Product Name (SKU appended at end)",
                        value=f"Kurti Villa - {first_prod.get('title_core', 'Kurta Set')}",
                    )
                    shared_meesho_mrp = st.text_input("Shared MRP", value=str(first_prod.get("mrp", 3999)))
                with m_c2:
                    shared_meesho_gst = st.text_input("Shared GST %", value="5")
                    shared_meesho_hsn = st.text_input("Shared HSN ID", value=str(first_prod.get("hsn", "62114210")))
                with m_c3:
                    shared_meesho_inv = st.text_input("Shared Inventory", value="100")
                    shared_meesho_coo = st.text_input("Country of Origin", value="India")
                with m_c4:
                    shared_meesho_mfr_name = st.text_input("Manufacturer Name", value="Kurti Villa")
                    shared_meesho_pkr_name = st.text_input("Packer Name", value="Kurti Villa")

                m_a1, m_a2, m_a3, m_a4 = st.columns(4)
                with m_a1:
                    shared_meesho_mfr_addr = st.text_input("Manufacturer Address", value=shared_meesho_mfr_addr)
                with m_a2:
                    shared_meesho_mfr_pin = st.text_input("Manufacturer Pincode", value=shared_meesho_mfr_pin)
                with m_a3:
                    shared_meesho_pkr_addr = st.text_input("Packer Address", value=shared_meesho_pkr_addr)
                with m_a4:
                    shared_meesho_pkr_pin = st.text_input("Packer Pincode", value=shared_meesho_pkr_pin)

                shared_meesho_desc = st.text_area(
                    "Shared Meesho Product Description",
                    value=first_prod.get("description", AMAZON_EXACT_DESCRIPTION),
                    height=85,
                )

        if st.button(f"⚡ Generate {marketplace} Bulk Upload File for {len(selected_designs)} Product(s)", type="primary", width="stretch"):
            if marketplace == "Meesho":
                active_tpl = uploaded_template or tpl_meesho_sidebar
            elif marketplace == "Myntra":
                active_tpl = uploaded_template or tpl_myn_sidebar
            else:
                active_tpl = uploaded_template or tpl_amz_sidebar

            if not active_tpl:
                st.error(f"Please upload the {marketplace} template file (here or in the sidebar).")
            elif not selected_brands:
                st.error("Please select at least one brand.")
            else:
                active_tpl.seek(0)
                is_xlsm = active_tpl.name.lower().endswith(".xlsm")
                keep_vba_flag = True if is_xlsm else False
                out_ext = ".xlsm" if is_xlsm else ".xlsx"
                out_mime = "application/vnd.ms-excel.sheet.macroEnabled.12" if is_xlsm else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

                wb = openpyxl.load_workbook(active_tpl, keep_vba=keep_vba_flag)

                if marketplace == "Meesho":
                    ws = _locate_meesho_fill_sheet(wb, meesho_subtype)
                    header_row = 3
                    start_row = 5
                elif marketplace == "Myntra":
                    sheet_name = "Kurta Sets" if "set" in category_val.lower() else "Kurtas"
                    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
                    header_row = 3
                    start_row = 4
                else:
                    ws = wb["Template"] if "Template" in wb.sheetnames else wb.active
                    header_row = 4
                    start_row = 7
                    for c in range(1, ws.max_column + 1):
                        ws.cell(row=6, column=c).value = None

                col_map = {}
                header_names = []
                for c in range(1, ws.max_column + 1):
                    h_val = ws.cell(row=header_row, column=c).value
                    if h_val:
                        col_name_clean = (
                            str(h_val).strip().splitlines()[0].strip()
                            if marketplace == "Meesho"
                            else str(h_val).strip()
                        )
                        if col_name_clean and not col_name_clean.lower().startswith("fields + description"):
                            if col_name_clean not in col_map:
                                col_map[col_name_clean] = []
                                header_names.append(col_name_clean)
                            col_map[col_name_clean].append(c)

                def write_cell(row_idx, col_name, value, occurrence=0):
                    if value is None or str(value).strip() == "":
                        return
                    target_col_name = None
                    if col_name in col_map:
                        target_col_name = col_name
                    elif header_names:
                        match, score, _ = process.extractOne(col_name, header_names, scorer=fuzz.token_sort_ratio)
                        if score >= 88:
                            target_col_name = match
                    if target_col_name and target_col_name in col_map:
                        cols = col_map[target_col_name]
                        if occurrence < len(cols):
                            ws.cell(row=row_idx, column=cols[occurrence], value=value)

                current_row = start_row
                group_id_counter = 1

                for d_name in selected_designs:
                    prod = db[d_name]
                    colorways = prod.get("color_variants", [{"color_name": "White", "color_map": "White", "images": []}])
                    amz_ovr = {k: ("" if v == BLANK_MARKER else v) for k, v in prod.get("amazon_overrides", {}).items()}
                    myn_ovr = {k: ("" if v == BLANK_MARKER else v) for k, v in prod.get("myntra_overrides", {}).items()}
                    meesho_ovr = {k: ("" if v == BLANK_MARKER else v) for k, v in prod.get("meesho_overrides", {}).items()}
                    amz_base_defaults, myn_base_defaults, meesho_base_defaults = compute_baseline_template_maps(
                        prod, meesho_subtype=meesho_subtype
                    )

                    raw_fabric = prod.get("fabric", "Pure Cotton")
                    prod_bullets = prod.get("bullet_points", DEFAULT_BULLETS) or DEFAULT_BULLETS

                    for brand in selected_brands:
                        brand_email = "pervas0007@gmail.com" if brand == "PERVAS" else "perabin32544@gmail.com"

                        # AMAZON PARENT ROW
                        if marketplace == "Amazon.in":
                            parent_sku = f"{brand}-{prod.get('design_code')}-Parent"
                            parent_title = f"{brand} Women's {raw_fabric} {prod.get('top_pattern', 'Printed')} Kurta Pant Set ({prod.get('design_code')})"

                            p_row = {
                                **amz_base_defaults,
                                **amz_ovr,
                                "Status": "Active",
                                "Title": parent_title,
                                "SKU": parent_sku,
                                "Product Type": category_val.upper(),
                                "Parentage Level": "Parent",
                                "Parent SKU": "",
                                "Variation Theme Name": "SIZE/COLOR",
                                "Item Name": parent_title,
                                "Brand Name": brand,
                                "Generic Keywords": amz_ovr.get("Generic Keywords") or SEO_RESEARCHED_GENERIC_KEYWORDS,
                                "Manufacturer": brand_email,
                                "Manufacturer Contact Information": brand_email,
                                "Packer Contact Information": brand_email,
                            }

                            for col_name, val in p_row.items():
                                write_cell(current_row, col_name, val)

                            first_c_imgs = colorways[0].get("images", [])
                            if first_c_imgs:
                                write_cell(current_row, "Main Image URL", first_c_imgs[0])
                                for i_idx, img_url in enumerate(first_c_imgs[1:8]):
                                    write_cell(current_row, "Other Image URL", img_url, occurrence=i_idx)

                            for b_idx, b_text in enumerate(prod_bullets[:5]):
                                write_cell(current_row, "Bullet Point", b_text, occurrence=b_idx)

                            current_row += 1

                        # CHILD / VARIANT ROWS: LOOP THROUGH EVERY COLORWAY & SIZE
                        for cway in colorways:
                            c_name = cway.get("color_name", "White")
                            c_map = cway.get("color_map", c_name)
                            c_imgs = cway.get("images", [])

                            for sz in prod.get("sizes", []):
                                amz_size_val = AMAZON_SIZE_MAP.get(sz.upper(), sz)
                                myntra_size = "XXL" if sz.upper() in ["2XL", "XXL"] else sz
                                m = prod.get("measurements", {}).get(sz, {})

                                if marketplace == "Meesho":
                                    sz_chart = MEESHO_DEFAULT_SIZE_CHART.get(sz.upper(), MEESHO_DEFAULT_SIZE_CHART["M"])
                                    meesho_var_size = sz_chart["Variation"]
                                    sku_id = f"{prod.get('design_code')}-{c_name}-{meesho_var_size}"
                                    style_id = f"{prod.get('design_code')}-{c_name}"
                                    final_prod_name = f"{shared_meesho_product_name.strip()} - {sku_id}"
                                    has_dup = "dupatta" in meesho_subtype.lower()
                                    sp_num = float(prod.get("selling_price", 1499))
                                    mrp_num = float(shared_meesho_mrp or prod.get("mrp", 3999))
                                    meesho_price_val = str(int(min(sp_num, mrp_num - 1))) if mrp_num > 1 else str(int(sp_num))

                                    m_row = {
                                        **meesho_base_defaults,
                                        **meesho_ovr,
                                        "Product Name": final_prod_name,
                                        "Variation": meesho_var_size,
                                        "Meesho Price": meesho_price_val,
                                        "MRP": shared_meesho_mrp,
                                        "GST %": shared_meesho_gst,
                                        "HSN ID": shared_meesho_hsn,
                                        "Inventory": shared_meesho_inv,
                                        "Country of Origin": shared_meesho_coo,
                                        "Manufacturer Name": shared_meesho_mfr_name,
                                        "Manufacturer Address": shared_meesho_mfr_addr,
                                        "Manufacturer Pincode": shared_meesho_mfr_pin,
                                        "Packer Name": shared_meesho_pkr_name,
                                        "Packer Address": shared_meesho_pkr_addr,
                                        "Packer Pincode": shared_meesho_pkr_pin,
                                        "Kurta Color": c_name,
                                        "Bottomwear Color": c_name,
                                        "Dupatta Color": c_name if has_dup else "NA",
                                        "Product ID / Style ID": style_id,
                                        "SKU ID": sku_id,
                                        "Brand Name": "Kurti Villa",
                                        "Brand": "Kurti Villa",
                                        "Group ID": f"Group {group_id_counter:02d}",
                                        "Product Description": shared_meesho_desc,
                                        "Bottom Length Size": sz_chart["Bottom Length Size"],
                                        "Bottom Waist Size": sz_chart["Bottom Waist Size"],
                                        "Bottom Hip Size": sz_chart["Bottom Hip Size"],
                                        "Bust Size": sz_chart["Bust Size"],
                                        "Kurta Length Size": sz_chart["Kurta Length Size"],
                                        "Top Length Size": sz_chart["Top Length Size"],
                                        "Kurta Waist Size": sz_chart["Kurta Waist Size"],
                                        "Kurta Hip Size": sz_chart["Kurta Hip Size"],
                                        "Shoulder Size": sz_chart["Shoulder Size"],
                                        "Dupatta Length Size": sz_chart["Dupatta Length Size"] if has_dup else "",
                                    }

                                    for col_name, val in m_row.items():
                                        write_cell(current_row, col_name, val)

                                    img_cols_meesho = ["Image 1 (Front)", "Image 2", "Image 3", "Image 4"]
                                    for i_idx, img_url in enumerate(c_imgs[:4]):
                                        write_cell(current_row, img_cols_meesho[i_idx], img_url)

                                elif marketplace == "Myntra":
                                    sku = f"{brand}-P-{prod.get('design_code')}-{c_name}-{myntra_size}"
                                    art_num = f"{brand}-P-{prod.get('design_code')}-{c_name}"
                                    display_name = f"{brand} {c_name} {prod.get('title_core', '')}"

                                    style_note_text = build_default_myntra_style_note(
                                        brand=brand,
                                        raw_fabric=raw_fabric,
                                        neck=prod.get("neck", "classic"),
                                    )

                                    m_row = {
                                        **myn_base_defaults,
                                        **myn_ovr,
                                        "styleGroupId": group_id_counter,
                                        "vendorSkuCode": sku,
                                        "vendorArticleNumber": art_num,
                                        "vendorArticleName": display_name,
                                        "productDisplayName": display_name,
                                        "brand": brand,
                                        "articleType": category_val,
                                        "Brand Size": myntra_size,
                                        "Standard Size": myntra_size,
                                        "Brand Colour (Remarks)": c_name,
                                        "Prominent Colour": c_map,
                                        "SKUCode": sku,
                                        "styleNote": myn_ovr.get("styleNote") or style_note_text,
                                        "Across Shoulder ( Inches )": m.get("Across Shoulder"),
                                        "Bust ( Inches )": m.get("Bust"),
                                        "Chest ( Inches )": m.get("Chest"),
                                        "Front Length ( Inches )": m.get("Front Length"),
                                        "Hips ( Inches )": m.get("Hips"),
                                        "Waist ( Inches )": m.get("Waist"),
                                        "Inseam Length ( Inches )": m.get("Inseam Length"),
                                    }

                                    for col_name, val in m_row.items():
                                        write_cell(current_row, col_name, val)

                                else:
                                    child_sku = f"{brand}-{prod.get('design_code')}-{c_name}-{sz}"
                                    parent_sku = f"{brand}-{prod.get('design_code')}-Parent"
                                    child_title = f"{brand} Women's {raw_fabric} Kurta Pant Set ({prod.get('design_code')} {c_name} {sz})"

                                    c_row = {
                                        **amz_base_defaults,
                                        **amz_ovr,
                                        "Status": "Active",
                                        "Title": child_title,
                                        "SKU": child_sku,
                                        "Product Type": category_val.upper(),
                                        "Parentage Level": "Child",
                                        "Parent SKU": parent_sku,
                                        "Variation Theme Name": "SIZE/COLOR",
                                        "Item Name": child_title,
                                        "Brand Name": brand,
                                        "Apparel Size Value": amz_size_val,
                                        "Shirt Size Value": amz_size_val,
                                        "Color": c_name,
                                        "Color Map": c_map,
                                        "Generic Keywords": amz_ovr.get("Generic Keywords") or SEO_RESEARCHED_GENERIC_KEYWORDS,
                                        "Manufacturer": brand_email,
                                        "Manufacturer Contact Information": brand_email,
                                        "Packer Contact Information": brand_email,
                                    }

                                    for col_name, val in c_row.items():
                                        write_cell(current_row, col_name, val)

                                    if c_imgs:
                                        write_cell(current_row, "Main Image URL", c_imgs[0])
                                        for i_idx, img_url in enumerate(c_imgs[1:8]):
                                            write_cell(current_row, "Other Image URL", img_url, occurrence=i_idx)

                                    for b_idx, b_text in enumerate(prod_bullets[:5]):
                                        write_cell(current_row, "Bullet Point", b_text, occurrence=b_idx)

                                current_row += 1
                            group_id_counter += 1

                dropdown_fixes = sanitize_workbook_against_dropdowns(
                    wb=wb,
                    ws=ws,
                    header_row=header_row,
                    start_row=start_row,
                    end_row=current_row - 1,
                    product_type=category_val.upper(),
                )

                output = io.BytesIO()
                wb.save(output)
                output.seek(0)

                total_rows = current_row - start_row
                st.session_state["generated_file"] = {
                    "data": output.getvalue(),
                    "filename": f"{marketplace}_bulk_listing_{len(selected_designs)}_styles{out_ext}",
                    "mime": out_mime,
                    "rows": total_rows,
                    "designs_count": len(selected_designs),
                    "brands_count": len(selected_brands),
                    "marketplace": marketplace,
                    "dropdown_fixes": dropdown_fixes,
                }

        if "generated_file" in st.session_state:
            gen = st.session_state["generated_file"]
            st.success(f"🎉 Generated {gen['rows']} total rows across {gen['designs_count']} style(s) and {gen['brands_count']} brand(s)!")
            fixes_list = gen.get("dropdown_fixes", [])
            if fixes_list:
                with st.expander(f"🛡️ Pre-Export Dropdown Validation: Auto-snapped {len(fixes_list)} cell(s) to valid template options", expanded=True):
                    st.dataframe(pd.DataFrame(fixes_list), hide_index=True, width="stretch")
            st.download_button(
                label=f"📥 Download Bulk Upload Sheet ({gen['marketplace']})",
                data=gen["data"],
                file_name=gen["filename"],
                mime=gen["mime"],
                width="stretch",
            )
