"""
format_schemes.py

Reads an input Excel file (SchemeRequest sheet or file) and outputs:
 - SchemeMaster.xlsx
 - SchemeMapping.xlsx

Requirements:
    pip install pandas openpyxl

Usage:
    python format_schemes.py path/to/SchemeRequest.xlsx
    (or import process_scheme_request and call programmatically)

Author: ChatGPT (GPT-5)
"""

from pathlib import Path
import pandas as pd
from datetime import datetime
import math
import sys

# ---------- Configuration / Defaults ----------
SCHEME_MASTER_COLUMNS = [
    "Scheme_Code",
    "Description",
    "Short_Description",
    "Scheme_Type",
    "Valid_From",
    "Valid_To",
    "Scheme_Buy_Logic",
    "Scheme_Process_Type",
    "Promotion_Group_Name",
    "Level_Type",
    "Level_Desc",
    "Promotion_Group_Logic",
    "Promotion_Get_Type",
    "Promotion_Slab_Description",
    "Promotion_Slab_Buy_Min",
    "Promotion_Slab_Buy_Max",
    "Promotion_Slab_Get_Discount",
    "Promotion_Slab_Buy_UOM",
    "Slab_Max_Limit",
    "Free_Product_Desc",
    "Free_Product_UOM",
    "Free_Product_Qty",
    "Variance",
    "Retailer_Apply_Count",
    "BillLevel",
    "BillLevelMinValue",
    "BillLevelMaxValue",
    "SchemeBudgetAmount",
]

SCHEME_MAPPING_COLUMNS = [
    "Distributor_Code",
    "Branch_code",
    "Channel_Code",
    "SubChannel_Code",
    "Scheme_Code",
    "StoreTier",
    "StoreCode",
]

# Defaults / placeholders
DEFAULT_SCHEME_BUY_LOGIC = "ONLY"
DEFAULT_SCHEME_PROCESS_TYPE = "One Time Process"
DEFAULT_PROMO_GROUP_LOGIC = "ONLY"
DEFAULT_PROMO_SLAB_UOM = "PIECE"
DEFAULT_LEVEL_DESC = "123456"
DEFAULT_BILLLEVEL = "N"
LAST_SLAB_MAX = 999999999

# mapping for Level_Type
LEVEL_TYPE_MAP = {
    "Item barcode": "Parent SKU",
    "Brand": "Brand",
    "Category": "Category",
}

# ---------- Helper functions ----------

def int_validate_and_get(value, field_name, row_index, allow_nan=False):
    if pd.isna(value) or value == "":
        if allow_nan:
            return None
        raise ValueError(f"Row {row_index}: Field '{field_name}' is required and missing.")
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            return int(value)
        else:
            raise ValueError(f"Row {row_index}: Field '{field_name}' must be a whole number. Got {value}")
    if isinstance(value, int):
        return value
    try:
        if "." in str(value):
            f = float(value)
            if f.is_integer():
                return int(f)
            raise ValueError
        return int(value)
    except Exception:
        raise ValueError(f"Row {row_index}: Field '{field_name}' must be a whole number. Got '{value}'")

def validate_yyyymmdd(value, field_name, row_index):
    """
    Validate that value is in YYYYMMDD format and represents a valid date.
    Returns the original YYYYMMDD string (not a Timestamp).
    """
    if pd.isna(value) or value == "":
        raise ValueError(f"Row {row_index}: Field '{field_name}' is required and missing.")
    s = str(value).strip()
    if not (len(s) == 8 and s.isdigit()):
        raise ValueError(f"Row {row_index}: Field '{field_name}' must be in YYYYMMDD format. Got '{value}'")
    try:
        # Just validate — discard the parsed date, keep the string
        pd.to_datetime(s, format="%Y%m%d")
        return s
    except Exception:
        raise ValueError(f"Row {row_index}: Field '{field_name}' must be a valid date in YYYYMMDD format. Got '{value}'")

def month_year_three_letter(dt_str):
    """Convert YYYYMMDD string -> 'Mon YYYY' for promo group naming"""
    if pd.isna(dt_str) or dt_str == "":
        return ""
    try:
        d2 = pd.to_datetime(dt_str, format="%Y%m%d")
        return d2.strftime("%b %Y")
    except Exception:
        return str(dt_str)

def build_description(scheme_desc, discounts):
    joined = "/".join(
        str(int(d)) if (isinstance(d, (int,float)) and float(d).is_integer()) else str(d)
        for d in discounts
    )
    return f"{scheme_desc} @ {joined}% OFF"

def build_short_description(slabs_info):
    n = len(slabs_info)
    if n == 0: return ""
    if n == 1:
        s1 = slabs_info[0]
        return f"GET {s1['get_discount']}% OFF for {s1['buy_min']} or more"
    if n == 2:
        s1, s2 = slabs_info
        return (f"GET {s1['get_discount']}% OFF for {s1['buy_min']}-{s1['buy_max']} PCS, "
                f"{s2['get_discount']}% OFF for {s2['buy_min']} or more")
    if n == 3:
        s1, s2, s3 = slabs_info
        return (f"GET {s1['get_discount']}/{s2['get_discount']}/{s3['get_discount']}% OFF for minimum "
                f"{s1['buy_max']}/{s2['buy_max']}/{s3['buy_max']} PCS")
    s1, s2, s3, s4 = slabs_info
    return (f"GET {s1['get_discount']}/{s2['get_discount']}/{s3['get_discount']}/{s4['get_discount']}% OFF for minimum "
            f"{s1['buy_max']}/{s2['buy_max']}/{s3['buy_max']}/{s4['buy_max']} PCS")

def build_promotion_slab_description(slabs_info, idx):
    s = slabs_info[idx]
    n = len(slabs_info)
    is_last = (idx == n - 1)
    if n == 1:
        return f"PROMO {s['get_discount']}% OFF for {s['buy_min']} or more"
    if not is_last:
        return f"PROMO {s['get_discount']}% OFF for {s['buy_min']}-{s['buy_max']} PCS"
    else:
        return f"PROMO {s['get_discount']}% OFF for {s['buy_min']} or more"

# ---------- Main processing function ----------

def process_scheme_request(
    input_path,
    output_scheme_master_path="SchemeMaster.xlsx",
    output_scheme_mapping_path="SchemeMapping.xlsx",
    sheet_name=None
):
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    if sheet_name:
        df = pd.read_excel(input_path, sheet_name=sheet_name, engine="openpyxl")
    else:
        xls = pd.ExcelFile(input_path, engine="openpyxl")
        chosen = None
        for s in xls.sheet_names:
            if s.strip().lower() in ("schemerequest", "scheme request", "sheet1", "sheet 1"):
                chosen = s
                break
        if not chosen:
            chosen = xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=chosen, engine="openpyxl", header=1)

    df.columns = [str(c).strip() for c in df.columns]

    required_cols = [
        "Scheme Code", "Scheme Description", "Valid From", "Valid To", "Program Name",
        "RedemptionLimit", "Buy Type", "Get Type", "Buy Product Level", "Buy Product Level Desc",
        "Slab 1 Buy Minimum (Item)", "Slab 1 Buy Maximum (Item)", "Slab 1 Get Discount",
        "Slab 2 Buy Minimum (Item)", "Slab 2 Buy Maximum (Item)", "Slab 2 Get Discount",
        "Slab 3 Buy Minimum (Item)", "Slab 3 Buy Maximum (Item)", "Slab 3 Get Discount",
        "Slab 4 Buy Minimum (Item)", "Slab 4 Buy Maximum (Item)", "Slab 4 Get Discount",
        "Scheme Mapping"
    ]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"Input is missing expected columns: {missing}")

    master_rows = []
    mapping_rows = []

    for idx, row in df.iterrows():
        row_index_for_errors = idx + 2
        scheme_code = row.get("Scheme Code")
        scheme_desc = row.get("Scheme Description") or ""

        # --- New strict date validation (keeps YYYYMMDD string) ---
        valid_from = validate_yyyymmdd(row.get("Valid From"), "Valid From", row_index_for_errors)
        valid_to = validate_yyyymmdd(row.get("Valid To"), "Valid To", row_index_for_errors)

        program_name = (row.get("Program Name") or "").strip()
        redemption_limit = row.get("RedemptionLimit")
        buy_type = row.get("Buy Type")
        get_type = row.get("Get Type")
        buy_product_level = (row.get("Buy Product Level") or "").strip()
        scheme_mapping_value = (row.get("Scheme Mapping") or "").strip()

        redemption_limit_int = int_validate_and_get(
            redemption_limit, "RedemptionLimit", row_index_for_errors, allow_nan=True
        )

        slabs_info = []
        for s in range(1, 5):
            buy_min_col = f"Slab {s} Buy Minimum (Item)"
            buy_max_col = f"Slab {s} Buy Maximum (Item)"
            get_disc_col = f"Slab {s} Get Discount"

            buy_min_raw = row.get(buy_min_col)
            buy_max_raw = row.get(buy_max_col)
            get_disc_raw = row.get(get_disc_col)

            present = not (pd.isna(get_disc_raw) and pd.isna(buy_min_raw) and pd.isna(buy_max_raw))
            if not present:
                continue

            buy_min = int_validate_and_get(buy_min_raw, buy_min_col, row_index_for_errors, allow_nan=False)
            buy_max = int_validate_and_get(buy_max_raw, buy_max_col, row_index_for_errors, allow_nan=False)

            if pd.isna(get_disc_raw) or get_disc_raw == "":
                get_discount = ""
            else:
                try:
                    gf = float(get_disc_raw)
                    get_discount = int(gf) if gf.is_integer() else gf
                except Exception:
                    get_discount = str(get_disc_raw)

            slabs_info.append({
                "buy_min": buy_min,
                "buy_max": buy_max,
                "get_discount": get_discount
            })

        if len(slabs_info) == 0:
            print(f"Warning: Row {row_index_for_errors} ('{scheme_code}') has no slab data — skipping.")
            continue

        discounts_list = [s["get_discount"] for s in slabs_info]
        description = build_description(scheme_desc, discounts_list)
        short_description = build_short_description(slabs_info)
        scheme_type = buy_type

        to_month_year = month_year_three_letter(valid_to)
        if program_name.lower() == "gtx 2x bonanza":
            promo_group_name = f"GTX HFS Large 2X BONANZA ({to_month_year})"
        elif program_name.lower() == "gtx lotsell":
            promo_group_name = f"GTX HFS Large ({to_month_year})"
        else:
            promo_group_name = f"{program_name} ({to_month_year})" if program_name else ""

        level_type = LEVEL_TYPE_MAP.get(buy_product_level, buy_product_level if buy_product_level else "")
        level_desc = DEFAULT_LEVEL_DESC
        promo_group_logic = DEFAULT_PROMO_GROUP_LOGIC
        promotion_get_type = get_type

        nslabs = len(slabs_info)
        for si, slab in enumerate(slabs_info):
            promo_buy_max = LAST_SLAB_MAX if si == nslabs - 1 else slab["buy_max"]
            master_row = {
                "Scheme_Code": scheme_code,
                "Description": description,
                "Short_Description": short_description,
                "Scheme_Type": scheme_type,
                "Valid_From": valid_from,
                "Valid_To": valid_to,
                "Scheme_Buy_Logic": DEFAULT_SCHEME_BUY_LOGIC,
                "Scheme_Process_Type": DEFAULT_SCHEME_PROCESS_TYPE,
                "Promotion_Group_Name": promo_group_name,
                "Level_Type": level_type,
                "Level_Desc": level_desc,
                "Promotion_Group_Logic": promo_group_logic,
                "Promotion_Get_Type": promotion_get_type,
                "Promotion_Slab_Description": build_promotion_slab_description(slabs_info, si),
                "Promotion_Slab_Buy_Min": slab["buy_min"],
                "Promotion_Slab_Buy_Max": promo_buy_max,
                "Promotion_Slab_Get_Discount": slab["get_discount"],
                "Promotion_Slab_Buy_UOM": DEFAULT_PROMO_SLAB_UOM,
                "Slab_Max_Limit": "",
                "Free_Product_Desc": "",
                "Free_Product_UOM": "",
                "Free_Product_Qty": "",
                "Variance": "",
                "Retailer_Apply_Count": redemption_limit_int if redemption_limit_int is not None else "",
                "BillLevel": DEFAULT_BILLLEVEL,
                "BillLevelMinValue": "",
                "BillLevelMaxValue": "",
                "SchemeBudgetAmount": ""
            }
            master_rows.append(master_row)

        mapping_row = None
        if scheme_mapping_value.lower() == "by-branch-sub-channel":
            mapping_row = {
                "Distributor_Code": "By Branch Sub Channel",
                "Branch_code": "",
                "Channel_Code": "",
                "SubChannel_Code": "",
                "Scheme_Code": scheme_code,
                "StoreTier": "",
                "StoreCode": ""
            }
        elif scheme_mapping_value.lower() == "by-region-sub-channel":
            mapping_row = {
                "Distributor_Code": "By Region Sub Channel",
                "Branch_code": "",
                "Channel_Code": "",
                "SubChannel_Code": "",
                "Scheme_Code": scheme_code,
                "StoreTier": "",
                "StoreCode": ""
            }
        elif scheme_mapping_value:
            mapping_row = {
                "Distributor_Code": scheme_mapping_value,
                "Branch_code": "",
                "Channel_Code": "",
                "SubChannel_Code": "",
                "Scheme_Code": scheme_code,
                "StoreTier": "",
                "StoreCode": ""
            }
        if mapping_row:
            mapping_rows.append(mapping_row)

    if len(master_rows) == 0:
        print("No master rows generated. SchemeMaster will be empty.")
        df_master = pd.DataFrame(columns=SCHEME_MASTER_COLUMNS)
    else:
        df_master = pd.DataFrame(master_rows, columns=SCHEME_MASTER_COLUMNS)

    if len(mapping_rows) == 0:
        print("No mapping rows generated. SchemeMapping will be empty.")
        df_mapping = pd.DataFrame(columns=SCHEME_MAPPING_COLUMNS)
    else:
        df_mapping = pd.DataFrame(mapping_rows, columns=SCHEME_MAPPING_COLUMNS)

    df_master.to_excel(output_scheme_master_path, index=False, engine="openpyxl")
    df_mapping.to_excel(output_scheme_mapping_path, index=False, engine="openpyxl")

    print(f"Wrote SchemeMaster: {output_scheme_master_path}")
    print(f"Wrote SchemeMapping: {output_scheme_mapping_path}")
    return df_master, df_mapping

# ---------- If executed as script ----------
if __name__ == "__main__":
    default_input = Path(__file__).parent / "SchemeRequest.xlsx"
    if len(sys.argv) < 2:
        input_file = default_input
        print(f"No input file given. Using default: {input_file}")
    else:
        input_file = Path(sys.argv[1])

    try:
        process_scheme_request(input_file,
                               output_scheme_master_path="SchemeMaster.xlsx",
                               output_scheme_mapping_path="SchemeMapping.xlsx")
    except Exception as e:
        print("ERROR:", e)
        raise

