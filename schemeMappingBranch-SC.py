"""
This works for Branch-SubChannel
scheme_request_to_master.py

Reads SchemeRequest Excel file from current folder (named either SchemeRequest.xlsx or SchemeRequest.xls).
Creates SchemeMaster.xlsx (SchemeMapping output) using Logic 1 and Logic 2 described by the user.

Requirements:
    pip install pandas openpyxl

Usage:
    python scheme_request_to_master.py
"""

import os
import pandas as pd

INPUT_FILENAMES = ["SchemeRequestSM.xlsx", "SchemeRequestSM.xls", "SchemeRequestSM.xlsx"]
OUTPUT_FILENAME = "SchemeMaster.xlsx"

# -----------------------------
# Hard-coded distributor-branch map and region for every branch code
# -----------------------------
BRANCH_TO_DISTRIBUTOR = {
    # GMA
    "1015": {"Distributor_Code": 4, "Region": "GMA"},
    "1042": {"Distributor_Code": 4, "Region": "GMA"},
    "3321": {"Distributor_Code": 4, "Region": "GMA"},
    "4534": {"Distributor_Code": 4, "Region": "GMA"},
    "21": {"Distributor_Code": 3, "Region": "GMA"},
    "36": {"Distributor_Code": 3, "Region": "GMA"},
    "57": {"Distributor_Code": 3, "Region": "SL"},  # Quezon = SL
    # SL
    "81": {"Distributor_Code": 3, "Region": "SL"},
    "83": {"Distributor_Code": 3, "Region": "SL"},
    "85": {"Distributor_Code": 3, "Region": "SL"},
    # NL
    "1416": {"Distributor_Code": 6, "Region": "NL"},
    "1427": {"Distributor_Code": 6, "Region": "NL"},
    "1438": {"Distributor_Code": 6, "Region": "NL"},
    "1449": {"Distributor_Code": 6, "Region": "NL"},
    "1460": {"Distributor_Code": 6, "Region": "NL"},
    "1471": {"Distributor_Code": 6, "Region": "NL"},
    "2020": {"Distributor_Code": 6, "Region": "NL"},
    # VIS
    "2": {"Distributor_Code": 2, "Region": "VIS"},
    "3": {"Distributor_Code": 2, "Region": "VIS"},
    "11": {"Distributor_Code": 2, "Region": "VIS"},
    "12": {"Distributor_Code": 2, "Region": "VIS"},
    "13": {"Distributor_Code": 2, "Region": "VIS"},
    "14": {"Distributor_Code": 2, "Region": "VIS"},
    "4304": {"Distributor_Code": 10, "Region": "VIS"},
    "4319": {"Distributor_Code": 10, "Region": "VIS"},
    # MIN
    "411": {"Distributor_Code": 9, "Region": "MIN"},
    "431": {"Distributor_Code": 9, "Region": "MIN"},
    "450": {"Distributor_Code": 9, "Region": "MIN"},
    "485": {"Distributor_Code": 9, "Region": "MIN"},
    "511": {"Distributor_Code": 9, "Region": "MIN"},
    "537": {"Distributor_Code": 9, "Region": "MIN"},
}

# -----------------------------
# Hard-coded SubChannel -> Channel mapping
# -----------------------------
SUBCHANNEL_TO_CHANNEL = {
    # HFS Channel (3)
    "52": "3",   # SS – Puregold
    "53": "3",   # SS – SM
    "14": "3",   # SS – Robinsons
    "7":  "3",   # SS – Others
    "12": "3",   # WS – Puregold
    "66": "3",   # WS – SM
    "9":  "3",   # WS – Others

    # GT Channel (2)
    "11": "2",   # GT – GT
    "2":  "2",   # GT – Wholesaler
    "17": "2",   # GT – Sari-Sari
    "85": "2",   # GT – Upcountry
    "50": "2",   # GT – Others
    "51": "2",   # GT – E-commerce
    "84": "2",   # GT – Discounter
    "48": "2",   # GT – Hardware
    "6": "2",   # GT – Auto Parts
    "86": "2",   # GT – Others
    "8": "2",   # GT – Others
    "70": "2",   # GT – Others
    "47": "2",   # GT – Others
    "49": "2",   # GT – Others
    "3": "2",   # GT – Others

    # Drug Channel (5)
    "32": "5",   # Drug – Drug
    "44": "5",   # Drug – Drug
    "20": "5",   # Drug – Drug
    "72": "5",   # Drug – Drug
    "1": "5",   # Drug – Drug
    "15": "5",   # Drug – Drug
    "75": "5",   # Drug – Drug
    "74": "5",   # Drug – Drug
    "73": "5",   # Drug – Drug
    "18": "5",   # Drug – Drug
    "4": "5",   # Drug – Drug
    "5": "5",   # Drug – Drug
    "28": "5",   # Drug – Drug
    "37": "5",   # Drug – Drug
    "45": "5",   # Drug – Drug
    "13": "5",   # Drug – Drug
    "47": "5",   # Drug – Drug
    "67": "5",   # Drug – Drug



    # # FS Channel (4)
    # "24": "4",   # FS – Supermarket
    # "26": "4",   # FS – Groceries
    # "29": "4",   # FS – Coop
    # "28": "4",   # FS – Market Seller
    # "25": "4",   # FS – Convenience
    # "27": "4",   # FS – Others

    # # CVS Channel (1)
    # "51": "1",   # CVS – CVS


}

# -----------------------------
# Utility: find the input workbook
# -----------------------------
def find_input_file():
    for name in INPUT_FILENAMES:
        if os.path.exists(name):
            return name
    for f in os.listdir("."):
        if f.lower().startswith("schemerequest") and f.lower().endswith((".xlsx", ".xls")):
            return f
    raise FileNotFoundError("SchemeRequest Excel file not found in current folder.")

# -----------------------------
# Helpers
# -----------------------------
def numeric_like_headers(df):
    headers = []
    for h in df.columns:
        hs = str(h).strip()
        if hs.lower() in ("schemecode", "scheme code", "scheme", "scheme_code"):
            continue
        headers.append(hs)
    return headers

# -----------------------------
# Main conversion logic
# -----------------------------
def main():
    input_file = find_input_file()
    print(f"[info] Using input file: {input_file}")

    xl = pd.read_excel(input_file, sheet_name=None, dtype=str)
    sheets = {k.strip(): v for k, v in xl.items()}

    # find slab sheet
    slab_sheet_name = None
    for name in sheets:
        if name.lower().startswith("slab") or "lotsell" in name.lower():
            slab_sheet_name = name
            break
    if slab_sheet_name is None:
        raise ValueError("Could not find 'Slab-Based Lotsell' sheet.")

    df_slabs = sheets[slab_sheet_name].fillna("")
    df_slabs.columns = [c.strip() for c in df_slabs.columns]

    mapping_by_branch = mapping_by_region = mapping_by_subchannel = None
    for name in sheets:
        nlow = name.lower()
        if "mapping" in nlow and "branch" in nlow:
            mapping_by_branch = sheets[name].fillna("")
            mapping_by_branch.columns = [str(c).strip() for c in mapping_by_branch.columns]
        elif "mapping" in nlow and "region" in nlow:
            mapping_by_region = sheets[name].fillna("")
            mapping_by_region.columns = [str(c).strip() for c in mapping_by_region.columns]
        elif "mapping" in nlow and "subchannel" in nlow:
            mapping_by_subchannel = sheets[name].fillna("")
            mapping_by_subchannel.columns = [str(c).strip() for c in mapping_by_subchannel.columns]

    out_rows = []

    for _, row in df_slabs.iterrows():
        scheme_code = str(row.get("Scheme Code") or row.get("SchemeCode") or "").strip()
        scheme_mapping = str(row.get("Scheme Mapping") or row.get("SchemeMapping") or "").strip()
        if not scheme_code:
            continue

        if scheme_mapping.lower() == "by-branch-subchannel":
            # branches
            branch_codes = []
            if mapping_by_branch is not None:
                sc_col = next((c for c in ["SchemeCode", "Scheme Code"] if c in mapping_by_branch.columns), mapping_by_branch.columns[0])
                matched = mapping_by_branch[mapping_by_branch[sc_col].astype(str).str.strip() == scheme_code]
                if not matched.empty:
                    for h in numeric_like_headers(mapping_by_branch):
                        val = str(matched.iloc[0].get(h, "")).strip()
                        if val in ("1", "True", "true", "1.0"):
                            branch_codes.append(str(h).strip())

            # subchannels
            subchannel_codes = []
            if mapping_by_subchannel is not None:
                sc_col = next((c for c in ["SchemeCode", "Scheme Code"] if c in mapping_by_subchannel.columns), mapping_by_subchannel.columns[0])
                matched = mapping_by_subchannel[mapping_by_subchannel[sc_col].astype(str).str.strip() == scheme_code]
                if not matched.empty:
                    for h in numeric_like_headers(mapping_by_subchannel):
                        val = str(matched.iloc[0].get(h, "")).strip()
                        if val in ("1", "True", "true", "1.0"):
                            subchannel_codes.append(str(h).strip())

            for subch in (subchannel_codes or [""]):
                channel_code = SUBCHANNEL_TO_CHANNEL.get(subch, "")
                for b in (branch_codes or [""]):
                    info = BRANCH_TO_DISTRIBUTOR.get(b)
                    distributor_code = info["Distributor_Code"] if info else ""
                    out_rows.append({
                        "Distributor_Code": distributor_code,
                        "Branch_code": b,
                        "Channel_Code": channel_code,
                        "SubChannel_Code": subch,
                        "Scheme_Code": scheme_code,
                        "StoreTier": "",
                        "StoreCode": ""
                    })

        elif scheme_mapping.lower() == "by-region-subchannel":
            flagged_regions = []
            if mapping_by_region is not None:
                sc_col = next((c for c in ["SchemeCode", "Scheme Code"] if c in mapping_by_region.columns), mapping_by_region.columns[0])
                matched = mapping_by_region[mapping_by_region[sc_col].astype(str).str.strip() == scheme_code]
                if not matched.empty:
                    for h in numeric_like_headers(mapping_by_region):
                        val = str(matched.iloc[0].get(h, "")).strip()
                        if val in ("1", "True", "true", "1.0"):
                            flagged_regions.append(str(h).strip())

            subchannel_codes = []
            if mapping_by_subchannel is not None:
                sc_col = next((c for c in ["SchemeCode", "Scheme Code"] if c in mapping_by_subchannel.columns), mapping_by_subchannel.columns[0])
                matched = mapping_by_subchannel[mapping_by_subchannel[sc_col].astype(str).str.strip() == scheme_code]
                if not matched.empty:
                    for h in numeric_like_headers(mapping_by_subchannel):
                        val = str(matched.iloc[0].get(h, "")).strip()
                        if val in ("1", "True", "true", "1.0"):
                            subchannel_codes.append(str(h).strip())

            branch_codes = [b for b, info in BRANCH_TO_DISTRIBUTOR.items()
                            if info.get("Region", "").upper() in [r.upper() for r in flagged_regions]]

            for subch in (subchannel_codes or [""]):
                channel_code = SUBCHANNEL_TO_CHANNEL.get(subch, "")
                for b in (branch_codes or [""]):
                    info = BRANCH_TO_DISTRIBUTOR.get(b)
                    distributor_code = info["Distributor_Code"] if info else ""
                    out_rows.append({
                        "Distributor_Code": distributor_code,
                        "Branch_code": b,
                        "Channel_Code": channel_code,
                        "SubChannel_Code": subch,
                        "Scheme_Code": scheme_code,
                        "StoreTier": "",
                        "StoreCode": ""
                    })

        else:
            print(f"[warn] Unsupported SchemeMapping '{scheme_mapping}' for {scheme_code}")

    if not out_rows:
        print("[warn] No output rows generated.")
    else:
        out_df = pd.DataFrame(out_rows, columns=[
            "Distributor_Code", "Branch_code", "Channel_Code", "SubChannel_Code", "Scheme_Code", "StoreTier", "StoreCode"
        ])
        out_df.to_excel(OUTPUT_FILENAME, index=False)
        print(f"[done] Wrote {len(out_df)} rows to {OUTPUT_FILENAME}")

if __name__ == "__main__":
    main()
