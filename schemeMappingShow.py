"""
Issue: Channel Code is empty but if ever I'll show this to Ervy

scheme_request_to_master.py

Reads SchemeRequest Excel file from current folder (named either SchemeRequest.xlsx or SchemeRequest.xls).
Creates SchemeMaster.xlsx (SchemeMapping output) using Logic 1 and Logic 2 described by the user.

Requirements:
    pip install pandas openpyxl

Optional:
    Place a CSV named 'subchannel_channel_map.csv' in the same folder with columns:
      SubChannel_Code,SubChannel_Name,Channel_Code,Channel_Name
    (This will be used to map SubChannel_Code -> Channel_Code)

Usage:
    python scheme_request_to_master.py
"""

import os
import sys
import pandas as pd

INPUT_FILENAMES = ["SchemeRequestSM.xlsx", "SchemeRequestSM.xls", "SchemeRequestSM.xlsx"]
OUTPUT_FILENAME = "SchemeMaster.xlsx"
SUBCHANNEL_CSV = "subchannel_channel_map.csv"

# -----------------------------
# Hard-coded distributor-branch map and region for every branch code (from your spec)
# Format: branch_code (as int or string) -> { "Distributor_Code": int, "Region": "GMA"/"NL"/... }
# (populated from the table you provided)
# -----------------------------
BRANCH_TO_DISTRIBUTOR = {
    # GMA
    "1015": {"Distributor_Code": 4, "Region": "GMA"},
    "1042": {"Distributor_Code": 4, "Region": "GMA"},
    "3321": {"Distributor_Code": 4, "Region": "GMA"},
    "4534": {"Distributor_Code": 4, "Region": "GMA"},
    "21": {"Distributor_Code": 3, "Region": "GMA"},
    "36": {"Distributor_Code": 3, "Region": "GMA"},
    "57": {"Distributor_Code": 3, "Region": "SL"},  # note in your table RGPI-Quezon had region SL
    # SL (continued)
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

    # Add any other branch codes you may have missed (if new ones appear in workbook).
}

# -----------------------------
# Helper: Load SubChannel -> Channel mapping from CSV if present
# CSV columns expected: SubChannel_Code,SubChannel_Name,Channel_Code,Channel_Name
# We'll populate a dict subchannel_code -> channel_code
# -----------------------------
def load_subchannel_map(csv_path=SUBCHANNEL_CSV):
    if not os.path.exists(csv_path):
        print(f"[info] {csv_path} not found. Channel_Code will be left blank. "
              "Create that CSV to populate Channel_Code automatically.")
        return {}
    df = pd.read_csv(csv_path, dtype=str).fillna("")
    map_dict = {}
    for _, r in df.iterrows():
        key = str(r["SubChannel_Code"]).strip()
        channel_code = str(r.get("Channel_Code", "")).strip()
        map_dict[key] = channel_code
    print(f"[info] Loaded {len(map_dict)} subchannel->channel mappings from {csv_path}")
    return map_dict

# -----------------------------
# Utility: load the input workbook
# -----------------------------
def find_input_file():
    for name in INPUT_FILENAMES:
        if os.path.exists(name):
            return name
    # fallback: try any file that starts with 'SchemeRequest'
    for f in os.listdir("."):
        if f.lower().startswith("schemerequest") and f.lower().endswith((".xlsx", ".xls")):
            return f
    raise FileNotFoundError("SchemeRequest Excel file not found in current folder. "
                            "Place SchemeRequest.xlsx in the same folder as this script.")

# -----------------------------
# Main conversion logic
# -----------------------------
def main():
    input_file = find_input_file()
    print(f"[info] Using input file: {input_file}")

    # Read workbook (all sheets)
    xl = pd.read_excel(input_file, sheet_name=None, dtype=str)  # read all sheets as str
    # Standard sheet names expected:
    # "Slab-Based Lotsell", "Mapping (By-Branch)", "Mapping (By-Region)", "Mapping (By-SubChannel)"
    # We will try to be forgiving about slight naming differences.
    sheets = {k.strip(): v for k, v in xl.items()}

    # find the main slabs sheet
    slab_sheet_name = None
    for name in sheets:
        if name.lower().startswith("slab") or "lotsell" in name.lower():
            slab_sheet_name = name
            break
    if slab_sheet_name is None:
        raise ValueError("Could not find 'Slab-Based Lotsell' sheet. Found sheets: " + ", ".join(sheets.keys()))

    df_slabs = sheets[slab_sheet_name].fillna("")
    # normalize column names (strip)
    df_slabs.columns = [c.strip() for c in df_slabs.columns]

    # load mapping sheets (if present)
    mapping_by_branch = None
    mapping_by_region = None
    mapping_by_subchannel = None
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

    if mapping_by_branch is None:
        print("[warn] 'Mapping (By-Branch)' sheet not found. By-Branch-SubChannel logic will fail.")
    if mapping_by_region is None:
        print("[warn] 'Mapping (By-Region)' sheet not found. By-Region-SubChannel logic will fail.")
    if mapping_by_subchannel is None:
        print("[warn] 'Mapping (By-SubChannel)' sheet not found. SubChannel mapping will fail.")

    # load optional subchannel->channel mapping CSV
    subchannel_to_channel = load_subchannel_map(SUBCHANNEL_CSV)

    # result rows
    out_rows = []

    # helper to get numeric-like column headers (branch codes, subchannel codes)
    def numeric_like_headers(df):
        # return list of headers that look like numeric codes (all digits) OR not equal to 'SchemeCode'/'Scheme Code' etc
        headers = []
        for h in df.columns:
            hs = str(h).strip()
            # skip obvious label columns
            if hs.lower() in ("schemecode", "scheme code", "scheme", "scheme_code", "scheme"):
                continue
            # treat everything except label text columns as potential code header
            headers.append(hs)
        return headers

    # iterate rows of slab sheet
    for idx, row in df_slabs.iterrows():
        scheme_code = str(row.get("Scheme Code") or row.get("SchemeCode") or row.get("Scheme") or "").strip()
        scheme_mapping = str(row.get("Scheme Mapping") or row.get("SchemeMapping") or "").strip()
        if scheme_code == "":
            # skip empty scheme code rows
            continue

        # two main branches: By-Branch-SubChannel and By-Region-SubChannel
        if scheme_mapping.lower() == "by-branch-subchannel":
            # gather branch codes from mapping_by_branch sheet
            branch_codes = []
            if mapping_by_branch is not None:
                # try to find row where scheme code matches
                # normalize column names: look for SchemeCode or Scheme Code
                sc_col = None
                for possible in ["SchemeCode", "Scheme Code", "scheme code", "SchemeCode "]:
                    if possible in mapping_by_branch.columns:
                        sc_col = possible
                        break
                if sc_col is None:
                    # fallback: first column is scheme code
                    sc_col = mapping_by_branch.columns[0]
                # find matching row(s)
                matched = mapping_by_branch[mapping_by_branch[sc_col].astype(str).str.strip() == scheme_code]
                if matched.shape[0] == 0:
                    print(f"[warn] SchemeCode {scheme_code} not found in Mapping (By-Branch) sheet.")
                else:
                    # get headers that are branch codes
                    candidate_headers = numeric_like_headers(mapping_by_branch)
                    # find columns where value == '1' (for the matched row)
                    for h in candidate_headers:
                        try:
                            val = str(matched.iloc[0].get(h, "")).strip()
                        except Exception:
                            val = ""
                        if val in ("1", "True", "TRUE", "true", "1.0"):
                            branch_codes.append(str(h).strip())
            else:
                print(f"[warn] Skipping By-Branch logic for Scheme {scheme_code} because mapping_by_branch is missing.")

            # gather subchannel codes
            subchannel_codes = []
            if mapping_by_subchannel is not None:
                # find scheme row
                sc_col = None
                for possible in ["SchemeCode", "Scheme Code", "scheme code"]:
                    if possible in mapping_by_subchannel.columns:
                        sc_col = possible
                        break
                if sc_col is None:
                    sc_col = mapping_by_subchannel.columns[0]
                matched = mapping_by_subchannel[mapping_by_subchannel[sc_col].astype(str).str.strip() == scheme_code]
                if matched.shape[0] == 0:
                    print(f"[warn] SchemeCode {scheme_code} not found in Mapping (By-SubChannel) sheet.")
                else:
                    candidate_headers = numeric_like_headers(mapping_by_subchannel)
                    for h in candidate_headers:
                        try:
                            val = str(matched.iloc[0].get(h, "")).strip()
                        except Exception:
                            val = ""
                        if val in ("1", "True", "TRUE", "true", "1.0"):
                            subchannel_codes.append(str(h).strip())
            else:
                print(f"[warn] Skipping SubChannel logic for Scheme {scheme_code} because mapping_by_subchannel is missing.")

            # Build cross product: iterate subchannels first (per your note), then branches repeat for each subchannel
            for subch in (subchannel_codes or [""]):
                channel_code = subchannel_to_channel.get(subch, "")
                for b in (branch_codes or [""]):
                    distributor_code = ""
                    if b != "":
                        info = BRANCH_TO_DISTRIBUTOR.get(str(b).strip())
                        if info:
                            distributor_code = info["Distributor_Code"]
                        else:
                            # try numeric keys
                            info = BRANCH_TO_DISTRIBUTOR.get(str(int(b)) if str(b).isdigit() else b)
                            if info:
                                distributor_code = info["Distributor_Code"]
                            else:
                                distributor_code = ""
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
            # find flagged regions on mapping_by_region sheet
            flagged_regions = []
            if mapping_by_region is not None:
                sc_col = None
                # find scheme code column
                for possible in ["SchemeCode", "Scheme Code", "scheme code"]:
                    if possible in mapping_by_region.columns:
                        sc_col = possible
                        break
                if sc_col is None:
                    sc_col = mapping_by_region.columns[0]
                matched = mapping_by_region[mapping_by_region[sc_col].astype(str).str.strip() == scheme_code]
                if matched.shape[0] == 0:
                    print(f"[warn] SchemeCode {scheme_code} not found in Mapping (By-Region) sheet.")
                else:
                    # region columns expected like GMA,NL,SL,VIS,MIN
                    candidate_headers = numeric_like_headers(mapping_by_region)
                    # We'll restrict to known region set, otherwise treat any header as region if flagged
                    for h in candidate_headers:
                        try:
                            val = str(matched.iloc[0].get(h, "")).strip()
                        except Exception:
                            val = ""
                        if val in ("1", "True", "TRUE", "true", "1.0"):
                            flagged_regions.append(str(h).strip())
            else:
                print(f"[warn] Mapping (By-Region) sheet missing; can't apply By-Region-SubChannel for {scheme_code}.")

            # gather subchannel codes same as above
            subchannel_codes = []
            if mapping_by_subchannel is not None:
                sc_col = None
                for possible in ["SchemeCode", "Scheme Code", "scheme code"]:
                    if possible in mapping_by_subchannel.columns:
                        sc_col = possible
                        break
                if sc_col is None:
                    sc_col = mapping_by_subchannel.columns[0]
                matched = mapping_by_subchannel[mapping_by_subchannel[sc_col].astype(str).str.strip() == scheme_code]
                if matched.shape[0] == 0:
                    print(f"[warn] SchemeCode {scheme_code} not found in Mapping (By-SubChannel) sheet.")
                else:
                    candidate_headers = numeric_like_headers(mapping_by_subchannel)
                    for h in candidate_headers:
                        try:
                            val = str(matched.iloc[0].get(h, "")).strip()
                        except Exception:
                            val = ""
                        if val in ("1", "True", "TRUE", "true", "1.0"):
                            subchannel_codes.append(str(h).strip())

            # for each flagged region, get branches that belong to that region (from BRANCH_TO_DISTRIBUTOR)
            branch_codes = []
            for region in flagged_regions:
                for bcode, info in BRANCH_TO_DISTRIBUTOR.items():
                    if str(info.get("Region", "")).strip().upper() == str(region).strip().upper():
                        branch_codes.append(str(bcode))

            # Build output: For each subchannel, repeat all branch/distributor pairs
            for subch in (subchannel_codes or [""]):
                channel_code = subchannel_to_channel.get(subch, "")
                for b in (branch_codes or [""]):
                    info = BRANCH_TO_DISTRIBUTOR.get(str(b))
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
            # Not implemented logic - simple warning
            print(f"[warn] SchemeMapping '{scheme_mapping}' for SchemeCode {scheme_code} not handled by this script (skip).")

    # write results to Excel
    if len(out_rows) == 0:
        print("[warn] No output rows were generated. Please check input sheets and mapping flags.")
    else:
        out_df = pd.DataFrame(out_rows, columns=[
            "Distributor_Code", "Branch_code", "Channel_Code", "SubChannel_Code", "Scheme_Code", "StoreTier", "StoreCode"
        ])
        # Save to Excel
        out_df.to_excel(OUTPUT_FILENAME, index=False)
        print(f"[done] Wrote {len(out_df)} rows to {OUTPUT_FILENAME}")

if __name__ == "__main__":
    main()
