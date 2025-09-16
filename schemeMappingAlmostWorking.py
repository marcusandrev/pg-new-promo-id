"""
build_scheme_master.py

Reads SchemeRequest.xlsx from the current directory and writes SchemeMaster.xlsx
with the SchemeMapping output according to Logic 1 and Logic 2 described by the user.

Requirements:
    pip install pandas openpyxl

Usage:
    python build_scheme_master.py
"""

import pandas as pd
from pathlib import Path

INPUT_FILE = Path("SchemeRequestSM.xlsx")
OUTPUT_FILE = Path("SchemeMaster.xlsx")

# Sheet names (assumed to exist in the input Excel)
SHEET_SLAB = "Slab-Based Lotsell"
SHEET_MAP_BRANCH = "Mapping (By-Branch)"
SHEET_MAP_SUBCHAN = "Mapping (By-SubChannel)"
SHEET_MAP_REGION = "Mapping (By-Region)"

# Output columns
OUTPUT_COLS = ["Distributor_Code", "Branch_code", "Channel_Code", "SubChannel_Code", "Scheme_Code", "StoreTier", "StoreCode"]


# -------------------------
# Hard-coded distributor <-> branch mapping (from user's table)
# -------------------------
# This maps Branch display-name -> dict with Distributor Code, Branch Code, Region.
# I translated the big table you provided into this dictionary.
# You can extend/fix names as needed.
DISTRIBUTOR_BRANCH_MAP = {
    "Baesa": {"Distributor_Code": 4, "Branch_code": 1015, "Region": "GMA"},
    "Malolos": {"Distributor_Code": 4, "Branch_code": 1042, "Region": "GMA"},
    "Cavite": {"Distributor_Code": 4, "Branch_code": 3321, "Region": "GMA"},
    "Palawan": {"Distributor_Code": 4, "Branch_code": 4534, "Region": "GMA"},
    "Pasig": {"Distributor_Code": 3, "Branch_code": 21, "Region": "GMA"},
    "South": {"Distributor_Code": 3, "Branch_code": 36, "Region": "GMA"},
    "Quezon": {"Distributor_Code": 3, "Branch_code": 57, "Region": "SL"},
    "Capri Pili": {"Distributor_Code": 3, "Branch_code": 81, "Region": "SL"},
    "Capri Masbate": {"Distributor_Code": 3, "Branch_code": 83, "Region": "SL"},
    "Capri Catanduanes": {"Distributor_Code": 3, "Branch_code": 85, "Region": "SL"},
    "PABAZA": {"Distributor_Code": 6, "Branch_code": 1416, "Region": "NL"},
    "NETA": {"Distributor_Code": 6, "Branch_code": 1427, "Region": "NL"},
    "Ilocos": {"Distributor_Code": 6, "Branch_code": 1438, "Region": "NL"},
    "Tuguegarao": {"Distributor_Code": 6, "Branch_code": 1449, "Region": "NL"},
    "Isabela": {"Distributor_Code": 6, "Branch_code": 1460, "Region": "NL"},
    "La Union": {"Distributor_Code": 6, "Branch_code": 1471, "Region": "NL"},
    "EBG": {"Distributor_Code": 6, "Branch_code": 2020, "Region": "NL"},
    "Bacolod": {"Distributor_Code": 2, "Branch_code": 2, "Region": "VIS"},
    "Cebu": {"Distributor_Code": 2, "Branch_code": 3, "Region": "VIS"},
    "Dumaguete": {"Distributor_Code": 2, "Branch_code": 11, "Region": "VIS"},
    "Bohol": {"Distributor_Code": 2, "Branch_code": 12, "Region": "VIS"},
    "Tacloban": {"Distributor_Code": 2, "Branch_code": 13, "Region": "VIS"},
    "Calbayog": {"Distributor_Code": 2, "Branch_code": 14, "Region": "VIS"},
    "Iloilo": {"Distributor_Code": 10, "Branch_code": 4304, "Region": "VIS"},
    "Kalibo": {"Distributor_Code": 10, "Branch_code": 4319, "Region": "VIS"},
    "Zamboanga": {"Distributor_Code": 9, "Branch_code": 411, "Region": "MIN"},
    "Ozamis": {"Distributor_Code": 9, "Branch_code": 431, "Region": "MIN"},
    "Koronadal": {"Distributor_Code": 9, "Branch_code": 450, "Region": "MIN"},
    "Davao": {"Distributor_Code": 9, "Branch_code": 485, "Region": "MIN"},
    "CDO": {"Distributor_Code": 9, "Branch_code": 511, "Region": "MIN"},
    "Butuan": {"Distributor_Code": 9, "Branch_code": 537, "Region": "MIN"},
    # Add more if you have other branch names
}

# -------------------------
# SubChannel mapping: CHANNEL_CODE -> SUBCHANNEL_CODE(s)
# -------------------------
# The user's mapping between Channel Code numbers (like 52,53,14,7...) and Channel/SubChannel is complicated.
# For now, the script will:
#   - use the numeric column headers from Mapping (By-SubChannel) sheet as Channel_Code values
#   - create SubChannel_Code the same as the numeric header (unless you provide a custom mapping)
#
# If you want to produce a different SubChannel_Code mapping (for example, SubChannel_Code values from the big
# table the user included), add entries to the SUBCHANNEL_CODE_MAP dict:
#
# Example:
# SUBCHANNEL_CODE_MAP = {52: 3, 53: 3, 14: 3, 7: 3, ...}
#
# For now: leave empty -> the script will set SubChannel_Code == Channel_Code.
SUBCHANNEL_CODE_MAP = {
    # e.g. 52: 3, 53:3, 14:3, 7:3, ...
    # Fill in as needed
}


# Helper functions
def read_mapping_sheet(sheet_df):
    """
    Accepts a pandas DataFrame representing a mapping sheet and returns:
      - list of numeric headers (these are the codes the user used in the 3rd-row/2nd-row)
      - dataframe with boolean/int values (1/0) indexed by row (scheme codes).
    """
    # We expect the sheet to have scheme code column somewhere; common patterns:
    # - One column named 'SchemeCode' or 'Scheme Code'
    # - Headers might include higher-level names; we will try to find 'Scheme' substring.
    df = sheet_df.copy()
    # Clean column names
    df.columns = [str(c).strip() for c in df.columns]

    # Attempt to find the scheme code column
    scheme_col_candidates = [c for c in df.columns if "scheme" in c.lower()]
    if not scheme_col_candidates:
        # fallback: assume first column is scheme
        scheme_col = df.columns[0]
    else:
        scheme_col = scheme_col_candidates[0]

    df = df.set_index(scheme_col)
    # Convert everything else to numeric ints (coerce)
    try:
        df = df.apply(pd.to_numeric, errors="coerce").fillna(0).astype(int)
    except Exception:
        # If conversion fails, try column-wise
        for c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
    return df


def gather_codes_from_map(map_df, scheme_code):
    """
    Given a mapping dataframe (index=SchemeCode) where columns are numeric headers,
    return list of column codes where the value for scheme_code == 1
    """
    if scheme_code not in map_df.index:
        return []
    row = map_df.loc[scheme_code]
    # columns where value==1
    cols = [int(c) if str(c).isdigit() else c for c, v in row.items() if int(v) == 1]
    return cols


# Main processing
def build_scheme_master():
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"{INPUT_FILE} not found in the current folder.")

    # read sheets
    xls = pd.read_excel(INPUT_FILE, sheet_name=None, engine="openpyxl")

    # Ensure necessary sheets exist
    for s in [SHEET_SLAB, SHEET_MAP_BRANCH, SHEET_MAP_SUBCHAN, SHEET_MAP_REGION]:
        if s not in xls:
            print(f"Warning: sheet '{s}' not found in {INPUT_FILE}. Found sheets: {list(xls.keys())}")
            # We proceed but the logic will skip if mapping sheets missing.

    slab_df = xls.get(SHEET_SLAB)
    map_branch_df = xls.get(SHEET_MAP_BRANCH)
    map_subchan_df = xls.get(SHEET_MAP_SUBCHAN)
    map_region_df = xls.get(SHEET_MAP_REGION)

    # Normalize slab dataframe column names
    slab_df.columns = [str(c).strip() for c in slab_df.columns]

    # Required column in Slab-Based Lotsell: "Scheme Mapping" and "Scheme Code"
    scheme_mapping_col = None
    scheme_code_col = None
    for c in slab_df.columns:
        low = c.lower()
        if "scheme mapping" in low.replace(" ", "") or low == "schememapping" or "scheme mapping" in low:
            scheme_mapping_col = c
        if "scheme code" in low or "schemecode" in low:
            scheme_code_col = c

    # Heuristics if not found
    if scheme_mapping_col is None:
        # try exact match
        if "Scheme Mapping" in slab_df.columns:
            scheme_mapping_col = "Scheme Mapping"
        else:
            raise KeyError("Could not find 'Scheme Mapping' column in Slab-Based Lotsell sheet.")
    if scheme_code_col is None:
        # try common alternatives
        candidates = [c for c in slab_df.columns if "scheme" in c.lower() and "code" in c.lower()]
        if candidates:
            scheme_code_col = candidates[0]
        else:
            # fallback: if there's a column named 'Scheme Code' exactly
            if "Scheme Code" in slab_df.columns:
                scheme_code_col = "Scheme Code"
            else:
                raise KeyError("Could not find 'Scheme Code' column in Slab-Based Lotsell sheet.")

    # Parse mapping sheets into numeric-coded dataframes
    branch_map_parsed = None
    subchan_map_parsed = None
    region_map_parsed = None

    if map_branch_df is not None:
        branch_map_parsed = read_mapping_sheet(map_branch_df)
    if map_subchan_df is not None:
        subchan_map_parsed = read_mapping_sheet(map_subchan_df)
    if map_region_df is not None:
        region_map_parsed = read_mapping_sheet(map_region_df)

    # We'll accumulate rows for the output
    out_rows = []

    # Iterate each row in Slab-Based Lotsell
    for idx, row in slab_df.iterrows():
        scheme_code = row.get(scheme_code_col)
        scheme_mapping_value = row.get(scheme_mapping_col)

        if pd.isna(scheme_code):
            continue
        scheme_code = str(scheme_code).strip()
        scheme_mapping_value = str(scheme_mapping_value).strip() if not pd.isna(scheme_mapping_value) else ""

        # Logic 1: By-Branch-SubChannel
        if scheme_mapping_value.lower() == "by-branch-subchannel":
            # get branch codes where mapping==1
            branch_codes = []
            if branch_map_parsed is not None:
                branch_codes = gather_codes_from_map(branch_map_parsed, scheme_code)
            else:
                print(f"Mapping (By-Branch) sheet missing; skipping row {idx}")
                continue

            # get channel (subchannel) codes where mapping==1
            channel_codes = []
            if subchan_map_parsed is not None:
                channel_codes = gather_codes_from_map(subchan_map_parsed, scheme_code)
            else:
                print(f"Mapping (By-SubChannel) sheet missing; skipping row {idx}")
                continue

            # For each channel_code (sub-channel) produce rows: for each branch_code attach Distributor info
            for ch in channel_codes:
                # SubChannel_Code: either mapped via SUBCHANNEL_CODE_MAP or default to `ch`
                sch_subchan_code = SUBCHANNEL_CODE_MAP.get(int(ch), int(ch)) if isinstance(ch, (int, float, str)) and str(ch).isdigit() else ch
                # Channel_Code is ch
                for br in branch_codes:
                    # br might be numeric or a branch name depending on mapping sheet layout; if numeric assume branch_code directly
                    # BUT our Distributor mapping expects branch name -> lookup. We'll attempt two strategies:
                    # 1) If branch_map_parsed had column names that are numeric (like 1015) then branch_codes will be numeric branch codes -> find distributor by branch_code.
                    # 2) If branch_map_parsed used textual branch names as columns, branch_codes are those names -> lookup directly in DISTRIBUTOR_BRANCH_MAP.
                    distributor_code = None
                    branch_code_out = None

                    # Strategy: try to interpret br as numeric branch_code first
                    try:
                        br_int = int(br)
                        # find in DISTRIBUTOR_BRANCH_MAP values where branch_code == br_int
                        matched = None
                        for bname, info in DISTRIBUTOR_BRANCH_MAP.items():
                            if info.get("Branch_code") == br_int:
                                matched = (bname, info)
                                break
                        if matched:
                            branch_code_out = matched[1]["Branch_code"]
                            distributor_code = matched[1]["Distributor_Code"]
                        else:
                            # if not found, just use the numeric code for Branch_code and leave Distributor_Code blank (or 0)
                            branch_code_out = br_int
                            distributor_code = None
                    except Exception:
                        # br is likely a branch name
                        br_name = str(br)
                        info = DISTRIBUTOR_BRANCH_MAP.get(br_name)
                        if info:
                            distributor_code = info["Distributor_Code"]
                            branch_code_out = info["Branch_code"]
                        else:
                            # fallback: use branch name as-is in Branch_code (not numeric)
                            branch_code_out = br_name
                            distributor_code = None

                    out_rows.append({
                        "Distributor_Code": distributor_code,
                        "Branch_code": branch_code_out,
                        "Channel_Code": ch,
                        "SubChannel_Code": sch_subchan_code,
                        "Scheme_Code": scheme_code,
                        "StoreTier": "",  # blank as requested
                        "StoreCode": ""   # blank as requested
                    })

        # Logic 2: By-Region-SubChannel
        elif scheme_mapping_value.lower() == "by-region-subchannel":
            # get regions selected in mapping_by_region for the scheme
            regions_selected = []
            if region_map_parsed is not None:
                regions_selected = gather_codes_from_map(region_map_parsed, scheme_code)
                # NOTE: region_map_parsed columns are likely strings like 'GMA','NL','SL' or numeric. The user's sheet likely
                # has GMA/NL/etc as columns with 1/0 and 'SchemeCode' as index. Our gather_codes_from_map will return the matching column names.
            else:
                print(f"Mapping (By-Region) sheet missing; skipping row {idx}")
                continue

            # get channel/subchannel codes as in Logic 1
            channel_codes = []
            if subchan_map_parsed is not None:
                channel_codes = gather_codes_from_map(subchan_map_parsed, scheme_code)
            else:
                print(f"Mapping (By-SubChannel) sheet missing; skipping row {idx}")
                continue

            # For each region selected, get all branches in that region using DISTRIBUTOR_BRANCH_MAP
            region_branches = []
            for r in regions_selected:
                # columns in the region sheet might be strings like 'GMA' or lowercase - handle flexibly
                r_str = str(r).strip()
                # find all branches with Region == r_str (case-insensitive)
                matched_branches = [ (bname, info) for bname, info in DISTRIBUTOR_BRANCH_MAP.items() if str(info.get("Region","")).lower() == r_str.lower() ]
                # Append their info
                for bname, info in matched_branches:
                    region_branches.append(info)

            # Now create rows: iteration order described as "Sub-Channel then Branch"
            for ch in channel_codes:
                sch_subchan_code = SUBCHANNEL_CODE_MAP.get(int(ch), int(ch)) if isinstance(ch, (int, float, str)) and str(ch).isdigit() else ch
                for info in region_branches:
                    out_rows.append({
                        "Distributor_Code": info.get("Distributor_Code"),
                        "Branch_code": info.get("Branch_code"),
                        "Channel_Code": ch,
                        "SubChannel_Code": sch_subchan_code,
                        "Scheme_Code": scheme_code,
                        "StoreTier": "",
                        "StoreCode": ""
                    })

        else:
            # If mapping value is none of the above, skip or log
            print(f"Row {idx}: Scheme Mapping '{scheme_mapping_value}' not handled (Scheme Code {scheme_code}). Skipped.")

    # Build DataFrame and write to Excel
    if not out_rows:
        print("No mapping rows were produced. Check input sheets and mapping values.")
        # Still create empty sheet with headers
        out_df = pd.DataFrame(columns=OUTPUT_COLS)
    else:
        out_df = pd.DataFrame(out_rows, columns=OUTPUT_COLS)

    # Optionally: convert Distributor_Code and Branch_code to numeric where possible
    for col in ["Distributor_Code", "Branch_code", "Channel_Code", "SubChannel_Code"]:
        try:
            out_df[col] = pd.to_numeric(out_df[col], errors="ignore")
        except Exception:
            pass

    # Write to Excel
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        out_df.to_excel(writer, sheet_name="SchemeMapping", index=False)

    print(f"Wrote {len(out_df)} rows to {OUTPUT_FILE}")


if __name__ == "__main__":
    build_scheme_master()
