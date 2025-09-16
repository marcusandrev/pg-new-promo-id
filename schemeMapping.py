"""
scheme_request_to_master.py

Reads SchemeRequest Excel file from current folder (named either SchemeRequest.xlsx or SchemeRequest.xls).
Creates SchemeMaster.xlsx (SchemeMapping output) using Logic 1 (By-Branch-SubChannel),
Logic 2 (By-Region-SubChannel), and Logic 3 (By-Store).

Requirements:
    pip install pandas openpyxl

Usage:
    python scheme_request_to_master.py
"""

import os
import pandas as pd

INPUT_FILENAMES = ["SchemeRequestSM.xlsx", "SchemeRequestSM.xls", "SchemeRequest.xlsx"]
OUTPUT_FILENAME = "SchemeMaster.xlsx"

# -----------------------------
# Hard-coded distributor-branch mapping
# -----------------------------
DISTRIBUTOR_BRANCH_MAP = {
    # GMA
    "JRR-Baesa": {"Distributor_Code": 4, "Branch_Code": "1015", "Region": "GMA"},
    "JRR-Malolos": {"Distributor_Code": 4, "Branch_Code": "1042", "Region": "GMA"},
    "JRR-Cavite": {"Distributor_Code": 4, "Branch_Code": "3321", "Region": "GMA"},
    "JRR-Palawan": {"Distributor_Code": 4, "Branch_Code": "4534", "Region": "GMA"},
    "RGPI-Pasig": {"Distributor_Code": 3, "Branch_Code": "21", "Region": "GMA"},
    "RGPI-South": {"Distributor_Code": 3, "Branch_Code": "36", "Region": "GMA"},
    "RGPI-Quezon": {"Distributor_Code": 3, "Branch_Code": "57", "Region": "SL"},
    "RGPI-Capri Pili": {"Distributor_Code": 3, "Branch_Code": "81", "Region": "SL"},
    "RGPI-Capri Masbate": {"Distributor_Code": 3, "Branch_Code": "83", "Region": "SL"},
    "RGPI-Capri Catanduanes": {"Distributor_Code": 3, "Branch_Code": "85", "Region": "SL"},
    # NL
    "VCSI-PABAZA": {"Distributor_Code": 6, "Branch_Code": "1416", "Region": "NL"},
    "VCSI-NETA": {"Distributor_Code": 6, "Branch_Code": "1427", "Region": "NL"},
    "VCSI-Ilocos": {"Distributor_Code": 6, "Branch_Code": "1438", "Region": "NL"},
    "VCSI-Tuguegarao": {"Distributor_Code": 6, "Branch_Code": "1449", "Region": "NL"},
    "VCSI-Isabela": {"Distributor_Code": 6, "Branch_Code": "1460", "Region": "NL"},
    "VCSI-La Union": {"Distributor_Code": 6, "Branch_Code": "1471", "Region": "NL"},
    "VCSI-EBG": {"Distributor_Code": 6, "Branch_Code": "2020", "Region": "NL"},
    # VIS
    "M1 (MDI)-Bacolod": {"Distributor_Code": 2, "Branch_Code": "2", "Region": "VIS"},
    "M1 (MDI)-Cebu": {"Distributor_Code": 2, "Branch_Code": "3", "Region": "VIS"},
    "M1 (MDI)-Dumaguete": {"Distributor_Code": 2, "Branch_Code": "11", "Region": "VIS"},
    "M1 (MDI)-Bohol": {"Distributor_Code": 2, "Branch_Code": "12", "Region": "VIS"},
    "M1 (MDI)-Tacloban": {"Distributor_Code": 2, "Branch_Code": "13", "Region": "VIS"},
    "M1 (MDI)-Calbayog": {"Distributor_Code": 2, "Branch_Code": "14", "Region": "VIS"},
    "M1 (MSPDI)-Iloilo": {"Distributor_Code": 10, "Branch_Code": "4304", "Region": "VIS"},
    "M1 (MSPDI)-Kalibo": {"Distributor_Code": 10, "Branch_Code": "4319", "Region": "VIS"},
    # MIN
    "BSPI-Zamboanga": {"Distributor_Code": 9, "Branch_Code": "411", "Region": "MIN"},
    "BSPI-Ozamis": {"Distributor_Code": 9, "Branch_Code": "431", "Region": "MIN"},
    "BSPI-Koronadal": {"Distributor_Code": 9, "Branch_Code": "450", "Region": "MIN"},
    "BSPI-Davao": {"Distributor_Code": 9, "Branch_Code": "485", "Region": "MIN"},
    "BSPI-CDO": {"Distributor_Code": 9, "Branch_Code": "511", "Region": "MIN"},
    "BSPI-Butuan": {"Distributor_Code": 9, "Branch_Code": "537", "Region": "MIN"},
}

# -----------------------------
# Hard-coded SubChannel -> Channel mapping
# -----------------------------
SUBCHANNEL_TO_CHANNEL = {
    # HFS Channel (3)
    "52": "3", "53": "3", "14": "3", "7": "3", "12": "3", "66": "3", "9": "3",
    # GT Channel (2)
    "11": "2", "2": "2", "17": "2", "85": "2",
    # FS Channel (4)
    "24": "4", "26": "4", "29": "4", "28": "4", "25": "4", "27": "4",
    # CVS Channel (1)
    "51": "1",
    # Drug Channel (5)
    "41": "5",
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

    # detect sheets
    slab_sheet_name = next((n for n in sheets if "slab" in n.lower() or "lotsell" in n.lower()), None)
    if not slab_sheet_name:
        raise ValueError("Could not find 'Slab-Based Lotsell' sheet.")
    df_slabs = sheets[slab_sheet_name].fillna("")
    df_slabs.columns = [c.strip() for c in df_slabs.columns]

    mapping_by_branch = mapping_by_region = mapping_by_subchannel = mapping_by_store = None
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
        elif "mapping" in nlow and "store" in nlow:
            mapping_by_store = sheets[name].fillna("")
            mapping_by_store.columns = [str(c).strip() for c in mapping_by_store.columns]

    out_rows = []

    for _, row in df_slabs.iterrows():
        scheme_code = str(row.get("Scheme Code") or row.get("SchemeCode") or "").strip()
        scheme_mapping = str(row.get("Scheme Mapping") or row.get("SchemeMapping") or "").strip()
        if not scheme_code:
            continue

        # -----------------
        # By-Branch-SubChannel
        # -----------------
        if scheme_mapping.lower() == "by-branch-subchannel":
            # collect branch codes
            branch_codes = []
            if mapping_by_branch is not None:
                sc_col = next((c for c in ["SchemeCode", "Scheme Code"] if c in mapping_by_branch.columns), mapping_by_branch.columns[0])
                matched = mapping_by_branch[mapping_by_branch[sc_col].astype(str).str.strip() == scheme_code]
                if not matched.empty:
                    for h in numeric_like_headers(mapping_by_branch):
                        val = str(matched.iloc[0].get(h, "")).strip()
                        if val in ("1", "True", "true", "1.0"):
                            branch_codes.append(str(h).strip())

            # collect subchannels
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
                    out_rows.append({
                        "Distributor_Code": "",  # looked up later
                        "Branch_code": b,
                        "Channel_Code": channel_code,
                        "SubChannel_Code": subch,
                        "Scheme_Code": scheme_code,
                        "StoreTier": "",
                        "StoreCode": ""
                    })

        # -----------------
        # By-Region-SubChannel
        # -----------------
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

            # pick all branches in those regions
            branch_codes = []
            for dist_branch, info in DISTRIBUTOR_BRANCH_MAP.items():
                if info["Region"].upper() in [r.upper() for r in flagged_regions]:
                    branch_codes.append(info["Branch_Code"])

            for subch in (subchannel_codes or [""]):
                channel_code = SUBCHANNEL_TO_CHANNEL.get(subch, "")
                for b in (branch_codes or [""]):
                    out_rows.append({
                        "Distributor_Code": "",  # looked up later
                        "Branch_code": b,
                        "Channel_Code": channel_code,
                        "SubChannel_Code": subch,
                        "Scheme_Code": scheme_code,
                        "StoreTier": "",
                        "StoreCode": ""
                    })

        # -----------------
        # By-Store
        # -----------------
        elif scheme_mapping.lower() == "by-store":
            if mapping_by_store is not None:
                sc_col = next((c for c in ["SchemeCode", "Scheme Code"] if c in mapping_by_store.columns), mapping_by_store.columns[0])
                matched = mapping_by_store[mapping_by_store[sc_col].astype(str).str.strip() == scheme_code]
                if not matched.empty:
                    for _, mrow in matched.iterrows():
                        dist_branch = str(mrow.get("Distributor-Branch", "")).strip()
                        store_code = str(mrow.get("Store Code", "")).strip()
                        info = DISTRIBUTOR_BRANCH_MAP.get(dist_branch, {})
                        out_rows.append({
                            "Distributor_Code": info.get("Distributor_Code", ""),
                            "Branch_code": info.get("Branch_Code", ""),
                            "Channel_Code": "",   # left blank
                            "SubChannel_Code": "",  # left blank
                            "Scheme_Code": scheme_code,
                            "StoreTier": "",
                            "StoreCode": store_code
                        })

        else:
            print(f"[warn] Unsupported SchemeMapping '{scheme_mapping}' for {scheme_code}")

    # finalize dataframe
    if not out_rows:
        print("[warn] No output rows generated.")
    else:
        out_df = pd.DataFrame(out_rows, columns=[
            "Distributor_Code", "Branch_code", "Channel_Code", "SubChannel_Code",
            "Scheme_Code", "StoreTier", "StoreCode"
        ])
        out_df.to_excel(OUTPUT_FILENAME, index=False)
        print(f"[done] Wrote {len(out_df)} rows to {OUTPUT_FILENAME}")

if __name__ == "__main__":
    main()
