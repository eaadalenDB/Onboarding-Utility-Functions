import re
import pandas as pd
import xlwings as xw


# ============================================================
# Asset ID regex definitions (EXTENSIBLE)
# ============================================================

ASSET_PATTERNS = {
    "AHU": re.compile(
        r"\bAHU[-\s]*([MS]?)[-\s]?(\d+[A-Z]?)\b",
        re.IGNORECASE
    ),
    "BLR": re.compile(
        r"\bB(?:OILER|LR)\s*([MS])[-\s]?(\d+)\b",
        re.IGNORECASE
    ),
    "VAVCO": re.compile(
        r"\bVAVCO\s+([A-Z]?\d+-\d+-\d+)\b",
        re.IGNORECASE
    ),
    "CH": re.compile(
        r"\bCH(?:ILLER|LR)\s*([MS])[-\s]?(\d+)\b",
        re.IGNORECASE
    ),
}


# ============================================================
# Asset extraction
# ============================================================

def extract_asset_ids(text: str):
    asset_ids = []

    if not isinstance(text, str) or not text.strip():
        return asset_ids

    for asset_type, pattern in ASSET_PATTERNS.items():
        matches = pattern.findall(text)

        for match in matches:
            if asset_type == "VAVCO":
                asset_ids.append(f"VAVCO {match}")
            else:
                prefix, number = match
                asset_ids.append(f"{asset_type} {prefix.upper()}{number}")

    return sorted(set(asset_ids))


# ============================================================
# Normalization logic
# ============================================================

def normalize_control_program(control_program: str):
    asset_ids = extract_asset_ids(control_program)

    if len(asset_ids) == 1:
        return {
            "assetName": asset_ids[0],
            "status": "SINGLE_ASSET",
            "notes": "Single explicit asset ID detected; metadata ignored"
        }

    if len(asset_ids) > 1:
        return {
            "assetName": "MIXED",
            "status": "MIXED",
            "notes": f"Multiple asset IDs detected: {', '.join(asset_ids)}"
        }

    return {
        "assetName": "",
        "status": "REVIEW",
        "notes": "No recognizable asset ID pattern detected"
    }


# ============================================================
# Excel integration (xlwings + pandas)
# ============================================================

def normalize_excel_assets():
    wb = xw.Book.caller()
    sheet = wb.sheets["Accuracy Testing"]

    # Read entire table as DataFrame
    df = sheet.used_range.options(pd.DataFrame, header=1, index=False).value

    if "controlProgram" not in df.columns:
        raise ValueError("Missing required column: controlProgram")

    # Ensure output columns exist
    for col in ["assetName", "normalizationStatus", "normalizationNotes"]:
        if col not in df.columns:
            df[col] = ""

    # Preallocate result columns as lists
    asset_names = []
    statuses = []
    notes_list = []

    # Vectorized-ish loop over Series (faster than apply for very large DataFrames)
    for cp in df["controlProgram"].astype(str):
        res = normalize_control_program(cp)
        asset_names.append(res["assetName"])
        statuses.append(res["status"])
        notes_list.append(res["notes"])

    # Assign results back to DataFrame
    df["assetName"] = asset_names
    df["normalizationStatus"] = statuses
    df["normalizationNotes"] = notes_list

    # Write all three columns in one shot
    # Find Excel column indices for headers
    headers = sheet.range("A1").expand("right").value
    col_positions = [
        headers.index("assetName") + 1,
        headers.index("normalizationStatus") + 1,
        headers.index("normalizationNotes") + 1
    ]

    # Build a contiguous 2D list for Excel
    values_to_write = list(zip(df["assetName"], df["normalizationStatus"], df["normalizationNotes"]))

    # Write starting at first output column, row 2
    sheet.range((2, col_positions[0])).value = values_to_write



# ============================================================
# Entry point
# ============================================================

if __name__ == "__main__":
    xw.Book(
        r"C:\Users\ErikAadalen\OneDrive - db Engineering\Desktop\training_data.xlsx"
    ).set_mock_caller()

    normalize_excel_assets()