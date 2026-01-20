import pandas as pd
import xlwings as xw
import re
import os


def expand_mixed_assets_in_workbook():
    """Expand rows in 'Loadsheet' for controlPrograms marked as MIXED in the 'assetNames Dictionary' sheet."""
    try:
        file_path = input("Enter the absolute file path to your loadsheet: ").strip('"')
        wb = xw.Book(file_path)
    except FileNotFoundError:
        print(f"❌ File not found: {file_path}")
        return
    except PermissionError:
        print(f"❌ Permission denied: The file '{file_path}' is likely open in another program. Please close it and try again.")
        return
    except Exception as e:
        print(f"❌ Unexpected error opening workbook: {e}")
        return

    try:
        sheet_loadsheet = wb.sheets['Loadsheet']
    except Exception:
        print("❌ Workbook does not contain a sheet named 'Loadsheet'. Aborting.")
        return

    try:
        sheet_map = wb.sheets['assetNames Dictionary']
    except Exception:
        print("❌ Workbook does not contain a sheet named 'assetNames Dictionary'. Aborting.")
        return

    try:
        df_loadsheet = sheet_loadsheet.used_range.options(pd.DataFrame, header=1, index=False).value
        df_map = sheet_map.used_range.options(pd.DataFrame, header=1, index=False).value
    except Exception as e:
        print(f"❌ Error reading sheets into DataFrames: {e}")
        return

    if df_loadsheet is None or df_map is None:
        print("❌ One of the sheets returned no data. Aborting.")
        return

    df_loadsheet.columns = [str(c).strip() for c in df_loadsheet.columns]
    df_map.columns     = [str(c).strip() for c in df_map.columns]

    def _normalize_cp(val: object) -> str:
        if pd.isna(val):
            return ""
        s = str(val)
        s = s.replace('\u00A0', ' ').replace('\u200B', '')
        s = s.replace('\u2013', '-').replace('\u2014', '-')
        s = s.replace('\u2018', "'").replace('\u2019', "'")
        s = s.replace('\u201C', '"').replace('\u201D', '"')
        s = re.sub(r'\s+', ' ', s)
        return s.strip().lower()

    cleaned_col = None
    cp_name_col = None

    for c in df_map.columns:
        low = str(c).strip().lower()
        if low == 'cleaned asset name':
            cleaned_col = c
        if low in ('controlprogram name', 'controlprogram', 'control program name'):
            cp_name_col = c

    if cleaned_col is None or cp_name_col is None:
        print("❌ Could not find required mapping columns.")
        return

    mixed_cols = [c for c in df_map.columns if str(c).strip().lower().startswith('mixed')]
    mixed_cols = [c for c in df_map.columns if c in mixed_cols]

    mixed_map = {}
    original_name_for_norm = {}

    for _, mrow in df_map.iterrows():
        try:
            if str(mrow.get(cleaned_col, '')).strip().upper() != 'MIXED':
                continue
        except Exception:
            continue

        cp_val = str(mrow.get(cp_name_col, '')).strip()
        if not cp_val:
            continue

        cp_norm = _normalize_cp(cp_val)
        if cp_norm == "":
            continue

        assets = []
        for c in mixed_cols:
            v = mrow.get(c, None)
            if pd.isna(v):
                continue
            s = str(v).strip()
            if s:
                assets.append(s)

        if not assets:
            print(f"⚠️ MIXED row for '{cp_val}' has no assets listed.")
            mixed_map[cp_norm] = []
            original_name_for_norm[cp_norm] = cp_val
            continue

        mixed_map[cp_norm] = assets
        original_name_for_norm[cp_norm] = cp_val

    if not mixed_map:
        print("ℹ️ No MIXED mappings found.")
        return

    if 'controlProgram' not in df_loadsheet.columns or 'assetName' not in df_loadsheet.columns:
        print("❌ Loadsheet missing required columns.")
        return

    expanded_rows = []

    for _, row in df_loadsheet.iterrows():
        cp_norm = _normalize_cp(row.get('controlProgram', ''))
        if cp_norm in mixed_map:
            assets = mixed_map[cp_norm]
            if not assets:
                expanded_rows.append(row.to_dict())
            else:
                for a in assets:
                    new_row = row.copy()
                    new_row['assetName'] = a
                    expanded_rows.append(new_row.to_dict())
        else:
            expanded_rows.append(row.to_dict())

    result_df = pd.DataFrame(expanded_rows)
    result_df = result_df[df_loadsheet.columns.tolist()]

    try:
        sheet_loadsheet.clear_contents()
    except Exception:
        sheet_loadsheet.clear()

    sheet_loadsheet.range('A1').options(index=False, header=True).value = result_df

    try:
        wb.save(file_path)
    except Exception:
        wb.save()

    print("✅ Expanded Loadsheet written back successfully.")


def trim_expanded_assets_in_workbook():
    """Once the loadsheet has been completed, this function removes the unnecessarily duplicated rows.
        Be sure to remove all formulas from the loadsheet before running this function, as they slow
        it down significantly.
    """
    try:
        file_path = input("Enter the absolute file path to your loadsheet: ").strip('"')
        wb = xw.Book(file_path)
    except FileNotFoundError:
        print(f"❌ File not found: {file_path}")
        return
    except PermissionError:
        print(f"❌ Permission denied: The file '{file_path}' is likely open in another program. Please close it and try again.")
        return
    except Exception as e:
        print(f"❌ Unexpected error opening workbook: {e}")
        return

    try:
        sheet_loadsheet = wb.sheets['Loadsheet']
    except Exception:
        print("❌ Workbook does not contain a sheet named 'Loadsheet'. Aborting.")
        return

    try:
        sheet_map = wb.sheets['assetNames Dictionary']
    except Exception:
        print("❌ Workbook does not contain a sheet named 'assetNames Dictionary'. Aborting.")
        return

    try:
        df_loadsheet = sheet_loadsheet.used_range.options(pd.DataFrame, header=1, index=False).value
        df_map = sheet_map.used_range.options(pd.DataFrame, header=1, index=False).value
    except Exception as e:
        print(f"❌ Error reading sheets into DataFrames: {e}")
        return

    if df_loadsheet is None or df_map is None:
        print("❌ One of the sheets returned no data. Aborting.")
        return

    df_loadsheet.columns = [str(c).strip() for c in df_loadsheet.columns]
    df_map.columns       = [str(c).strip() for c in df_map.columns]

    # ---------------- Normalization ----------------

    def _normalize_cp(val: object) -> str:
        if pd.isna(val):
            return ""
        s = str(val)
        s = s.replace('\u00A0', ' ').replace('\u200B', '')
        s = s.replace('\u2013', '-').replace('\u2014', '-')
        s = s.replace('\u2018', "'").replace('\u2019', "'")
        s = s.replace('\u201C', '"').replace('\u201D', '"')
        s = re.sub(r'\s+', ' ', s)
        return s.strip().lower()

    # ---------------- Identify MIXED controlPrograms ----------------

    cleaned_col = None
    cp_name_col = None

    for c in df_map.columns:
        low = str(c).strip().lower()
        if low == 'cleaned asset name':
            cleaned_col = c
        if low in ('controlprogram name', 'controlprogram', 'control program name'):
            cp_name_col = c

    if cleaned_col is None or cp_name_col is None:
        print("❌ Could not find required mapping columns.")
        return

    mixed_controlprograms = set()

    for _, row in df_map.iterrows():
        try:
            if str(row.get(cleaned_col, '')).strip().upper() != 'MIXED':
                continue
        except Exception:
            continue

        cp_val = row.get(cp_name_col, None)
        cp_norm = _normalize_cp(cp_val)

        if cp_norm:
            mixed_controlprograms.add(cp_norm)

    if not mixed_controlprograms:
        print("ℹ️ No MIXED controlPrograms found.")
        return

    # ---------------- Validate Loadsheet columns ----------------

    required_cols = {'controlProgram', 'objectName', 'standardFieldName'}
    missing = required_cols - set(df_loadsheet.columns)

    if missing:
        print(f"❌ Loadsheet missing required columns: {missing}")
        return

    # ---------------- Trim expanded rows ----------------

    rows_to_keep = []

    # Pre-normalize controlProgram column for speed
    df_loadsheet['_cp_norm'] = df_loadsheet['controlProgram'].apply(_normalize_cp)

    for cp_norm in mixed_controlprograms:
        df_cp = df_loadsheet[df_loadsheet['_cp_norm'] == cp_norm]

        if df_cp.empty:
            continue

        # Group by objectName
        for _, group in df_cp.groupby('objectName', dropna=False):

            sf_series = group['standardFieldName']

            # Excel-empty cells come through as NaN
            non_blank_mask = ~sf_series.isna()

            if non_blank_mask.any():
                # Keep only rows with non-blank standardFieldName
                kept = group[non_blank_mask]
            else:
                # All blank → keep one arbitrary row
                kept = group.iloc[[0]]

            rows_to_keep.append(kept)

    # ---------------- Combine with untouched rows ----------------

    df_trimmed = pd.concat(rows_to_keep, ignore_index=True)

    # Add rows for non-MIXED controlPrograms unchanged
    df_unaffected = df_loadsheet[~df_loadsheet['_cp_norm'].isin(mixed_controlprograms)]

    final_df = pd.concat([df_trimmed, df_unaffected], ignore_index=True)

    # Restore original column order and clean temp column
    final_df = final_df[df_loadsheet.columns.drop('_cp_norm')]

    # ---------------- Write back to Excel ----------------

    try:
        sheet_loadsheet.clear_contents()
    except Exception:
        sheet_loadsheet.clear()

    sheet_loadsheet.range('A1').options(index=False, header=True).value = final_df

    try:
        wb.save(file_path)
    except Exception:
        wb.save()

    print("✅ Expanded assets trimmed successfully.")

def addTypesToOntology():
    """
    Reads a .txt file containing missing typeNames and inserts each type as a YAML block
    directly before the 'Existing Non-standard Types' marker in the appropriate YAML file.
    """
    print("\nPlease provide the FULL path to the .txt file containing the missing typeNames:")
    txt_path = input("> ").strip()

    if not os.path.isfile(txt_path):
        print(f"\nERROR: The file '{txt_path}' does not exist.")
        return

    with open(txt_path, "r", encoding="utf-8") as f:
        contents = f.read()

    # Extract all typeName='XYZ' occurrences
    type_names = re.findall(r"typeName='([^']+)'", contents)

    if not type_names:
        print("\nNo typeName= entries found in the file.")
        return

    # Deduplicate type names
    type_names = list(set(type_names))  # ensures each type is only processed once


    base_ontology_dir = os.path.abspath(
        os.path.join(os.getcwd(), "..", "..", "ontology", "yaml", "resources", "HVAC", "entity_types")
    )

    marker = (
        "###################################\n"
        "### Existing Non-standard Types ###\n"
        "###################################"
    )

    updated_files = set()

    for full_type in type_names:
        general_type = full_type.split("_")[0].strip()
        yaml_filename = f"{general_type}.yaml"
        yaml_path = os.path.join(base_ontology_dir, yaml_filename)

        if not os.path.isfile(yaml_path):
            print(f"ERROR: YAML file not found for general type '{general_type}' -> {yaml_filename}")
            continue

        with open(yaml_path, "r", encoding="utf-8") as yf:
            yaml_contents = yf.read()

        if full_type + ":" in yaml_contents:
            print(f"ERROR: type '{full_type}' already exists in {yaml_filename}. Aborting insertion.")
            continue

        if marker not in yaml_contents:
            print(f"ERROR: Marker not found in {yaml_filename}. Cannot insert type '{full_type}'.")
            continue

        # Build YAML block
        implements_list = "\n".join([f"  - {part}" for part in full_type.split("_")])
        yaml_block = (
            f"\n{full_type}:\n"
            f"  description: \"\"\n"
            f"  is_canonical: true\n"
            f"  implements:\n"
            f"{implements_list}"
        )

        # Insert before marker
        new_contents = yaml_contents.replace(marker, yaml_block + "\n" + marker)

        # Write back
        with open(yaml_path, "w", encoding="utf-8") as yf:
            yf.write(new_contents)

        updated_files.add(yaml_filename)

    if updated_files:
        print("\nSuccessfully updated the following YAML files:")
        for f in sorted(updated_files):
            print(f"  - {f}")
    else:
        print("\nNo YAML files were updated.")


def main_menu():
    while True:
        print("\n==============================")
        print(" Utility Functions")
        print("==============================")
        print("1: Expand mixed assets in loadsheet")
        print("2: Trim mixed assets in loadsheet ")
        print("3: Add New Types to Ontology")
        print("q: Exit")
        print("==============================")

        choice = input("Enter your choice: ").strip()

        if choice == "1":
            expand_mixed_assets_in_workbook()
        elif choice == "2":
            trim_expanded_assets_in_workbook()
        elif choice == "3":
            addTypesToOntology()
        elif choice == "q":
            print("Exiting. Goodbye!")
            break
        else:
            print("❌ Invalid choice. Please enter a valid option.")


if __name__ == "__main__":
    main_menu()
