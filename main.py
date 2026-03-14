import os
import json
from typing import List, Dict, Tuple
import pandas as pd


INPUT_DIR = "input"
OUTPUT_DIR = "output"

COLUMNS_FILE = os.path.join(INPUT_DIR, "Columns.xlsx")
BEAMS_FILE = os.path.join(INPUT_DIR, "Beams.xlsx")
SLABS_FILE = os.path.join(INPUT_DIR, "Slabs.xlsx")

RESULT_JSON = os.path.join(OUTPUT_DIR, "result.json")
REPORT_FILE = os.path.join(OUTPUT_DIR, "validation_report.txt")


def ensure_output_dir():
    os.makedirs(OUTPUT_DIR, exist_ok=True)


def normalize_headers(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(col).strip() for col in df.columns]
    return df


def is_missing(value) -> bool:
    if pd.isna(value):
        return True
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


def to_int(value, field_name: str, row_label: str, issues: List[str]) -> int:
    if is_missing(value):
        issues.append(f"{row_label}: missing value for '{field_name}'")
        return None
    try:
        return int(float(value))
    except Exception:
        issues.append(f"{row_label}: invalid number for '{field_name}' -> {value}")
        return None


def to_str(value, field_name: str, row_label: str, issues: List[str]) -> str:
    if is_missing(value):
        issues.append(f"{row_label}: missing value for '{field_name}'")
        return None
    return str(value).strip()


def load_excel(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise FileNotFoundError(f"File not found: {path}")
    df = pd.read_excel(path, engine="openpyxl")
    df = normalize_headers(df)
    return df



def validate_columns(df: pd.DataFrame) -> Tuple[List[Dict], List[str], set]:
    required = ["ID", "Width", "Depth", "Level"]
    issues = []
    valid_columns = []
    seen_ids = set()
    valid_column_ids = set()

    for col in required:
        if col not in df.columns:
            raise ValueError(f"Columns.xlsx is missing required column: {col}")

    for index, row in df.iterrows():
        row_no = index + 2
        row_label = f"Columns row {row_no}"

        col_id = to_str(row.get("ID"), "ID", row_label, issues)
        width = to_int(row.get("Width"), "Width", row_label, issues)
        depth = to_int(row.get("Depth"), "Depth", row_label, issues)
        level = to_str(row.get("Level"), "Level", row_label, issues)

        # if required values missing, skip
        if None in [col_id, width, depth, level]:
            continue

        # duplicate ID
        if col_id in seen_ids:
            issues.append(f"{row_label}: duplicate column ID '{col_id}'")
            continue
        seen_ids.add(col_id)

        # negative / zero checks
        row_has_error = False
        if width <= 0:
            issues.append(f"{row_label}: column '{col_id}' has invalid width {width}")
            row_has_error = True
        if depth <= 0:
            issues.append(f"{row_label}: column '{col_id}' has invalid depth {depth}")
            row_has_error = True

        if row_has_error:
            continue

        item = {
            "id": col_id,
            "width": width,
            "depth": depth,
            "level": level
        }
        valid_columns.append(item)
        valid_column_ids.add(col_id)

    return valid_columns, issues, valid_column_ids


def validate_slabs(df: pd.DataFrame) -> Tuple[List[Dict], List[str]]:
    required = ["ID", "Thickness", "Level"]
    issues = []
    valid_slabs = []
    seen_ids = set()

    for col in required:
        if col not in df.columns:
            raise ValueError(f"Slabs.xlsx is missing required column: {col}")

    for index, row in df.iterrows():
        row_no = index + 2
        row_label = f"Slabs row {row_no}"

        slab_id = to_str(row.get("ID"), "ID", row_label, issues)
        thickness = to_int(row.get("Thickness"), "Thickness", row_label, issues)
        level = to_str(row.get("Level"), "Level", row_label, issues)

        if None in [slab_id, thickness, level]:
            continue

        if slab_id in seen_ids:
            issues.append(f"{row_label}: duplicate slab ID '{slab_id}'")
            continue
        seen_ids.add(slab_id)

        if thickness <= 0:
            issues.append(f"{row_label}: slab '{slab_id}' has invalid thickness {thickness}")
            continue

        item = {
            "id": slab_id,
            "thickness": thickness,
            "level": level
        }
        valid_slabs.append(item)

    return valid_slabs, issues


def validate_beams(df: pd.DataFrame, valid_column_ids: set) -> Tuple[List[Dict], List[str]]:
    required = ["ID", "Width", "Depth", "Start", "End"]
    issues = []
    valid_beams = []
    seen_ids = set()

    for col in required:
        if col not in df.columns:
            raise ValueError(f"Beams.xlsx is missing required column: {col}")

    for index, row in df.iterrows():
        row_no = index + 2
        row_label = f"Beams row {row_no}"

        beam_id = to_str(row.get("ID"), "ID", row_label, issues)
        width = to_int(row.get("Width"), "Width", row_label, issues)
        depth = to_int(row.get("Depth"), "Depth", row_label, issues)
        start = to_str(row.get("Start"), "Start", row_label, issues)
        end = to_str(row.get("End"), "End", row_label, issues)

        if None in [beam_id, width, depth, start, end]:
            continue

        if beam_id in seen_ids:
            issues.append(f"{row_label}: duplicate beam ID '{beam_id}'")
            continue
        seen_ids.add(beam_id)

        row_has_error = False

        if width <= 0:
            issues.append(f"{row_label}: beam '{beam_id}' has invalid width {width}")
            row_has_error = True

        if depth <= 0:
            issues.append(f"{row_label}: beam '{beam_id}' has invalid depth {depth}")
            row_has_error = True

        if start == end:
            issues.append(f"{row_label}: beam '{beam_id}' start and end cannot be the same column '{start}'")
            row_has_error = True

        if start not in valid_column_ids:
            issues.append(f"{row_label}: beam '{beam_id}' references missing start column '{start}'")
            row_has_error = True

        if end not in valid_column_ids:
            issues.append(f"{row_label}: beam '{beam_id}' references missing end column '{end}'")
            row_has_error = True

        if row_has_error:
            continue

        item = {
            "id": beam_id,
            "width": width,
            "depth": depth,
            "start": start,
            "end": end
        }
        valid_beams.append(item)

    return valid_beams, issues


def write_json(columns: List[Dict], beams: List[Dict], slabs: List[Dict]):
    data = {
        "columns": columns,
        "beams": beams,
        "slabs": slabs
    }
    with open(RESULT_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def write_report(all_issues: List[str], columns: List[Dict], beams: List[Dict], slabs: List[Dict]):
    with open(REPORT_FILE, "w", encoding="utf-8") as f:
        f.write("VALIDATION REPORT\n")
        f.write("=" * 60 + "\n\n")

        f.write("SUMMARY\n")
        f.write("-" * 60 + "\n")
        f.write(f"Valid columns: {len(columns)}\n")
        f.write(f"Valid beams  : {len(beams)}\n")
        f.write(f"Valid slabs  : {len(slabs)}\n")
        f.write(f"Total issues : {len(all_issues)}\n\n")

        f.write("ISSUES\n")
        f.write("-" * 60 + "\n")
        if not all_issues:
            f.write("No issues found.\n")
        else:
            for i, issue in enumerate(all_issues, start=1):
                f.write(f"{i}. {issue}\n")


def main():
    ensure_output_dir()

    try:
        columns_df = load_excel(COLUMNS_FILE)
        beams_df = load_excel(BEAMS_FILE)
        slabs_df = load_excel(SLABS_FILE)

        valid_columns, column_issues, valid_column_ids = validate_columns(columns_df)
        valid_slabs, slab_issues = validate_slabs(slabs_df)
        valid_beams, beam_issues = validate_beams(beams_df, valid_column_ids)

        all_issues = column_issues + beam_issues + slab_issues

        write_json(valid_columns, valid_beams, valid_slabs)
        write_report(all_issues, valid_columns, valid_beams, valid_slabs)

        print("Done successfully.")
        print(f"JSON written to: {RESULT_JSON}")
        print(f"Report written to: {REPORT_FILE}")
        print(f"Valid columns: {len(valid_columns)}")
        print(f"Valid beams: {len(valid_beams)}")
        print(f"Valid slabs: {len(valid_slabs)}")
        print(f"Total issues: {len(all_issues)}")

    except Exception as e:
        print(f"Error: {e}")


if __name__ == "__main__":
    main()
