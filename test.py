import os
import pandas as pd
from openpyxl import load_workbook

MASTER_FILE = "TY-EEE-student-list_2026-sem-2-final.xlsx"

MARK_FILES = [
    "EEE-IoT-Architectures-and-Protocols.xlsx",
    "EEE-Deep-Neural-Networks.xlsx",
    "EEE-Deep-Neural-Networks-HR.xlsx",
    "EEE-IoT-Architectures-and-Protocols-HR.xlsx",
]

OUTPUT_FILE = "TY-EEE-student-list_2026-sem-2-final_with_marks.xlsx"


def normalize_email(email):
    if pd.isna(email):
        return None
    s = str(email).strip().lower()
    if not s.endswith("@mitwpu.edu.in"):
        return None
    return s


def file_column_name(filename):
    name = os.path.splitext(os.path.basename(filename))[0]
    return name


def build_marks_map(file_path):
    df = pd.read_excel(file_path, header=0)

    df.columns = [str(c).strip() for c in df.columns]

    if "Email" not in df.columns:
        raise ValueError(f"'Email' column not found in {file_path}")

    if "Avg" not in df.columns:
        raise ValueError(f"'Avg' column not found in {file_path}")

    df["__email__"] = df["Email"].apply(normalize_email)
    df = df[df["__email__"].notna()].copy()

    df["Avg"] = df["Avg"].replace("-", pd.NA)
    df = df[df["Avg"].notna()].copy()

    df = df.drop_duplicates(subset="__email__", keep="last")

    return dict(zip(df["__email__"], df["Avg"]))


def detect_master_header_row(file_path, max_rows=20):
    preview = pd.read_excel(file_path, header=None, nrows=max_rows)
    for i in range(len(preview)):
        row_vals = [str(x).strip() for x in preview.iloc[i].tolist()]
        if "Student Off. Email ID" in row_vals:
            return i
    raise ValueError("Master header row not found")


def main():
    master_header_row = detect_master_header_row(MASTER_FILE)

    master_df = pd.read_excel(MASTER_FILE, header=master_header_row)
    master_df.columns = [str(c).strip() for c in master_df.columns]

    email_col = "Student Off. Email ID"
    if email_col not in master_df.columns:
        raise ValueError(f"'{email_col}' column not found in master file")

    master_df["__email__"] = master_df[email_col].apply(normalize_email)

    for mf in MARK_FILES:
        col_name = file_column_name(mf)
        marks_map = build_marks_map(mf)
        master_df[col_name] = master_df["__email__"].map(marks_map).fillna("NA")

    master_df = master_df.drop(columns=["__email__"])

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        master_df.to_excel(writer, index=False, sheet_name="MappedMarks")

    print(f"Done. Output saved as: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()