
import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog
from pathlib import Path
from datetime import datetime
import re
import warnings

warnings.filterwarnings("ignore")


# =====================================================
# GLOBAL VARIABLES
# =====================================================

df = None
original_df = None
file_path = None
cleaning_log = []


# =====================================================
# 1. IMPORT DATASET FROM ANY DIRECTORY
# =====================================================

def import_dataset():

    global df, original_df, file_path, cleaning_log

    root = tk.Tk()
    root.withdraw()

    selected_file = filedialog.askopenfilename(
        title="Select CSV or Excel Dataset",
        filetypes=[
            ("Supported files", "*.csv *.xlsx *.xls"),
            ("CSV files", "*.csv"),
            ("Excel files", "*.xlsx *.xls")
        ]
    )

    root.destroy()

    if not selected_file:
        print("No file selected.")
        return False

    file_path = Path(selected_file)

    try:

        if file_path.suffix.lower() == ".csv":

            try:
                df = pd.read_csv(
                    file_path,
                    sep=None,
                    engine="python",
                    encoding="utf-8-sig"
                )
            except UnicodeDecodeError:
                df = pd.read_csv(
                    file_path,
                    sep=None,
                    engine="python",
                    encoding="latin1"
                )

        elif file_path.suffix.lower() in [".xlsx", ".xls"]:

            excel_file = pd.ExcelFile(file_path)

            sheets = excel_file.sheet_names

            print("\nAvailable Excel Sheets:")

            for i, sheet in enumerate(sheets):
                print(f"{i + 1}. {sheet}")

            choice = input(
                "Select sheet number (Enter = first sheet): "
            ).strip()

            sheet = sheets[int(choice) - 1] if choice else sheets[0]

            df = pd.read_excel(file_path, sheet_name=sheet)

        else:
            print("Unsupported file format.")
            return False

        original_df = df.copy(deep=True)
        cleaning_log = []

        print("\nDataset imported successfully!")
        print("File:", file_path.name)

        show_information()

        return True

    except Exception as e:
        print("Import Error:", e)
        return False


# =====================================================
# 2. DATASET INFORMATION
# =====================================================

def show_information():

    print("\n========== DATASET INFORMATION ==========")

    print("\nFirst 5 Rows:")
    print(df.head())

    print("\nShape:", df.shape)

    print("\nColumn Names:")
    print(list(df.columns))

    print("\nData Types:")
    print(df.dtypes)

    print("\nMissing Values:")
    print(df.isnull().sum())

    print("\nDuplicate Rows:", df.duplicated().sum())

    print("\nStatistical Summary:")
    print(df.describe(include="all").T)


# =====================================================
# 3. REMOVE DUPLICATE ROWS
# =====================================================

def remove_duplicates():

    global df

    before = len(df)

    keep = input(
        "Keep first, last or remove all duplicates? "
        "(first/last/all): "
    ).strip().lower()

    if keep not in ["first", "last", "all"]:
        print("Invalid choice.")
        return

    if keep == "all":
        df = df.drop_duplicates(keep=False)
    else:
        df = df.drop_duplicates(keep=keep)

    removed = before - len(df)

    cleaning_log.append(
        f"Duplicate rows removed: {removed}"
    )

    print(f"{removed} duplicate rows removed.")


# =====================================================
# 4. HANDLE MISSING VALUES
# =====================================================

def handle_missing_values():

    global df

    print("\nMissing Values:")
    print(df.isnull().sum())

    print("""
    1. Drop rows containing missing values
    2. Drop columns containing missing values
    3. Fill numeric columns with mean
    4. Fill numeric columns with median
    5. Fill columns with mode
    6. Fill all missing values with a custom value
    7. Fill numeric with median and text with mode
    """)

    choice = input("Choose option: ").strip()

    before = int(df.isnull().sum().sum())

    if choice == "1":
        df = df.dropna()

    elif choice == "2":
        df = df.dropna(axis=1)

    elif choice == "3":
        for col in df.select_dtypes(include="number"):
            df[col] = df[col].fillna(df[col].mean())

    elif choice == "4":
        for col in df.select_dtypes(include="number"):
            df[col] = df[col].fillna(df[col].median())

    elif choice == "5":
        for col in df.columns:
            mode = df[col].mode(dropna=True)
            if not mode.empty:
                df[col] = df[col].fillna(mode.iloc[0])

    elif choice == "6":
        value = input("Enter replacement value: ")
        df = df.fillna(value)

    elif choice == "7":
        for col in df.columns:

            if pd.api.types.is_numeric_dtype(df[col]):
                df[col] = df[col].fillna(df[col].median())
            else:
                mode = df[col].mode(dropna=True)

                if not mode.empty:
                    df[col] = df[col].fillna(mode.iloc[0])

    else:
        print("Invalid choice.")
        return

    after = int(df.isnull().sum().sum())

    cleaning_log.append(
        f"Missing values: {before} before, {after} after"
    )

    print("Missing value operation completed.")


# =====================================================
# 5. STANDARDIZE COLUMN NAMES
# =====================================================

def clean_column_names():

    global df

    method = input("""
    1. Lowercase
    2. Uppercase
    3. Remove spaces and use underscores
    4. Complete standardization
    Choose: 
    """).strip()

    if method == "1":
        df.columns = [str(c).lower() for c in df.columns]

    elif method == "2":
        df.columns = [str(c).upper() for c in df.columns]

    elif method == "3":
        df.columns = [
            re.sub(r"\s+", "_", str(c).strip())
            for c in df.columns
        ]

    elif method == "4":

        new_columns = []

        for col in df.columns:

            name = str(col).strip().lower()

            name = re.sub(r"[^\w]+", "_", name)
            name = re.sub(r"_+", "_", name)
            name = name.strip("_")

            new_columns.append(name)

        # Avoid duplicate column names
        counts = {}
        unique_columns = []

        for name in new_columns:
            counts[name] = counts.get(name, 0) + 1

            if counts[name] > 1:
                name = f"{name}_{counts[name]}"

            unique_columns.append(name)

        df.columns = unique_columns

    else:
        print("Invalid choice.")
        return

    cleaning_log.append("Column names standardized.")

    print("Column names cleaned successfully.")


# =====================================================
# 6. TEXT CLEANING
# =====================================================

def clean_text():

    global df

    print("\nText Cleaning:")
    print("Columns:", list(df.columns))

    column = input(
        "Enter column name (or ALL): "
    ).strip()

    if column.upper() == "ALL":
        columns = df.select_dtypes(
            include=["object", "string"]
        ).columns

    elif column in df.columns:
        columns = [column]

    else:
        print("Column not found.")
        return

    print("""
    1. Remove leading/trailing spaces
    2. Convert to lowercase
    3. Convert to uppercase
    4. Convert to title case
    5. Remove extra internal spaces
    """)

    choice = input("Choose operation: ").strip()

    for col in columns:

        series = df[col].astype("string")

        if choice == "1":
            df[col] = series.str.strip()

        elif choice == "2":
            df[col] = series.str.lower()

        elif choice == "3":
            df[col] = series.str.upper()

        elif choice == "4":
            df[col] = series.str.title()

        elif choice == "5":
            df[col] = series.str.replace(
                r"\s+", " ", regex=True
            ).str.strip()

        else:
            print("Invalid choice.")
            return

    cleaning_log.append("Text cleaning performed.")

    print("Text cleaning completed.")


# =====================================================
# 7. CHANGE DATA TYPES
# =====================================================

def convert_data_types():

    global df

    print("\nAvailable columns:", list(df.columns))

    column = input("Enter column name: ").strip()

    if column not in df.columns:
        print("Column not found.")
        return

    print("""
    1. Integer
    2. Float
    3. String
    4. Date/Datetime
    5. Boolean
    """)

    choice = input("Select data type: ").strip()

    try:

        if choice == "1":
            df[column] = pd.to_numeric(
                df[column], errors="coerce"
            ).astype("Int64")

        elif choice == "2":
            df[column] = pd.to_numeric(
                df[column], errors="coerce"
            )

        elif choice == "3":
            df[column] = df[column].astype("string")

        elif choice == "4":
            df[column] = pd.to_datetime(
                df[column], errors="coerce"
            )

        elif choice == "5":
            df[column] = (
                df[column].astype("string")
                .str.strip()
                .str.lower()
                .map({
                    "true": True,
                    "false": False,
                    "1": True,
                    "0": False,
                    "yes": True,
                    "no": False
                })
            )

        else:
            print("Invalid choice.")
            return

        cleaning_log.append(
            f"Converted {column} data type."
        )

        print("Data type converted successfully.")

    except Exception as e:
        print("Conversion Error:", e)


# =====================================================
# 8. REMOVE UNWANTED COLUMNS
# =====================================================

def drop_columns():

    global df

    print("Available columns:", list(df.columns))

    columns = input(
        "Enter column names separated by commas: "
    ).split(",")

    columns = [c.strip() for c in columns]

    valid_columns = [
        c for c in columns if c in df.columns
    ]

    if not valid_columns:
        print("No valid columns selected.")
        return

    df = df.drop(columns=valid_columns)

    cleaning_log.append(
        f"Columns removed: {valid_columns}"
    )

    print("Selected columns removed.")


# =====================================================
# 9. NUMERIC OUTLIER HANDLING
# =====================================================

def handle_outliers():

    global df

    numeric_columns = list(
        df.select_dtypes(include="number").columns
    )

    print("Numeric columns:", numeric_columns)

    column = input("Enter numeric column: ").strip()

    if column not in numeric_columns:
        print("Invalid numeric column.")
        return

    Q1 = df[column].quantile(0.25)
    Q3 = df[column].quantile(0.75)

    IQR = Q3 - Q1

    lower = Q1 - 1.5 * IQR
    upper = Q3 + 1.5 * IQR

    outliers = (
        (df[column] < lower) |
        (df[column] > upper)
    )

    print("Outliers detected:", outliers.sum())

    print("""
    1. Remove outlier rows
    2. Cap outliers using IQR limits
    3. Show outliers only
    """)

    choice = input("Choose: ").strip()

    if choice == "1":
        df = df.loc[~outliers].copy()

    elif choice == "2":
        df[column] = df[column].clip(
            lower=lower, upper=upper
        )

    elif choice == "3":
        print(df.loc[outliers])

    else:
        print("Invalid choice.")
        return

    cleaning_log.append(
        f"Outlier handling on {column}: option {choice}"
    )


# =====================================================
# 10. FILTER ROWS BY NUMERIC CONDITION
# =====================================================

def filter_rows():

    global df

    print("Available columns:", list(df.columns))

    column = input("Enter numeric column: ").strip()

    if column not in df.columns:
        print("Column not found.")
        return

    numeric = pd.to_numeric(df[column], errors="coerce")

    if not pd.api.types.is_numeric_dtype(numeric):
        print("Column cannot be converted to numeric.")
        return

    print("""
    1. Greater than
    2. Less than
    3. Equal to
    4. Greater than or equal
    5. Less than or equal
    """)

    choice = input("Choose condition: ").strip()

    try:
        value = float(input("Enter comparison value: "))

        if choice == "1":
            mask = numeric > value

        elif choice == "2":
            mask = numeric < value

        elif choice == "3":
            mask = numeric == value

        elif choice == "4":
            mask = numeric >= value

        elif choice == "5":
            mask = numeric <= value

        else:
            print("Invalid choice.")
            return

        before = len(df)

        df = df.loc[mask].copy()

        cleaning_log.append(
            f"Row filter applied on {column}: {before - len(df)} rows removed"
        )

        print("Remaining rows:", len(df))

    except ValueError:
        print("Enter a valid number.")


# =====================================================
# 11. REMOVE NEGATIVE VALUES
# =====================================================

def remove_negative_values():

    global df

    columns = list(
        df.select_dtypes(include="number").columns
    )

    print("Numeric columns:", columns)

    column = input("Enter column name: ").strip()

    if column not in columns:
        print("Invalid numeric column.")
        return

    before = len(df)

    df = df.loc[df[column].isna() | (df[column] >= 0)].copy()

    cleaning_log.append(
        f"Negative values removed from {column}: {before - len(df)} rows"
    )

    print("Negative value cleaning completed.")


# =====================================================
# 12. RESET DATASET
# =====================================================

def reset_dataset():

    global df, cleaning_log

    confirm = input(
        "Reset all cleaning changes? (yes/no): "
    ).lower()

    if confirm == "yes":

        df = original_df.copy(deep=True)
        cleaning_log = []

        print("Dataset restored to original version.")


# =====================================================
# 13. PREVIEW CLEANED DATA
# =====================================================

def preview_data():

    print("\n========== CLEANED DATA PREVIEW ==========")

    print(df.head(10))

    print("\nShape:", df.shape)

    print("\nMissing Values:")
    print(df.isnull().sum())

    print("\nDuplicate Rows:", df.duplicated().sum())

    print("\nData Types:")
    print(df.dtypes)

    print("\nStatistical Summary:")
    print(df.describe(include="all").T)


# =====================================================
# 14. EXPORT CLEANED DATASET
# =====================================================

def export_dataset():

    global df

    print("""
    1. Save as CSV
    2. Save as Excel
    """)

    choice = input("Select export format: ").strip()

    if choice not in ["1", "2"]:
        print("Invalid choice.")
        return

    if choice == "1":
        extension = ".csv"
    else:
        extension = ".xlsx"

    default_name = (
        file_path.stem + "_cleaned" + extension
    )

    root = tk.Tk()
    root.withdraw()

    output_file = filedialog.asksaveasfilename(
        title="Save Cleaned Dataset",
        initialdir=str(file_path.parent),
        initialfile=default_name,
        defaultextension=extension,
        filetypes=[
            ("CSV file", "*.csv"),
            ("Excel file", "*.xlsx")
        ]
    )

    root.destroy()

    if not output_file:
        print("Export cancelled.")
        return

    try:

        output_path = Path(output_file)

        if output_path.suffix.lower() == ".csv":
            df.to_csv(
                output_path,
                index=False,
                encoding="utf-8-sig"
            )

        elif output_path.suffix.lower() == ".xlsx":
            df.to_excel(
                output_path,
                index=False,
                engine="openpyxl"
            )

        else:
            print("Choose CSV or XLSX output.")
            return

        print("\nCleaned dataset saved successfully!")
        print("Location:", output_path)

        generate_report(output_path)

    except Exception as e:
        print("Export Error:", e)


# =====================================================
# 15. GENERATE CLEANING REPORT
# =====================================================

def generate_report(output_path):

    report_path = output_path.parent / (
        output_path.stem + "_cleaning_report.txt"
    )

    try:

        with open(report_path, "w", encoding="utf-8") as f:

            f.write("DATA CLEANING REPORT\n")
            f.write("=" * 45 + "\n")

            f.write(
                f"Date: {datetime.now()}\n"
            )

            f.write(
                f"Original file: {file_path.name}\n"
            )

            f.write(
                f"Original rows: {len(original_df)}\n"
            )

            f.write(
                f"Original columns: {len(original_df.columns)}\n"
            )

            f.write(
                f"Cleaned rows: {len(df)}\n"
            )

            f.write(
                f"Cleaned columns: {len(df.columns)}\n"
            )

            f.write(
                f"Missing values remaining: {df.isnull().sum().sum()}\n"
            )

            f.write(
                f"Duplicate rows remaining: {df.duplicated().sum()}\n"
            )

            f.write("\nCLEANING OPERATIONS\n")
            f.write("-" * 45 + "\n")

            for item in cleaning_log:
                f.write(item + "\n")

            f.write("\nFINAL DATA TYPES\n")
            f.write(str(df.dtypes))

            f.write("\n\nFINAL MISSING VALUES\n")
            f.write(str(df.isnull().sum()))

        print("Cleaning report saved:", report_path)

    except Exception as e:
        print("Report Error:", e)


# =====================================================
# 16. MAIN MENU
# =====================================================

def main():

    global df

    print("\n" + "=" * 55)
    print("       PYTHON DATA ANALYST - CLEANING TOOL")
    print("=" * 55)

    if not import_dataset():
        return

    while True:

        print("""
=======================================================
                 DATA CLEANING MENU
=======================================================

 1. Dataset Information
 2. Remove Duplicate Rows
 3. Handle Missing Values
 4. Standardize Column Names
 5. Text Cleaning
 6. Convert Data Types
 7. Drop Unwanted Columns
 8. Handle Outliers (IQR)
 9. Filter Rows
10. Remove Negative Values
11. Preview Cleaned Dataset
12. Reset Dataset
13. Export Cleaned Dataset
14. Exit

=======================================================
""")

        choice = input("Enter your choice: ").strip()

        if choice == "1":
            show_information()

        elif choice == "2":
            remove_duplicates()

        elif choice == "3":
            handle_missing_values()

        elif choice == "4":
            clean_column_names()

        elif choice == "5":
            clean_text()

        elif choice == "6":
            convert_data_types()

        elif choice == "7":
            drop_columns()

        elif choice == "8":
            handle_outliers()

        elif choice == "9":
            filter_rows()

        elif choice == "10":
            remove_negative_values()

        elif choice == "11":
            preview_data()

        elif choice == "12":
            reset_dataset()

        elif choice == "13":
            export_dataset()

        elif choice == "14":
            print("Thank you for using Data Cleaning Tool!")
            break

        else:
            print("Invalid choice. Try again.")


# =====================================================
# RUN PROGRAM
# =====================================================

if __name__ == "__main__":
    main()
