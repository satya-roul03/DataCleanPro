from __future__ import annotations
from pathlib import Path
from datetime import datetime
import re
import numpy as np
import pandas as pd

SUPPORTED = {".csv", ".xlsx", ".xls"}

def load_dataset(path, sheet_name=None, encoding="utf-8-sig"):
    path = Path(path)
    if path.suffix.lower() not in SUPPORTED:
        raise ValueError("Supported formats: CSV, XLSX and XLS.")
    if path.suffix.lower() == ".csv":
        try:
            return pd.read_csv(path, encoding=encoding, low_memory=False)
        except UnicodeDecodeError:
            return pd.read_csv(path, encoding="latin1", low_memory=False)
    return pd.read_excel(path, sheet_name=sheet_name or 0)

def excel_sheets(path):
    if Path(path).suffix.lower() in {".xlsx", ".xls"}:
        return pd.ExcelFile(path).sheet_names
    return []

def profile_data(df):
    rows, cols = df.shape
    missing = df.isna().sum()
    duplicate_count = int(df.duplicated().sum())
    memory_mb = float(df.memory_usage(deep=True).sum() / (1024**2))
    summary = pd.DataFrame({
        "column": df.columns.astype(str),
        "dtype": [str(x) for x in df.dtypes],
        "missing": [int(missing[c]) for c in df.columns],
        "missing_%": [round(float(missing[c]) / max(rows, 1) * 100, 2) for c in df.columns],
        "unique": [int(df[c].nunique(dropna=True)) for c in df.columns],
    })
    return {
        "rows": rows, "columns": cols, "missing": int(missing.sum()),
        "duplicates": duplicate_count, "memory_mb": round(memory_mb, 2),
        "summary": summary
    }

def standardize_column_names(df):
    out = df.copy()
    names, counts = [], {}
    for col in out.columns:
        name = re.sub(r"[^\w]+", "_", str(col).strip().lower())
        name = re.sub(r"_+", "_", name).strip("_") or "column"
        counts[name] = counts.get(name, 0) + 1
        if counts[name] > 1:
            name = f"{name}_{counts[name]}"
        names.append(name)
    out.columns = names
    return out

def clean_text(df, columns, operation):
    out = df.copy()
    for col in columns:
        s = out[col].astype("string")
        if operation == "Trim whitespace":
            out[col] = s.str.strip()
        elif operation == "Collapse repeated spaces":
            out[col] = s.str.replace(r"\s+", " ", regex=True).str.strip()
        elif operation == "Lowercase":
            out[col] = s.str.lower()
        elif operation == "Uppercase":
            out[col] = s.str.upper()
        elif operation == "Title case":
            out[col] = s.str.title()
    return out

def clean_missing(df, columns, method, custom_value=None):
    out = df.copy()
    for col in columns:
        if method == "Drop rows":
            out = out.dropna(subset=[col])
        elif method == "Drop column":
            out = out.drop(columns=[col])
        elif method == "Mean":
            if pd.api.types.is_numeric_dtype(out[col]):
                out[col] = out[col].fillna(out[col].mean())
        elif method == "Median":
            if pd.api.types.is_numeric_dtype(out[col]):
                out[col] = out[col].fillna(out[col].median())
        elif method == "Mode":
            mode = out[col].mode(dropna=True)
            if not mode.empty:
                out[col] = out[col].fillna(mode.iloc[0])
        elif method == "Custom value":
            out[col] = out[col].fillna(custom_value)
        elif method == "Median for numeric / mode for text":
            if pd.api.types.is_numeric_dtype(out[col]):
                med = out[col].median()
                if pd.notna(med):
                    out[col] = out[col].fillna(med)
            else:
                mode = out[col].mode(dropna=True)
                if not mode.empty:
                    out[col] = out[col].fillna(mode.iloc[0])
    return out

def convert_column(df, column, target):
    out = df.copy()
    if target == "Integer":
        out[column] = pd.to_numeric(out[column], errors="coerce").astype("Int64")
    elif target == "Float":
        out[column] = pd.to_numeric(out[column], errors="coerce")
    elif target == "Text":
        out[column] = out[column].astype("string")
    elif target == "Datetime":
        out[column] = pd.to_datetime(out[column], errors="coerce")
    elif target == "Boolean":
        mapping = {"true": True, "false": False, "yes": True, "no": False,
                   "1": True, "0": False, "y": True, "n": False}
        out[column] = out[column].astype("string").str.strip().str.lower().map(mapping)
    return out

def apply_outliers(df, column, method="Cap using IQR"):
    out = df.copy()
    values = pd.to_numeric(out[column], errors="coerce")
    q1, q3 = values.quantile(.25), values.quantile(.75)
    iqr = q3 - q1
    low, high = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    mask = (values < low) | (values > high)
    count = int(mask.sum())
    if method == "Remove outlier rows":
        out = out.loc[~mask].copy()
    elif method == "Cap using IQR":
        out[column] = values.clip(low, high)
    return out, count, low, high

def automatic_suggestions(df):
    suggestions = []
    dup = int(df.duplicated().sum())
    if dup:
        suggestions.append(f"{dup:,} exact duplicate rows detected. Review and consider removing them.")
    miss = df.isna().sum()
    for col, count in miss[miss > 0].items():
        suggestions.append(f"'{col}' has {int(count):,} missing values ({count / max(len(df),1):.1%}). Choose an appropriate fill/drop strategy.")
    for col in df.select_dtypes(include="object").columns:
        if df[col].dropna().empty:
            continue
        trimmed = df[col].dropna().astype(str)
        if (trimmed != trimmed.str.strip()).any():
            suggestions.append(f"'{col}' contains leading/trailing whitespace.")
    for col in df.select_dtypes(include="number").columns:
        vals = df[col].dropna()
        if len(vals) >= 4:
            q1, q3 = vals.quantile(.25), vals.quantile(.75)
            iqr = q3-q1
            count = int(((vals < q1-1.5*iqr) | (vals > q3+1.5*iqr)).sum())
            if count:
                suggestions.append(f"'{col}' has {count:,} potential IQR outliers. These may be valid observations; inspect before changing.")
    if not suggestions:
        suggestions.append("No common cleaning issues were detected by the basic checks.")
    return suggestions

def validate_columns(df, email_columns=None, phone_columns=None, date_columns=None):
    results = []
    email_columns = email_columns or []
    phone_columns = phone_columns or []
    date_columns = date_columns or []
    email_re = re.compile(r"^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$")
    for col in email_columns:
        s = df[col].dropna().astype(str).str.strip()
        invalid = int((~s.map(lambda x: bool(email_re.match(x)))).sum())
        results.append({"column": col, "rule": "Email format", "checked": len(s), "invalid": invalid})
    for col in phone_columns:
        s = df[col].dropna().astype(str)
        digits = s.str.replace(r"\D", "", regex=True)
        invalid = int((~digits.str.len().between(7, 15)).sum())
        results.append({"column": col, "rule": "Phone length (7–15 digits)", "checked": len(s), "invalid": invalid})
    for col in date_columns:
        s = df[col].dropna()
        parsed = pd.to_datetime(s, errors="coerce")
        results.append({"column": col, "rule": "Parseable date", "checked": len(s), "invalid": int(parsed.isna().sum())})
    return pd.DataFrame(results, columns=["column", "rule", "checked", "invalid"])

def save_dataset(df, output_path):
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".csv":
        df.to_csv(path, index=False, encoding="utf-8-sig")
    elif path.suffix.lower() == ".xlsx":
        df.to_excel(path, index=False, engine="openpyxl")
    else:
        raise ValueError("Output must be .csv or .xlsx")
    return path

def make_report(original, cleaned, actions, output_path):
    p = Path(output_path)
    prof0, prof1 = profile_data(original), profile_data(cleaned)
    report = [
        "DATACLEANER PRO - DATA CLEANING REPORT",
        "=" * 48,
        f"Generated: {datetime.now().isoformat(timespec='seconds')}",
        f"Original shape: {original.shape[0]:,} rows x {original.shape[1]:,} columns",
        f"Cleaned shape: {cleaned.shape[0]:,} rows x {cleaned.shape[1]:,} columns",
        f"Missing cells: {prof0['missing']:,} -> {prof1['missing']:,}",
        f"Duplicate rows: {prof0['duplicates']:,} -> {prof1['duplicates']:,}",
        "",
        "ACTIONS",
        "-" * 48,
    ]
    report += [f"- {a}" for a in actions] or ["- No cleaning actions recorded."]
    report += ["", "FINAL COLUMN PROFILE", "-" * 48, prof1["summary"].to_string(index=False)]
    report_path = p.with_name(p.stem + "_cleaning_report.txt")
    report_path.write_text("\n".join(report), encoding="utf-8")
    return report_path
