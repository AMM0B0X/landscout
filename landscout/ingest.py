"""Load a county appraisal export (CSV/XLSX/TXT) and normalize column names."""
from pathlib import Path

import pandas as pd


def load(path: str | Path, columns: dict) -> pd.DataFrame:
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
    elif ext == ".txt":
        df = pd.read_csv(path, sep=None, engine="python", dtype=str)  # sniff delimiter
    else:
        df = pd.read_csv(path, dtype=str, encoding_errors="replace")

    df.columns = [c.strip() for c in df.columns]
    missing = [src for src in columns.values() if src not in df.columns]
    if missing:
        raise SystemExit(
            f"These columns from config aren't in {path.name}: {missing}\n"
            f"Columns found: {list(df.columns)}\n"
            "Edit the `columns:` map in your config to match."
        )

    df = df.rename(columns={src: ours for ours, src in columns.items()})
    df = df[list(columns.keys())].copy()

    for col in ("acres", "land_value", "improvement_value"):
        df[col] = pd.to_numeric(
            df[col].str.replace(r"[,$]", "", regex=True), errors="coerce"
        ).fillna(0)
    df["deed_date"] = pd.to_datetime(df["deed_date"], errors="coerce")
    for col in ("owner_name", "mail_city", "mail_state", "exemptions"):
        df[col] = df[col].fillna("").str.upper().str.strip()
    return df
