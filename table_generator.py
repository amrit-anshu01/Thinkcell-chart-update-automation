from __future__ import annotations

import os
import re
import subprocess
from pathlib import Path
from typing import Optional, Set

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from utils import ensure_dir, find_executable


SHEET_NAME = "All_Charts"
BLANK_ROWS_BETWEEN_TABLES = 3


def coerce_excel_value(val):
    """
    Convert string numbers -> int/float so Excel stores them as numeric.
    Also supports:
      - commas: "1,234" -> 1234
      - parentheses negatives: "(123)" -> -123
      - percents: "12.5%" -> 0.125 with percentage number format
    Returns: (coerced_value, number_format_or_None)
    """
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None, None

    # Already numeric -> keep
    if isinstance(val, (int, float)):
        return val, None

    if not isinstance(val, str):
        return val, None

    s = val.strip()
    if s == "":
        return None, None

    # Handle percent strings
    if s.endswith("%"):
        raw = s[:-1].strip()
        neg = False
        if raw.startswith("(") and raw.endswith(")"):
            neg = True
            raw = raw[1:-1].strip()

        raw = raw.replace(",", "")
        try:
            num = float(raw)
            if neg:
                num = -num
            # Excel percentage value is fractional: 12.5% -> 0.125
            return num / 100.0, "0.00%"
        except ValueError:
            return val, None

    # Handle parentheses negatives
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()

    # Remove thousand separators and spaces
    s2 = s.replace(",", "").replace(" ", "")

    # Pure numeric?
    if re.fullmatch(r"[-+]?\d+(\.\d+)?", s2):
        # int if no decimal point, else float
        num = float(s2)
        if neg:
            num = -num
        if "." not in s2:
            return int(num), None
        return num, None

    return val, None


def sanitize_excel_table_name(name: str) -> str:
    n = (name or "").strip()
    n = re.sub(r"\s+", "_", n)
    n = re.sub(r"[^A-Za-z0-9_]", "_", n)

    if not n or re.match(r"^[0-9]", n):
        n = f"T_{n}"

    if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n):
        n = f"T_{n}"

    return (n or "T_Chart")[:200]


def _trim_df(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    df = df.replace(r"^\s*$", pd.NA, regex=True)
    df = df.dropna(how="all")
    df = df.dropna(axis=1, how="all")
    return df.reset_index(drop=True)


def _promote_first_text_row_to_header(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    df = df.replace(r"^\s*$", pd.NA, regex=True)

    header_idx = None
    for i in range(len(df)):
        row_vals = df.iloc[i].tolist()
        text_cells = sum(1 for v in row_vals if isinstance(v, str) and v.strip() != "")
        if text_cells >= 2:
            header_idx = i
            break

    if header_idx is None:
        return df.reset_index(drop=True)

    header = df.iloc[header_idx].fillna("").astype(str).str.strip()
    df2 = df.iloc[header_idx + 1 :].copy()
    df2.columns = header.tolist()
    df2 = df2.loc[:, [c for c in df2.columns if str(c).strip() != ""]]
    return df2.reset_index(drop=True)


def _detect_soffice() -> Optional[str]:
    # Windows common
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    exe = find_executable(candidates)
    if exe:
        return exe

    # Linux common
    for c in ["/usr/bin/soffice", "/snap/bin/libreoffice", "/usr/bin/libreoffice"]:
        if os.path.isfile(c):
            return c

    return None


def _convert_xlsb_to_csv(
    xlsb_path: Path,
    csv_temp_dir: Path,
    soffice_path: Optional[str] = None,
    reconvert_every_time: bool = False,
) -> Path:
    soffice = soffice_path or _detect_soffice()
    if not soffice or not os.path.isfile(soffice):
        raise FileNotFoundError(
            "LibreOffice soffice not found. Install LibreOffice or provide soffice_path."
        )

    ensure_dir(csv_temp_dir)

    base = xlsb_path.stem
    out_csv = csv_temp_dir / f"{base}.csv"
    if out_csv.exists() and not reconvert_every_time:
        return out_csv

    cmd = [
        soffice,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nolockcheck",
        "--norestore",
        "--convert-to",
        "csv",
        "--outdir",
        str(csv_temp_dir),
        str(xlsb_path),
    ]

    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(
            f"LibreOffice conversion failed for: {xlsb_path}\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
        )

    if not out_csv.exists():
        csv_files = [p for p in csv_temp_dir.iterdir() if p.suffix.lower() == ".csv"]
        if not csv_files:
            raise RuntimeError(f"Conversion produced no CSV for: {xlsb_path}")
        out_csv = max(csv_files, key=lambda p: p.stat().st_mtime)

    return out_csv


def read_xlsb_as_dataframe(
    xlsb_path: Path,
    csv_temp_dir: Path,
    soffice_path: Optional[str] = None,
    reconvert_every_time: bool = False,
) -> pd.DataFrame:
    csv_path = _convert_xlsb_to_csv(
        xlsb_path=xlsb_path,
        csv_temp_dir=csv_temp_dir,
        soffice_path=soffice_path,
        reconvert_every_time=reconvert_every_time,
    )

    read_errors = []
    for enc in ("utf-8-sig", "utf-16", "cp1252"):
        try:
            df = pd.read_csv(str(csv_path), encoding=enc, header=None)
            df = _trim_df(df)
            df = _promote_first_text_row_to_header(df)
            df = _trim_df(df)
            return df
        except Exception as e:
            read_errors.append((enc, str(e)))

    try:
        df = pd.read_csv(str(csv_path), engine="python", header=None)
        df = _trim_df(df)
        df = _promote_first_text_row_to_header(df)
        df = _trim_df(df)
        return df
    except Exception as e:
        msg = "Failed reading CSV produced from XLSB.\nTried encodings:\n"
        msg += "\n".join([f"  - {enc}: {err}" for enc, err in read_errors])
        msg += f"\nFinal error: {e}\nCSV Path: {csv_path}"
        raise RuntimeError(msg)


def add_df_as_excel_table(ws, df: pd.DataFrame, start_row: int, table_name: str) -> int:
    if df is None or df.empty:
        df = pd.DataFrame({"Info": ["No readable data"]})

    ncols = max(1, df.shape[1])
    nrows = df.shape[0] + 1  # header row
    start_col = 1

    end_row = start_row + nrows - 1
    end_col = start_col + ncols - 1

    # headers
    for c_idx, col in enumerate(df.columns.tolist(), start=start_col):
        ws.cell(row=start_row, column=c_idx, value=str(col))

    # data
    for r_offset, row_vals in enumerate(df.itertuples(index=False, name=None), start=1):
        for c_offset, val in enumerate(row_vals, start=0):
            v, fmt = coerce_excel_value(val)

            cell = ws.cell(
                row=start_row + r_offset,
                column=start_col + c_offset,
                value=v
            )
            if fmt:
                cell.number_format = fmt

    table_ref = f"A{start_row}:{get_column_letter(end_col)}{end_row}"
    tab = Table(displayName=table_name, ref=table_ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tab)
    return end_row


def consolidate_from_mapping(
    mapping_xlsx: Path,
    xlsb_folder: Path,
    output_xlsx: Path,
    soffice_path: Optional[str] = None,
    reconvert_every_time: bool = False,
) -> Path:
    mapping_xlsx = Path(mapping_xlsx)
    xlsb_folder = Path(xlsb_folder)
    output_xlsx = Path(output_xlsx)

    df_map = pd.read_excel(str(mapping_xlsx))
    df_map = df_map[df_map["Extracted Excel File"].ne("Extraction Failed")].copy()
    if df_map.empty:
        raise ValueError("No successful extracted files found in the mapping.")

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    used_table_names: Set[str] = set()
    current_row = 1

    csv_temp_dir = ensure_dir(xlsb_folder / "_csv_temp")

    for _, r in df_map.iterrows():
        chart_name = str(r.get("Thinkcell Chart Names", "")).strip() or "Unmapped"
        xlsb_file = str(r.get("Extracted Excel File", "")).strip()
        if not xlsb_file:
            continue

        xlsb_path = xlsb_folder / xlsb_file
        if not xlsb_path.is_file():
            continue

        try:
            df_chart = read_xlsb_as_dataframe(
                xlsb_path=xlsb_path,
                csv_temp_dir=csv_temp_dir,
                soffice_path=soffice_path,
                reconvert_every_time=reconvert_every_time,
            )
        except Exception as e:
            df_chart = pd.DataFrame({"Info": [f"Failed reading {xlsb_file}: {e}"]})

        if df_chart is None or df_chart.empty:
            df_chart = pd.DataFrame({"Info": [f"No readable data from {xlsb_file}"]})

        base = sanitize_excel_table_name(chart_name)
        tname = base
        k = 1
        while tname in used_table_names:
            tname = f"{base}_{k}"
            k += 1
        used_table_names.add(tname)

        end_row = add_df_as_excel_table(ws, df_chart, current_row, tname)
        current_row = end_row + BLANK_ROWS_BETWEEN_TABLES

    ensure_dir(output_xlsx.parent)
    wb.save(str(output_xlsx))
    return output_xlsx