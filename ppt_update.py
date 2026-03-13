from __future__ import annotations

import json
import os
import subprocess
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook

from utils import find_executable


def wait_for_file_release(path: Path, timeout: int = 10) -> bool:
    for _ in range(timeout):
        try:
            with open(path, "rb"):
                return True
        except PermissionError:
            time.sleep(1)
    return False


def read_excel_tables(xlsx_path: Path) -> Dict[str, pd.DataFrame]:
    wb = load_workbook(str(xlsx_path), data_only=True, read_only=False)
    tables_dict: Dict[str, pd.DataFrame] = {}

    for ws in wb.worksheets:
        for tb in ws._tables.values():
            ref = tb.ref
            data = ws[ref]
            rows = []
            for row in data:
                parsed_row = []
                for cell in row:
                    if cell.number_format and "%" in cell.number_format and isinstance(cell.value, (int, float)):
                        parsed_row.append(f"{round(cell.value * 100, 2)}%")
                    else:
                        parsed_row.append(cell.value)
                rows.append(parsed_row)

            if not rows or not rows[0]:
                continue

            headers = rows[0]
            values = rows[1:]
            df = pd.DataFrame(values, columns=headers)
            if df.shape[1] < 2:
                continue

            tables_dict[tb.displayName] = df

    return tables_dict


def parse_cell(val: Any) -> Optional[Dict[str, Any]]:
    if pd.isna(val):
        return None
    if isinstance(val, str) and val.strip().endswith("%"):
        try:
            return {"percentage": float(val.strip().replace("%", ""))}
        except ValueError:
            return {"string": val}
    if isinstance(val, (int, float)):
        return {"number": float(val)}
    return {"string": str(val)}


def parse_header(val: Any) -> Dict[str, Any]:
    return {"string": "" if pd.isna(val) else str(val)}


def dataframe_to_tc_table(df: pd.DataFrame) -> List[List[Optional[Dict[str, Any]]]]:
    if df.shape[1] < 2:
        return []
    cols = list(df.columns)
    header_row = [None] + [parse_header(c) for c in cols[1:]]
    data_rows = []
    for _, row in df.iterrows():
        label = row.iloc[0]
        values = [parse_cell(row[c]) for c in cols[1:]]
        data_rows.append([{"string": str(label)}] + values)
    return [header_row] + data_rows


def build_ppttc_json(template_path: Path, tables: Dict[str, pd.DataFrame]) -> List[Dict[str, Any]]:
    data_entries = []
    for name, df in tables.items():
        table = dataframe_to_tc_table(df)
        if table:
            data_entries.append({"name": name, "table": table})
    return [{"template": str(template_path), "data": data_entries}]


def find_ppttc_exe(user_path: Optional[str] = None) -> Optional[str]:
    candidates = []
    if user_path:
        candidates.append(user_path)

    candidates += [
        r"C:\Program Files (x86)\think-cell\ppttc.exe",
        r"C:\Program Files\think-cell\ppttc.exe",
        os.path.join(os.getcwd(), "ppttc.exe"),
    ]
    return find_executable(candidates)


def run_ppttc_cli(ppttc_exe_path: str, ppttc_json_path: Path, output_pptx: Path) -> Tuple[bool, str]:
    cmd = [ppttc_exe_path, str(ppttc_json_path), "-o", str(output_pptx)]
    try:
        result = subprocess.run(cmd, check=True, capture_output=True, text=True)
        return True, result.stdout
    except subprocess.CalledProcessError as e:
        return False, e.stderr or "Unknown error"
    except FileNotFoundError:
        return False, f"Executable not found: {ppttc_exe_path}"


def generate_ppt_from_excel_tables(
    edited_excel: Path,
    template_pptx: Path,
    output_pptx: Path,
    ppttc_exe: Optional[str] = None,
) -> Tuple[Path, Path]:
    if not edited_excel.is_file():
        raise FileNotFoundError(f"Edited Excel not found: {edited_excel}")
    if not template_pptx.is_file():
        raise FileNotFoundError(f"Template PPTX not found: {template_pptx}")

    exe = ppttc_exe or find_ppttc_exe()
    if not exe:
        raise FileNotFoundError("ppttc.exe not found. Provide it in UI or install think-cell.")

    tables = read_excel_tables(edited_excel)
    if not tables:
        raise ValueError("No Excel Tables found. Ensure tables exist (Insert > Table) with names.")

    payload = build_ppttc_json(template_pptx, tables)
    ppttc_json_path = output_pptx.with_suffix(".ppttc")

    ppttc_json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    ok, msg = run_ppttc_cli(exe, ppttc_json_path, output_pptx)
    if not ok:
        raise RuntimeError(f"think-cell CLI failed:\n{msg}")

    wait_for_file_release(output_pptx, timeout=10)
    return output_pptx, ppttc_json_path