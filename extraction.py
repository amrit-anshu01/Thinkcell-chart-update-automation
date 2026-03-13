from __future__ import annotations

import logging
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import List, Tuple

import olefile
import pandas as pd


LOGGER = logging.getLogger("thinkcell.extraction")


def _setup_logger(log_path: Path) -> None:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=str(log_path),
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def convert_pptx_to_zip(pptx_path: Path, zip_path: Path) -> Path:
    shutil.copy(str(pptx_path), str(zip_path))
    return zip_path


def extract_all_xlsb_from_ole(bin_file_path: Path, output_base_path: Path) -> List[Path]:
    """
    Extract OLE streams that look like Excel payloads (Package/Workbook)
    and write as:
      {output_base_path}_1.xlsb, {output_base_path}_2.xlsb, ...

    Returns list of extracted xlsb paths.
    """
    extracted_files: List[Path] = []

    try:
        if not olefile.isOleFile(str(bin_file_path)):
            LOGGER.warning("Not an OLE file: %s", bin_file_path)
            return extracted_files

        ole = olefile.OleFileIO(str(bin_file_path))
        xlsb_like_streams = []

        for name in ole.listdir():
            if name and name[-1] in ["Package", "Workbook"]:
                xlsb_like_streams.append(name)

        if not xlsb_like_streams:
            LOGGER.warning("No Excel Workbook streams found in %s", bin_file_path)
            ole.close()
            return extracted_files

        for idx, stream_name in enumerate(xlsb_like_streams, start=1):
            try:
                stream = ole.openstream(stream_name)
                data = stream.read()
                out = Path(f"{output_base_path}_{idx}.xlsb")
                out.parent.mkdir(parents=True, exist_ok=True)
                out.write_bytes(data)
                extracted_files.append(out)
                LOGGER.info("Extracted stream '%s' -> %s", "/".join(stream_name), out)
            except Exception as inner_e:
                LOGGER.error("Failed extracting stream %s in %s -> %s", stream_name, bin_file_path, inner_e)
                continue

        ole.close()
        return extracted_files

    except Exception as e:
        LOGGER.error("Error extracting from OLE: %s -> %s", bin_file_path, e)
        return extracted_files


def extract_thinkcell_chart_names_from_bin(bin_file_path: Path) -> List[str]:
    """
    Extract think-cell chart names:
      <m_strName>...</m_strName>
    Return unique names in stable occurrence order.
    """
    try:
        binary_data = bin_file_path.read_bytes()
        text = binary_data.decode("utf-8", errors="ignore")
        names = re.findall(r"<m_strName>(.*?)</m_strName>", text)

        seen = set()
        ordered_unique = []
        for n in names:
            n = (n or "").strip()
            if n and n not in seen:
                seen.add(n)
                ordered_unique.append(n)
        return ordered_unique

    except Exception as e:
        LOGGER.error("Error extracting chart names from %s -> %s", bin_file_path, e)
        return []


def robust_ole_extract_from_pptx(
    pptx_path: Path,
    workdir: Path,
) -> Tuple[Path, Path]:
    """
    Unzips pptx, extracts embedded OLE xlsb payloads, creates mapping Excel.

    Returns:
      (xlsb_output_dir, mapping_excel_path)
    """
    _setup_logger(workdir / "ole_extraction.log")

    pptx_path = Path(pptx_path)
    if not pptx_path.exists():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")

    zip_path = workdir / f"{pptx_path.stem}.zip"
    extract_dir = workdir / f"{pptx_path.stem}_unzipped"
    xlsb_output_dir = workdir / "OLE_Extracted_XLSB"
    xlsb_output_dir.mkdir(parents=True, exist_ok=True)

    convert_pptx_to_zip(pptx_path, zip_path)

    with zipfile.ZipFile(str(zip_path), "r") as z:
        z.extractall(str(extract_dir))

    embeddings_dir = extract_dir / "ppt" / "embeddings"
    slide_rels_dir = extract_dir / "ppt" / "slides" / "_rels"

    if not slide_rels_dir.is_dir():
        raise FileNotFoundError(f"Slide relationships folder not found: {slide_rels_dir}")
    if not embeddings_dir.is_dir():
        raise FileNotFoundError(f"Embeddings folder not found: {embeddings_dir}")

    mappings = []

    for rel_file in sorted(slide_rels_dir.iterdir()):
        if not (rel_file.name.startswith("slide") and rel_file.name.endswith(".xml.rels")):
            continue

        slide_number = int(rel_file.name.replace("slide", "").replace(".xml.rels", ""))
        rel_tree = ET.parse(str(rel_file))
        rel_root = rel_tree.getroot()

        for rel in rel_root.findall(".//"):
            rId = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")

            if "../embeddings/" in target and target.endswith(".bin"):
                bin_filename = os.path.basename(target)
                bin_path = embeddings_dir / bin_filename

                output_base_name = f"Slide{slide_number}_{bin_filename.replace('.bin', '')}"
                output_base = xlsb_output_dir / output_base_name

                extracted_files = extract_all_xlsb_from_ole(bin_path, output_base)
                chart_names = extract_thinkcell_chart_names_from_bin(bin_path)

                if extracted_files:
                    for i, file_path in enumerate(extracted_files):
                        chart_name_field = chart_names[i] if i < len(chart_names) else "Unmapped"
                        mappings.append(
                            {
                                "Slide Number": slide_number,
                                "Relationship ID": rId,
                                "Embedded BIN File": bin_filename,
                                "Extracted Excel File": file_path.name,
                                "Thinkcell Chart Names": chart_name_field,
                            }
                        )
                else:
                    mappings.append(
                        {
                            "Slide Number": slide_number,
                            "Relationship ID": rId,
                            "Embedded BIN File": bin_filename,
                            "Extracted Excel File": "Extraction Failed",
                            "Thinkcell Chart Names": "None Found" if not chart_names else ", ".join(chart_names),
                        }
                    )

    df = pd.DataFrame(mappings)
    mapping_excel_path = workdir / "Robust_OLE_Mapping.xlsx"
    df.to_excel(str(mapping_excel_path), index=False)

    LOGGER.info("OLE extraction mapping created: %s", mapping_excel_path)
    return xlsb_output_dir, mapping_excel_path