from __future__ import annotations

import io
from pathlib import Path
from typing import Optional

import streamlit as st

from extraction import robust_ole_extract_from_pptx
from table_generator import consolidate_from_mapping
from ppt_update import generate_ppt_from_excel_tables, find_ppttc_exe
from utils import ensure_dir, new_workdir, safe_rmtree


APP_TITLE = "Think-cell: PPT → Tables Excel → Updated PPT"


def _bytes_download_button(label: str, data: bytes, filename: str, mime: str):
    st.download_button(
        label=label,
        data=data,
        file_name=filename,
        mime=mime,
        use_container_width=True,
    )


def main():
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.title(APP_TITLE)

    if "workdir" not in st.session_state:
        st.session_state.workdir = str(new_workdir("thinkcell_pipeline_"))

    workdir = Path(st.session_state.workdir)
    ensure_dir(workdir)

    # We persist the first uploaded PPT as default template for Step 2
    if "default_template_path" not in st.session_state:
        st.session_state.default_template_path = None  # type: ignore

    st.caption(f"Working folder: {workdir}")

    with st.expander("Advanced settings", expanded=False):
        soffice_path = st.text_input("LibreOffice soffice path (optional)", value="")
        reconvert = st.checkbox("Force reconvert XLSB→CSV every time", value=False)
        ppttc_path = st.text_input("think-cell ppttc.exe path (optional)", value="")
        st.write("If ppttc.exe is not provided, the app auto-detects common install paths.")

    st.divider()
    st.header("Step 1 — Upload PPTX and generate editable Excel tables")

    uploaded_ppt = st.file_uploader("Upload source PPTX (this will also become default template)", type=["pptx"])

    if uploaded_ppt:
        src_pptx_path = workdir / "source_input.pptx"
        src_pptx_path.write_bytes(uploaded_ppt.getvalue())

        # Save as default template by default
        default_template = workdir / "default_template.pptx"
        default_template.write_bytes(src_pptx_path.read_bytes())
        st.session_state.default_template_path = str(default_template)

        st.success("Source PPT uploaded and saved as default template for Step 2.")

        if st.button("🚀 Extract charts and build consolidated Excel", use_container_width=True):
            try:
                xlsb_dir, mapping_xlsx = robust_ole_extract_from_pptx(src_pptx_path, workdir=workdir)

                out_excel = workdir / "All_Thinkcell_Charts_Consolidated.xlsx"
                out_excel = consolidate_from_mapping(
                    mapping_xlsx=mapping_xlsx,
                    xlsb_folder=xlsb_dir,
                    output_xlsx=out_excel,
                    soffice_path=soffice_path.strip() or None,
                    reconvert_every_time=reconvert,
                )

                excel_bytes = out_excel.read_bytes()
                st.success("Excel generated successfully.")
                _bytes_download_button(
                    "⬇️ Download Excel (edit this and upload in Step 2)",
                    excel_bytes,
                    filename=out_excel.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

            except Exception as e:
                st.error(f"Failed in Step 1: {e}")

    st.divider()
    st.header("Step 2 — Upload edited Excel and generate updated PPTX")

    edited_excel = st.file_uploader("Upload edited consolidated Excel (.xlsx)", type=["xlsx"])

    template_override = st.file_uploader("Optional: Upload a different PPTX template (overrides default)", type=["pptx"])

    default_template_path: Optional[Path] = None
    if st.session_state.default_template_path:
        default_template_path = Path(st.session_state.default_template_path)

    template_info = "None"
    if template_override:
        template_info = "Override uploaded"
    elif default_template_path and default_template_path.exists():
        template_info = f"Using Step-1 PPT as default ({default_template_path.name})"
    st.info(f"Template status: {template_info}")

    if edited_excel:
        edited_excel_path = workdir / "edited_input.xlsx"
        edited_excel_path.write_bytes(edited_excel.getvalue())

        # Determine template to use
        if template_override:
            template_path = workdir / "template_override.pptx"
            template_path.write_bytes(template_override.getvalue())
        else:
            if not default_template_path or not default_template_path.exists():
                st.error("No default template found. Upload a template PPTX, or do Step 1 first.")
                return
            template_path = default_template_path

        # Determine ppttc.exe
        exe = ppttc_path.strip() or None
        auto = find_ppttc_exe(exe)
        if not auto:
            st.warning("ppttc.exe not found yet. Provide it in Advanced settings before generating PPT.")
        else:
            st.success(f"ppttc.exe detected: {auto}")

        if st.button("📤 Generate updated PPTX", use_container_width=True):
            try:
                output_pptx = workdir / "Updated_Output.pptx"
                ppt_path, json_path = generate_ppt_from_excel_tables(
                    edited_excel=edited_excel_path,
                    template_pptx=template_path,
                    output_pptx=output_pptx,
                    ppttc_exe=auto,
                )

                st.success("Updated PPT generated successfully.")

                _bytes_download_button(
                    "⬇️ Download updated PPTX",
                    ppt_path.read_bytes(),
                    filename=ppt_path.name,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )

                with st.expander("Download generated .ppttc JSON", expanded=False):
                    _bytes_download_button(
                        "⬇️ Download .ppttc",
                        json_path.read_bytes(),
                        filename=json_path.name,
                        mime="application/json",
                    )

            except Exception as e:
                st.error(f"Failed in Step 2: {e}")

    st.divider()
    with st.expander("Cleanup", expanded=False):
        if st.button("🧹 Delete temp working folder (reset session)"):
            safe_rmtree(workdir)
            st.session_state.workdir = str(new_workdir("thinkcell_pipeline_"))
            st.session_state.default_template_path = None
            st.success("Cleaned up and reset.")


if __name__ == "__main__":
    main()