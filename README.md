# Think-cell pipeline

## What it does
This Streamlit app provides a 2-step flow:

1) Upload a PPTX containing think-cell embedded charts
   - Extract embedded OLE xlsb payloads
   - Create Robust_OLE_Mapping.xlsx
   - Build a single consolidated Excel where each chart becomes an Excel Table
   - Download the Excel to edit

2) Upload the edited Excel
   - By default, the PPTX from step 1 becomes the template for output
   - Optionally upload a different template PPTX
   - Generate updated PPTX using think-cell CLI (ppttc.exe)
   - Download output PPTX

## Requirements
- Python 3.9+
- LibreOffice installed (soffice) for XLSB -> CSV conversion
- think-cell installed (ppttc.exe accessible) for final PPT generation

## Run
```bash
pip install -r requirements.txt
streamlit run app.py