# 📄 Voter PDF Extractor (COMELEC Parser)

App that extracts data from PDF files.

## 🚀 Features
- Batch PDF upload
- Extract voters list
- Normalize addresses (Purok format)
- Split names (Last, First, Middle, Suffix)
- Deduplication
- Export:
  - CSV
  - Excel (formatted)
  - MSSQL import script

## ▶️ Run Locally

```bash
pip install -r requirements.txt
streamlit run app.py