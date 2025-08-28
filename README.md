# CHECK MEASURE Cleaner (Streamlit)

This project contains a small Streamlit app to clean measurement files (Excel/CSV) by keeping the latest measurement per `POINTNUM`.

How to run

1. Create a virtual environment and activate it.
2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Run the Streamlit app:

```bash
streamlit run streamlit_app.py
```

Usage

- Upload an `.xlsx`, `.xls`, `.csv` or `.txt` file or enter a local file path.
- The app will parse `MEASUREDATE`, sort by `POINTNUM` + `MEASUREDATE`, drop duplicates by `POINTNUM` (keeping latest), and let you download the cleaned Excel file.

Notes

- If you prefer CLI usage, keep using `process.py` directly.
- If your CSV uses a non-UTF-8 encoding, the script attempts `latin1` as a fallback.
