
Branch Code Finder v6 (Fixed)

This package contains a Streamlit web app and a simple CLI script to match Bank Code and Branch Code
using priority keywords. Unmatched rows get a NON-BANK fallback and are highlighted in the output Excel.

How to run (local):
1. Install requirements:
   pip install -r requirements.txt
2. Start the web app:
   streamlit run app.py
3. Or run CLI:
   python branch_finder.py

Output file name: branch_code_filled.xlsx
