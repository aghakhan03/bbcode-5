
# Branch Code Finder v5 — Performance + Highlight Edition

Features:
- Fast candidate filtering and matching
- Start Matching button (manual start)
- Live progress dashboard with counts and percent complete
- Ambiguous rows require manual confirmation via dropdown
- Unmatched rows are assigned NON-BANK fallback (BankCode=076, BranchCode=0001) if enabled
- Unmatched rows are highlighted in yellow in the downloadable Excel file (search_filled_v5.xlsx)
- Editable alias mappings and priority rule order in the sidebar

How to run locally:
1. pip install -r requirements.txt
2. streamlit run app.py
