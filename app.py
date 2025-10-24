
import streamlit as st
import pandas as pd
import re
from difflib import SequenceMatcher
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

st.set_page_config(page_title="Branch Code Finder — Developed by Agha Hussain", page_icon="🏦", layout="centered")
st.title("🏦 Branch Code Finder — Developed by Agha Hussain (v5)")
st.write("v5: Fast matching, progress dashboard, manual resolve for ambiguous rows, and Excel highlights for unmatched rows. Use the sidebar to set rules and aliases. Click 'Start Matching' to begin.")

DEFAULT_CITIES = [
    'karachi','lahore','islamabad','rawalpindi','faisalabad','peshawar','quetta','multan','gujranwala',
    'hyderabad','sialkot','sukkur','bahawalpur','sargodha','okara','bahawalnagar','nawabshah','mirpurkhas'
]

# Default alias mapping (short=full) - editable in sidebar
DEFAULT_ALIASES = "ABL=Askari Bank\nHBL=Habib Bank\nUBL=United Bank\nMCB=MCB Bank\nBAFL=Bank Alfalah"

NON_BANK_CODE = "076"
NON_BRANCH_CODE = "0001"

def normalize(s):
    if pd.isna(s):
        return ""
    s = str(s).lower()
    s = re.sub(r"[\W_]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def parse_aliases(text):
    d = {}
    for line in text.splitlines():
        if '=' in line:
            short, full = line.split('=', 1)
            s = normalize(short)
            f = normalize(full)
            if s and f:
                d[s] = f
    return d

def apply_aliases_to_search(search_norm, aliases):
    for short, full in aliases.items():
        if short in search_norm.split():
            search_norm = re.sub(r'\b' + re.escape(short) + r'\b', full, search_norm)
    return search_norm

def compute_candidates_fast(search_val, bank_df, aliases, cities, rules):
    s_norm = normalize(search_val)
    if not s_norm:
        return None, []

    s_norm_alias = apply_aliases_to_search(s_norm, aliases)
    bank_tokens = s_norm_alias.split()[:3]

    candidate_mask = pd.Series(False, index=bank_df.index)
    for token in bank_tokens:
        if not token:
            continue
        candidate_mask |= bank_df['_bank_norm'].str.contains(re.escape(token))

    if candidate_mask.any():
        candidates = bank_df[candidate_mask].copy()
    else:
        candidates = bank_df.copy()

    candidates['_score'] = candidates['_bank_norm'].apply(lambda v: SequenceMatcher(None, s_norm_alias, v).ratio())
    candidates['_contains'] = candidates['_bank_norm'].apply(lambda v: (s_norm_alias in v) or (v in s_norm_alias))

    exact = candidates[candidates['_bank_norm'] == s_norm_alias]
    if not exact.empty:
        chosen_idx = int(exact.sort_values('_score', ascending=False).iloc[0].name)
        return chosen_idx, []

    if 'head office' in rules:
        if 'head office' in s_norm_alias or 'headoffice' in s_norm_alias:
            ho = candidates[candidates['_bank_norm'].str.contains('head') & candidates['_bank_norm'].str.contains('office')]
            if not ho.empty:
                chosen_idx = int(ho.sort_values('_score', ascending=False).iloc[0].name)
                return chosen_idx, []

    if 'city' in rules:
        for city in cities:
            if city in s_norm_alias:
                found = candidates[candidates['_bank_norm'].str.contains(city)]
                if not found.empty:
                    chosen_idx = int(found.sort_values('_score', ascending=False).iloc[0].name)
                    return chosen_idx, []

    contains = candidates[candidates['_contains']]
    if not contains.empty:
        sorted_contains = contains.sort_values('_score', ascending=False)
        top_scores = sorted_contains['_score'].head(3).tolist()
        if len(top_scores) >= 2 and abs(top_scores[0] - top_scores[1]) < 0.06:
            return None, sorted_contains.head(5).index.tolist()
        return int(sorted_contains.index[0]), []

    if not candidates.empty:
        best_idx = candidates['_score'].idxmax()
        best_score = candidates.at[best_idx, '_score']
        if best_score >= 0.55:
            sorted_scores = candidates.sort_values('_score', ascending=False)
            if len(sorted_scores) > 1 and (sorted_scores['_score'].iloc[0] - sorted_scores['_score'].iloc[1]) < 0.05:
                return None, sorted_scores.head(5).index.tolist()
            return int(best_idx), []
    return None, []

st.sidebar.header("Matching Options (v5)")
use_aliases = st.sidebar.checkbox("Use bank short-name aliases (editable)", True)
alias_text = st.sidebar.text_area("Aliases (one per line, short=full):", value=DEFAULT_ALIASES)
aliases = parse_aliases(alias_text) if use_aliases else {}

st.sidebar.markdown('---')
st.sidebar.subheader("Priority Rules Order (top = highest)")
rules_text = st.sidebar.text_area("Enter rules in desired order, comma separated. Options: head office, city, contains, fuzzy", value="head office, city, contains, fuzzy")
rules = [r.strip().lower().replace('-', ' ') for r in rules_text.split(',') if r.strip()]

st.sidebar.markdown('---')
st.sidebar.subheader("City list (editable)")
cities_text = st.sidebar.text_area("Comma-separated city list:", value=",".join(DEFAULT_CITIES))
cities = [c.strip().lower() for c in cities_text.split(',') if c.strip()]

st.sidebar.markdown('---')
st.sidebar.subheader("Performance options")
limit_candidates = st.sidebar.checkbox("Limit search to likely same-bank rows first (faster)", True)
st.sidebar.write("If no bank token is detected in a row, that row will be assigned NON-BANK fallback code if enabled.")

st.sidebar.markdown('---')
nonbank_fallback = st.sidebar.checkbox(f"Assign NON-BANK fallback when bank not identified (BankCode={NON_BANK_CODE},BranchCode={NON_BRANCH_CODE})", True)

st.write("")
st.write("Upload files and press **Start Matching** when ready.")

bank_file = st.file_uploader("Upload Main File (BankBranches.xlsx)", type=["xlsx"])
search_file = st.file_uploader("Upload Search File (search.xlsx)", type=["xlsx"])

start = st.button("Start Matching")

if bank_file and search_file and start:
    try:
        bank_df = pd.read_excel(bank_file)
        search_df = pd.read_excel(search_file)
    except Exception as e:
        st.error(f"Error reading uploaded files: {e}")
        st.stop()

    for col in ['Bank Branch','Bank Code','Branch Code']:
        if col not in bank_df.columns:
            st.error(f"Main file must contain column: {col}")
            st.stop()
    if 'Bank Branch' not in search_df.columns:
        st.error("Search file must contain 'Bank Branch' column.")
        st.stop()

    bank_df = bank_df.copy()
    bank_df['_bank_norm'] = bank_df['Bank Branch'].apply(normalize)
    bank_df.reset_index(inplace=True, drop=False)
    bank_df.set_index('index', inplace=True, drop=False)

    if 'Bank Code' not in search_df.columns:
        search_df['Bank Code'] = None
    if 'Branch Code' not in search_df.columns:
        search_df['Branch Code'] = None

    total = len(search_df)
    matched = 0
    ambiguous_map = {}
    unmatched = []

    progress_bar = st.progress(0)
    status_area = st.empty()

    for i, val in enumerate(search_df['Bank Branch']):
        percent = int((i/total)*100)
        progress_bar.progress(percent)
        status_area.markdown(f"**Processing row {i+1}/{total}** — Matched: **{matched}**, Ambiguous: **{len(ambiguous_map)}**, Unmatched so far: **{len(unmatched)}**")

        if pd.isna(val) or str(val).strip() == "":
            unmatched.append(i)
            continue
        if pd.notna(search_df.at[i, 'Bank Code']) and pd.notna(search_df.at[i, 'Branch Code']):
            matched += 1
            continue

        chosen, amb = compute_candidates_fast(val, bank_df, aliases, cities, rules)
        if chosen is not None:
            search_df.at[i, 'Bank Code'] = bank_df.at[chosen, 'Bank Code']
            search_df.at[i, 'Branch Code'] = bank_df.at[chosen, 'Branch Code']
            matched += 1
        elif amb:
            ambiguous_map[i] = amb
        else:
            if nonbank_fallback:
                search_df.at[i, 'Bank Code'] = NON_BANK_CODE
                search_df.at[i, 'Branch Code'] = NON_BRANCH_CODE
                unmatched.append(i)
            else:
                unmatched.append(i)

    progress_bar.progress(100)
    status_area.markdown(f"**Done.** Processed {total} rows — Matched: **{matched}**, Ambiguous: **{len(ambiguous_map)}**, Unmatched: **{len(unmatched)}**")

    if ambiguous_map:
        st.info("Some rows are ambiguous. Please select the correct branch for each:")
        user_selections = {}
        for row_idx, cand_idxs in ambiguous_map.items():
            st.write(f"**Row {row_idx+1}:** {search_df.at[row_idx, 'Bank Branch']}")
            opts = bank_df.loc[cand_idxs, ['Bank Branch','Bank Code','Branch Code']].reset_index()
            labels = opts.apply(lambda r: f"{r['Bank Branch']}  | BankCode:{r['Bank Code']} | BranchCode:{r['Branch Code']}", axis=1).tolist()
            sel = st.selectbox(f"Select match for row {row_idx+1}", options=labels, key=f"sel_{row_idx}")
            user_selections[row_idx] = opts.loc[labels.index(sel), 'index']

        if st.button("Confirm selections and apply all"):
            for r_idx, b_idx in user_selections.items():
                search_df.at[r_idx, 'Bank Code'] = bank_df.at[int(b_idx), 'Bank Code']
                search_df.at[r_idx, 'Branch Code'] = bank_df.at[int(b_idx), 'Branch Code']
            st.success("Selections applied.")

    st.subheader("Preview (first 30 rows)")
    preview = search_df.head(30).copy()
    preview['_status'] = ''
    for idx in unmatched:
        if idx < 30:
            preview.at[idx, '_status'] = 'UNMATCHED'
    for idx in ambiguous_map.keys():
        if idx < 30:
            preview.at[idx, '_status'] = 'AMBIGUOUS'
    st.dataframe(preview)

    towrite = BytesIO()
    search_df.to_excel(towrite, index=False, engine='openpyxl')
    towrite.seek(0)

    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill
    wb = load_workbook(filename=BytesIO(towrite.getvalue()))
    ws = wb.active
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    for r_idx in unmatched:
        excel_row = r_idx + 2
        for cell in ws[excel_row]:
            cell.fill = yellow

    out_stream = BytesIO()
    wb.save(out_stream)
    out_stream.seek(0)

    st.success('Processing complete — download the Excel file with highlights below. (Yellow = unmatched rows)')
    st.download_button('📥 Download Highlighted Excel', data=out_stream, file_name='search_filled_v5.xlsx', mime='application/vnd.openxmlformats-officedocument-spreadsheetml.sheet')

elif bank_file and search_file and not start:
    st.info('Files uploaded. Adjust aliases/rules in sidebar, then press "Start Matching" to begin.')
else:
    st.info('Upload both files to start.')
