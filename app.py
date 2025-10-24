
import streamlit as st
import pandas as pd
import re
from difflib import SequenceMatcher
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

st.set_page_config(page_title="Branch Code Finder — Priority Edition", page_icon="🏦", layout="centered")
st.title("🏦 Branch Code Finder — Priority Edition (v6 - Fixed)")
st.write("Search by Bank Code first, then select branch by priority keywords (editable). Outputs highlighted Excel for unmatched rows.")

DEFAULT_PRIORITY = "head office, city cad,city credit administration department,city rcad,city regional cad," \
"city regional credit administration department,city rhq,city r.h.q,city regional head quarter,city regional office,city main branch,city branch,city,"
DEFAULT_CITIES = [
    'karachi','lahore','islamabad','rawalpindi','faisalabad','peshawar','quetta','multan','gujranwala',
    'hyderabad','sialkot','sukkur','bahawalpur','sargodha','okara','bahawalnagar','nawabshah','mirpurkhas'
]

NON_BANK_CODE = "076"
NON_BRANCH_CODE = "0001"
OUTPUT_FILENAME = "branch_code_filled.xlsx"

def normalize(s):   
    if pd.isna(s):
        return ""
    s = str(s).lower()
    s = re.sub(r"[^0-9a-z]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def best_branch_by_priority(bank_code, branch_text, bank_df, priority_list, cities):
    s = normalize(branch_text)
    if not s:
        return None

    # exact normalized match
    exact = bank_df[bank_df['_bank_norm'] == s]
    if not exact.empty:
        return int(exact.sort_values('_bank_norm').index[0])

    # apply priority keywords in order
    for rule in priority_list:
        rule = rule.strip().lower()
        if rule == "city":
            # check known cities first
            for city in cities:
                if city in s:
                    found = bank_df[bank_df['_bank_norm'].str.contains(re.escape(city))]
                    if not found.empty:
                        return int(found.sort_values('_bank_norm').index[0])
        else:
            # literal rule match in branch name
            found = bank_df[bank_df['_bank_norm'].str.contains(re.escape(rule))]
            if not found.empty:
                return int(found.sort_values('_bank_norm').index[0])

    # fallback: partial contains or fuzzy
    contains = bank_df[bank_df['_bank_norm'].apply(lambda v: s in v or v in s)]
    if not contains.empty:
        return int(contains.sort_values('_bank_norm').index[0])

    # fuzzy similarity
    best_idx = None
    best_score = 0.0
    for idx, v in bank_df['_bank_norm'].items():
        if not v: continue
        score = SequenceMatcher(None, s, v).ratio()
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_score >= 0.55:
        return int(best_idx)
    return None

st.sidebar.header("Priority Settings (v6)")
priority_text = st.sidebar.text_area("Priority keywords (top → highest), use 'city' to check city list:", value=DEFAULT_PRIORITY)
priority_list = [p.strip() for p in priority_text.split(',') if p.strip()]

cities_text = st.sidebar.text_area("City list (comma-separated):", value=",".join(DEFAULT_CITIES))
cities = [c.strip().lower() for c in cities_text.split(',') if c.strip()]

st.sidebar.markdown('---')
st.sidebar.subheader("Options")
nonbank_fallback = st.sidebar.checkbox(f"Assign NON-BANK fallback (BankCode={NON_BANK_CODE},BranchCode={NON_BRANCH_CODE})", True)
show_progress_table = st.sidebar.checkbox("Show live progress table (slower)", True)

st.write("Upload your files and press Start Matching.")

bank_file = st.file_uploader("Upload Main File (BankBranches.xlsx)", type=["xlsx"])
search_file = st.file_uploader("Upload Search File (bank branches fill codes.xlsx / search.xlsx)", type=["xlsx"])

start = st.button("Start Matching")

if bank_file and search_file and start:
    try:
        bank_df = pd.read_excel(bank_file, dtype=str)
        search_df = pd.read_excel(search_file, dtype=str)
    except Exception as e:
        st.error(f"Error reading files: {e}")
        st.stop()

    # Validate columns
    for col in ['Bank Code','Branch Code','Bank Branch']:
        if col not in bank_df.columns:
            st.error(f"Main file must contain column: {col}")
            st.stop()
    if 'Bank Branch' not in search_df.columns or 'Bank Code' not in search_df.columns:
        st.error("Search file must contain columns: 'Bank Code' and 'Bank Branch'.")
        st.stop()

    # normalize master and create helper col
    bank_df = bank_df.copy()
    bank_df['Bank Code'] = bank_df['Bank Code'].astype(str).str.strip()
    bank_df['Branch Code'] = bank_df['Branch Code'].astype(str).str.strip()
    bank_df['_bank_norm'] = bank_df['Bank Branch'].apply(normalize)

    # ensure codes in search_df
    if 'Branch Code' not in search_df.columns:
        search_df['Branch Code'] = None
    search_df['Bank Code'] = search_df['Bank Code'].astype(str).str.strip()

    total = len(search_df)
    matched = 0
    unmatched = []
    progress = st.progress(0)
    status_box = st.empty()

    # optional live table container
    table_box = st.empty() if show_progress_table else None

    for i, row in search_df.iterrows():
        percent = int((i/total)*100)
        progress.progress(percent)
        status_box.markdown(f"**Processing row {i+1}/{total}** — Matched: **{matched}**, Unmatched so far: **{len(unmatched)}**")

        bank_code = str(row.get('Bank Code','')).strip()
        branch_text = row.get('Bank Branch','') if 'Bank Branch' in row else ''

        if not bank_code or bank_code.lower() == 'nan':
            # treat as unmatched / fallback
            if nonbank_fallback:
                search_df.at[i, 'Bank Code'] = NON_BANK_CODE
                search_df.at[i, 'Branch Code'] = NON_BRANCH_CODE
            unmatched.append(i)
            continue

        # filter master by bank code first (fast)
        same_bank = bank_df[bank_df['Bank Code'] == bank_code]
        if same_bank.empty:
            # no such bank code in master
            if nonbank_fallback:
                search_df.at[i, 'Bank Code'] = NON_BANK_CODE
                search_df.at[i, 'Branch Code'] = NON_BRANCH_CODE
            unmatched.append(i)
            continue

        # run priority selection among same_bank rows
        chosen = best_branch_by_priority(bank_code, branch_text, same_bank, priority_list, cities)
        if chosen is not None:
            # chosen is index in same_bank, but we need original index from bank_df
            # map chosen index back to bank_df index if necessary
            if chosen in bank_df.index:
                chosen_row = bank_df.loc[chosen]
            else:
                # try to find matching row in bank_df by normalized branch
                matching = same_bank[same_bank['_bank_norm'] == same_bank.loc[chosen,'_bank_norm']]
                if not matching.empty:
                    chosen_row = matching.iloc[0]
                else:
                    chosen_row = same_bank.iloc[0]
            search_df.at[i, 'Bank Code'] = chosen_row['Bank Code']
            search_df.at[i, 'Branch Code'] = chosen_row['Branch Code']
            matched += 1
        else:
            if nonbank_fallback:
                search_df.at[i, 'Bank Code'] = NON_BANK_CODE
                search_df.at[i, 'Branch Code'] = NON_BRANCH_CODE
            unmatched.append(i)

        # update live table optionally
        if table_box is not None:
            preview = search_df.head(30).copy()
            preview['_status'] = ''
            for idx in unmatched:
                if idx < 30:
                    preview.at[idx, '_status'] = 'UNMATCHED'
            table_box.dataframe(preview)

    progress.progress(100)
    status_box.markdown(f"**Done.** Processed {total} rows — Matched: **{matched}**, Unmatched: **{len(unmatched)}**")

    # prepare Excel and highlight unmatched rows in yellow
    out_bytes = BytesIO()
    search_df.to_excel(out_bytes, index=False, engine='openpyxl')
    out_bytes.seek(0)
    wb = load_workbook(filename=BytesIO(out_bytes.getvalue()))
    ws = wb.active
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    for r_idx in unmatched:
        excel_row = r_idx + 2
        if excel_row <= ws.max_row:
            for cell in ws[excel_row]:
                cell.fill = yellow

    final_stream = BytesIO()
    wb.save(final_stream)
    final_stream.seek(0)

    st.success('Processing complete. Download the file (unmatched rows highlighted in yellow).')
    st.download_button('📥 Download Filled Excel', data=final_stream, file_name=OUTPUT_FILENAME, mime='application/vnd.openxmlformats-officedocument-spreadsheetml.sheet')

elif bank_file and search_file and not start:
    st.info('Files uploaded. Adjust priority rules in sidebar, then press "Start Matching" to begin.')
else:
    st.info('Upload both files to start.')
