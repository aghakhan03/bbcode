
import pandas as pd
import re
from difflib import SequenceMatcher
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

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
    exact = bank_df[bank_df['_bank_norm'] == s]
    if not exact.empty:
        return exact.index[0]
    for rule in priority_list:
        rule = rule.strip().lower()
        if rule == 'city':
            for city in cities:
                if city in s:
                    found = bank_df[bank_df['_bank_norm'].str.contains(city)]
                    if not found.empty:
                        return found.index[0]
        else:
            found = bank_df[bank_df['_bank_norm'].str.contains(re.escape(rule))]
            if not found.empty:
                return found.index[0]
    contains = bank_df[bank_df['_bank_norm'].apply(lambda v: s in v or v in s)]
    if not contains.empty:
        return contains.index[0]
    best_idx = None
    best_score = 0.0
    for idx, v in bank_df['_bank_norm'].items():
        if not v: continue
        score = SequenceMatcher(None, s, v).ratio()
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_score >= 0.55:
        return best_idx
    return None

def run_cli(master_path='BankBranches.xlsx', search_path='bank branches fill codes.xlsx', output='branch_code_filled.xlsx'):
    bank_df = pd.read_excel(master_path, dtype=str)
    search_df = pd.read_excel(search_path, dtype=str)
    bank_df['_bank_norm'] = bank_df['Bank Branch'].apply(normalize)
    if 'Branch Code' not in search_df.columns:
        search_df['Branch Code'] = None
    priority_list = ['head office','city','cad','rcad','main']
    cities = ['karachi','lahore','islamabad','rawalpindi','faisalabad']
    unmatched = []
    for i, row in search_df.iterrows():
        bank_code = str(row.get('Bank Code','')).strip()
        branch_text = row.get('Bank Branch','')
        if not bank_code or bank_code.lower()=='nan':
            search_df.at[i,'Bank Code']='076'
            search_df.at[i,'Branch Code']='0001'
            unmatched.append(i)
            continue
        same_bank = bank_df[bank_df['Bank Code']==bank_code]
        if same_bank.empty:
            search_df.at[i,'Bank Code']='076'
            search_df.at[i,'Branch Code']='0001'
            unmatched.append(i)
            continue
        chosen = best_branch_by_priority(bank_code, branch_text, same_bank, priority_list, cities)
        if chosen is not None:
            chosen_row = bank_df.loc[chosen]
            search_df.at[i,'Bank Code']=chosen_row['Bank Code']
            search_df.at[i,'Branch Code']=chosen_row['Branch Code']
        else:
            search_df.at[i,'Bank Code']='076'
            search_df.at[i,'Branch Code']='0001'
            unmatched.append(i)
    search_df.to_excel(output, index=False, engine='openpyxl')
    wb = load_workbook(output)
    ws = wb.active
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    for r_idx in unmatched:
        excel_row = r_idx + 2
        for cell in ws[excel_row]:
            cell.fill = yellow
    wb.save(output)
    print(f'Done. Output saved to {output}. Unmatched rows: {len(unmatched)}')

if __name__ == '__main__':
    run_cli()
