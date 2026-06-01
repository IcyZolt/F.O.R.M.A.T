import sys
import os
import pandas as pd

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'cure')))

import helper_methods as helper
import raw_to_df as rtd


_college_order = {c: i for i, c in enumerate(helper.college_list)}
_sort_df = rtd.clean_df.copy()
_sort_df['_LastName'] = _sort_df['Name'].astype(str).str.split().str[-1]
_sort_df['_StudentRank'] = _sort_df['College'].map(_college_order).fillna(len(helper.college_list))

_empty_mask = _sort_df['Poster Number'].astype(str).str.strip() == ''
_sorted_index = _sort_df[_empty_mask].sort_values(by=['_StudentRank', 'Faculty_email', '_LastName']).index
rtd.clean_df.loc[_sorted_index, 'Poster Number'] = [str(i) for i in range(1, len(_sorted_index) + 1)]

print(f"Assigned {len(_sorted_index)} poster numbers")
print(rtd.clean_df[['Name', 'Poster Number', 'College', 'Faculty_email']].sort_values('Poster Number').to_string(index=False))

OUTPUT_FILE = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '(Output)', 'CURE_with_poster_numbers.xlsx'))
os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
rtd.clean_df.to_excel(OUTPUT_FILE, index=False)
print(f"\nSaved to {OUTPUT_FILE}")
cvxz   