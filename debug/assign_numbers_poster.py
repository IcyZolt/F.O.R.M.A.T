import sys
import os
import pandas as pd

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'poster')))

import helper_methods as helper
import raw_to_df as rtd

poster_sessions = ['Poster A', 'Poster B']
_college_order = {c: i for i, c in enumerate(helper.college_list)}
_sort_df = rtd.clean_df.copy()
_sort_df['_LastName'] = _sort_df['Name'].astype(str).str.split().str[-1]
_sort_df['_FacultyRank'] = _sort_df['Faculty College'].map(_college_order).fillna(len(helper.college_list))
_sort_df['_StudentRank'] = _sort_df['College'].map(_college_order).fillna(len(helper.college_list))

_poster_mask = _sort_df['Session'].isin(poster_sessions)
_empty_mask = _sort_df['Time_Number'].astype(str).str.strip() == ''
_mask = _poster_mask & _empty_mask

print(f"Poster sessions found: {_poster_mask.sum()}")
print(f"Empty Time_Number in posters: {_empty_mask.sum()}")
print(f"Combined mask: {_mask.sum()}")

_sorted_index = _sort_df[_mask].sort_values(by=['_FacultyRank', '_StudentRank', '_LastName']).index
rtd.clean_df.loc[_sorted_index, 'Time_Number'] = [str(i) for i in range(1, len(_sorted_index) + 1)]

print(f"Assigned {len(_sorted_index)} poster numbers")
print(rtd.clean_df[['Name', 'Session', 'Time_Number', 'Faculty College']].sort_values('Time_Number').to_string(index=False))

OUTPUT_FILE = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '(Output)', 'Poster_with_numbers.xlsx'))
os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
rtd.clean_df.to_excel(OUTPUT_FILE, index=False)
print(f"\nSaved to {OUTPUT_FILE}")
