import pandas as pd
from rapidfuzz import fuzz
import re
import raw_to_df as rtd
import helper_methods as helper

def add_flag(condition, comment):
    rtd.clean_df['Flag Notes'] = rtd.clean_df['Flag Notes'].where(~condition, rtd.clean_df['Flag Notes'] + comment)
    
def write_flags():
    flagged_df = rtd.clean_df[rtd.clean_df['Flag Notes'].notna() & (rtd.clean_df['Flag Notes'] != '')]
    if not flagged_df.empty:
        flagged_outFile = helper.generate_file_path_and_name('OUTPUT', 'Flagged_Entries', 'xlsx')
        with pd.ExcelWriter(flagged_outFile, engine='openpyxl') as writer:
            flagged_df.to_excel(writer, sheet_name='Flagged Entries', index=False)
    else:
        print("No flagged entries to write.")

def count():
    flag_count = rtd.clean_df['Flag Notes'].apply(lambda x: isinstance(x, str) and bool(x)).sum()                                  
    print(f"\nAmount of flagged items {flag_count}") 

def master_list_flag_check(faculty_email, master_email):
    flags = pd.Series(dtype=bool)  
    
    for f_email_cell in faculty_email:
        f_emails = re.split('[,;]', f_email_cell)
        
        for f_email in f_emails:
            normal_prefix = f_email.strip().split('@')[0]
            found_match = True
            
            for m_email in master_email:
                master_prefix = m_email.split('@')[0] 
                
                if fuzz.ratio(normal_prefix, master_prefix) == 100: 
                    found_match = False
                    break
                
            flags = flags._append(pd.Series([found_match]))
            
    return flags.reset_index(drop=True)

format = r"[!-/:-@[-`{-~&&[^.'']]"
condition_name_empty = rtd.name.apply(lambda x: x == "") 
condition_special_char_name = rtd.name.apply(lambda x: re.match(format, x) is not None)
condition_faculty_empty = rtd.faculty.apply(lambda x: x == "")
condition_special_char_faculty = rtd.faculty.apply(lambda x: re.match(format, x) is not None)
condition_support_length = rtd.support.str.split().apply(lambda x: 1 <= len(x) <= 6 if x else False)
condition_support_empty = (rtd.support == "") | (~rtd.support.str.contains('n/a'.casefold(), case=False))