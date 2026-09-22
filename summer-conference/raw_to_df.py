import pandas as pd
import helper_methods as helper
import re

APPLICATION_FILE = "2026_summer_4pm_seth.xlsx"
STUDENT_SUBMISSIONS = "Sheet2"
FACULTY_MASTER_LIST = "Facultylist"
missing_info_faculty_file = "missing_info_faculty.xlsx"
SHEET_LIST = [STUDENT_SUBMISSIONS]

def sheet_parser(raw_file, sheet_names):
    df = [pd.read_excel(raw_file, sheet, header=0, keep_default_na=False) for sheet in sheet_names]
    merged_df = pd.concat(df, ignore_index=True)
    merged_df = merged_df.apply(lambda col: col.apply(lambda x: x.strip() if isinstance(x, str) else x) if col.dtype == "object" else col)
    merged_df = merged_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    return merged_df

with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = sheet_parser(raw_file, SHEET_LIST)
    f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
    f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)


'''
(as of 9/17/26) Sessions were deliberatly ordered within their own column
and is used to set the pos of poster/talk sessions (hence the 'Order' column)
otherwise default ordering in document gen was based off student last name ascending
'''

clean_df = pd.DataFrame({
    'Session': df["Session"],
    'Poster Number': df["Order"],
    'Time_Number': df["Talk Time"],
    'Name': df["Name"],
    'Email': df["Email"],
    'Status': df["You are:"], #Student or Faculty
    'Project Title': df["What is the title of your presentation?"],
    'Abstract': df["Please paste the abstract for your presentation below. The abstract should be roughly 150-250 words and be understandable to a general university audience\n"],
    'Location': df["Where did you do the research?"],
    'Faculty': df["What is the name of your faculty mentor or mentors?"],
    'Faculty Email': df["What is the email (or emails) of your faculty mentor (or mentors)?"],
    'Faculty Name': df["Faculty Name"],
    'Faculty Department': df["Faculty Department"],
    'Presentation Type': df["What type of presentation would you prefer?"] #PPT or Poster
})

# Normalize newline-separated list cells into comma-separated strings
for _col in ['Faculty Email']:
    clean_df[_col] = clean_df[_col].apply(lambda x: re.sub(r'[\r\n]+', ', ', str(x).strip()).strip(', ') if isinstance(x, str) else x)

# Now we split email addresses of faculty and populate the clean_df fields.
# Apply the function to the email column
clean_df[['Faculty_Email', 'Faculty2_Email', 'Faculty3_Email']] = clean_df['Faculty Email'].apply(helper.split_emails).apply(pd.Series)

# Faculty Master List
# First, we force-remove the duplicates:
f_df = f_df.drop_duplicates(subset='Email')

f_df['Prefix'] = f_df['Prefix'].apply(lambda x: x + " " if pd.notna(x) else '')
f_df['Faculty'] = f_df["Prefix"] + f_df["Faculty Mentor"]

lookup_dict = f_df.set_index('Email')[['Faculty', 'Department', 'College']].to_dict(orient='index')


clean_df[['Faculty', 'Faculty Dept', 'Faculty College']] = clean_df['Faculty_Email'].apply(lambda x: pd.Series(helper.lookup_faculty(x, lookup_dict)))
clean_df[['Faculty2', 'Faculty dept 2', 'Faculty College 2']] = clean_df['Faculty2_Email'].apply(lambda x: pd.Series(helper.lookup_faculty(x, lookup_dict)))
clean_df[['Faculty3', 'Faculty dept 3', 'Faculty College 3']] = clean_df['Faculty3_Email'].apply(lambda x: pd.Series(helper.lookup_faculty(x, lookup_dict)))

# --- Missing/invalid faculty: collect all problematic entries across all three faculty slots ---
# "M" = email not found in master list, "NA" = student wrote n/a instead of an email
def collect_faculty_issues(flag):
    slots = [
        ('Faculty_Email',  'Faculty College'),
        ('Faculty2_Email', 'Faculty College 2'),
        ('Faculty3_Email', 'Faculty College 3'),
    ]
    frames = []
    for email_col, college_col in slots:
        rows = clean_df[clean_df[college_col] == flag][['Name', email_col]].copy()
        rows = rows.rename(columns={email_col: 'Faculty_email'})
        rows['Issue'] = 'Not in master list' if flag == 'M' else 'N/A entry'
        frames.append(rows)
    return pd.concat(frames, ignore_index=True)

missing_info = pd.concat([collect_faculty_issues('M'), collect_faculty_issues('NA')], ignore_index=True)

# Group by student name so multiple missing faculty on one entry appear together
if len(missing_info) == 0:
    print("No missing faculty information")
else:
    missing_grouped = (
        missing_info
        .groupby('Name', sort=False)
        .apply(lambda g: pd.Series({
            'Faculty_emails': ', '.join(g['Faculty_email'].dropna()),
            'Issues':         ', '.join(g['Issue'])
        }))
        .reset_index()
    )
    missing_grouped.to_excel(missing_info_faculty_file, index=False)
    print(f"{len(missing_grouped)} student(s) with missing/invalid faculty saved to {missing_info_faculty_file}")

# Now we check for irregular acknowledgements:
def check_new_entries():
    return None