import pandas as pd
import helper_methods as helper
import re

# Assumptions: applications_file contains the set of applications from the form
# with possible changes to the fields made after the submission. 
# Changes are recorded in the "Notes" field, added to the applications.
# It is further assumed that we add "Session" and "Time/number" fields to the application.
# Applicant information is in Sheet1, and faculty info is added in "Facultylist"
# worksheet.

APPLICATION_FILE = "target.xlsx"
STUDENT_SUBMISSIONS = "Sheet1"
FACULTY_MASTER_LIST = "Facultylist"
missing_info_faculty_file = "missing_info_faculty.xlsx"

# Read APPLICATION_FILE and produce two dataframes: one with applications, another with 
# faculty mentor data.

with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = pd.read_excel(raw_file, STUDENT_SUBMISSIONS, header=(0), keep_default_na=False, dtype={'Time / Poster Number': str})
    df = df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    df = df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
    f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    
# Initially, clean dataframe is just a copy of raw, but we add new fields for multiple mentors.
clean_df = pd.DataFrame({
    'Session': df["Poster Session"],
    'Time_Number': df.get("Time / Poster Number", ""),
    'Name': df["Your first and last name"],
    'Email': df["Student ID number"],
    'College': df["What is your academic college?"].apply(lambda x: helper.college_abbrev(x) if pd.notna(x) else x), 
    'School Type': df["Please check all that apply. Are you:"],
    'Project Title': df["Your project title"],
    'Abstract': df["Abstract of your project. (This field accepts text only.)"],
    'Faculty': df["Name(s) of the faculty who mentored the project"],
    'Faculty_email': df["Email address(es) of faculty who mentored the project."],
    'Collaborators': df["If this was a group project, please list the names of student collaborators."],
    'Support': df["Acknowledgement of support. If the project was supported by funding, please acknowledge here."],
    'Co-Presenters': df["Please list the names and emails of all the student co-presenters."],
    'Presentation Type': df["Which presentation sessions are you interested in?"],
    'Need poster': df["If you are presenting a poster, do you already have a poster printed, or will you need to print it?"],
    'Need absence': df["Will you or any of your co-presenters need a confirmation for an excused absence from a class?"],
    #'Flag Notes': df["Notes"],
})


# Normalize newline-separated list cells into comma-separated strings
for _col in ['Collaborators', 'Faculty', 'Faculty_email']:
    clean_df[_col] = clean_df[_col].apply(lambda x: re.sub(r'[\r\n]+', ', ', str(x).strip()).strip(', ') if isinstance(x, str) else x)

# Now we split email addresses of faculty and populate the clean_df fields.
clean_df[['Faculty_email', 'Faculty2_email', 'Faculty3_email']] = clean_df['Faculty_email'].apply(helper.split_emails).apply(pd.Series)


# Faculty Master List
# First, we force-remove the duplicates:
f_df = f_df.drop_duplicates(subset='Email')

f_df['Prefix'] = f_df['Prefix'].apply(lambda x: x + " " if pd.notna(x) else '')
f_df['Faculty'] = f_df["Prefix"] + f_df["Faculty Mentor"]

lookup_dict = f_df.set_index('Email')[['Faculty', 'Department', 'College']].to_dict(orient='index')

clean_df[['Faculty', 'Faculty dept', 'Faculty College']] = clean_df['Faculty_email'].apply(lambda x: pd.Series(helper.lookup_faculty(x, lookup_dict)))
clean_df[['Faculty2', 'Faculty dept2', 'Faculty College2']] = clean_df['Faculty2_email'].apply(lambda x: pd.Series(helper.lookup_faculty(x, lookup_dict)))
clean_df[['Faculty3', 'Faculty dept3', 'Faculty College3']] = clean_df['Faculty3_email'].apply(lambda x: pd.Series(helper.lookup_faculty(x, lookup_dict)))


# --- Missing/invalid faculty: collect all problematic entries across all three faculty slots ---
# "M" = email not found in master list, "NA" = student wrote n/a instead of an email
def collect_faculty_issues(flag):
    slots = [
        ('Faculty_email',  'Faculty College'),
        ('Faculty2_email', 'Faculty College2'),
        ('Faculty3_email', 'Faculty College3'),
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

if helper.TIME_DATA_AVAILABLE:
    clean_df['Time_Number'] = df["Time / Poster Number"]

poster_sessions = ['Poster A', 'Poster B']
_college_order = {c: i for i, c in enumerate(helper.college_list)}
_sort_df = clean_df.copy()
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
clean_df.loc[_sorted_index, 'Time_Number'] = [str(i) for i in range(1, len(_sorted_index) + 1)]

# Now we check for irregular acknowledgements:
def check_new_entries():
    return None