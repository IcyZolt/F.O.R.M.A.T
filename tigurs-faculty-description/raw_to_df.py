import pandas as pd
import helper_methods as helper

# Assumptions: applications_file contains the set of applications from the form
# with possible changes to the fields made after the submission. 
# Changes are recorded in the "Notes" field, added to the applications.
# It is further assumed that we add "Session" and "Time/number" fields to the application.
# Applicant information is in Sheet1, and faculty info is added in "Facultylist"
# worksheet.

APPLICATION_FILE = "2026 Provost's URCI Fellow_withcolleges.xlsx"
SUBMISSIONS ="Sheet1"
FACULTY_MASTER_LIST = "Sheet2"
missing_info_faculty_file = "missing_info_faculty.xlsx"
SHEET_LIST = [SUBMISSIONS, FACULTY_MASTER_LIST]

def sheet_parser(raw_file, list):
    df = [pd.read_excel(raw_file, sheet, header=0, keep_default_na=False, dtype={'Time/Poster N': str, "Room/Session": str} ) for sheet in list]
    merged_df = pd.concat(df, ignore_index=True)
    merged_df = merged_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    merged_df = merged_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    return merged_df

with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = pd.read_excel(raw_file, SUBMISSIONS, header=(0), keep_default_na=False)
    df = df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    df = df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
    f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)

# Initially, clean datarame is just a copy of raw, but we add new fields for multiple mentors.
clean_df = pd.DataFrame({
    'Name': df["Name"],
    'College': df["College"],
    'Department': df["Department"],
    'Faculty Email': df["Email"],
    'Project Title': df["title"],
    'Research Intrests': df["Please give a brief description of your research interests."],
    'Abstract': df["Please provide a one paragraph description your proposed TIGURS project that could be used in advertising to students in their first year. See above for previous project descriptions "],
    'Additional Expenses': df["If your project requires additional expenses (materials and supplies, travel to the research site, etc.), please briefly describe here."],
})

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


missing_info1 = clean_df[clean_df['Faculty College'] == "M"]
missing_info1 = missing_info1[['Name', 'Faculty Email']]

missing_info2 = clean_df[clean_df['Faculty College 2'] == "M"]
missing_info2 = missing_info2[['Name', 'Faculty2_Email']]

missing_info3 = clean_df[clean_df['Faculty College 3'] == "M"]
missing_info3 = missing_info3[['Name', 'Faculty3_Email']]

missing_info = pd.concat([missing_info1,missing_info2,missing_info3],ignore_index=True)

# Save the list of usernames with missing 'info' to an Excel file
if len(missing_info) == 0:
    print("No missing faculty information")
else:
    missing_info.to_excel(missing_info_faculty_file, index=False)
    
# Now we check for irregular acknowledgements:
 
def check_new_entries():
    return None   



