import pandas as pd
import helper_methods as helper

# Assumptions: applications_file contains the set of applications from the form
# with possible changes to the fields made after the submission. 
# Changes are recorded in the "Notes" field, added to the applications.
# It is further assumed that we add "Session" and "Time/number" fields to the application.
# Applicant information is in Sheet1, and faculty info is added in "Facultylist"
# worksheet.

APPLICATION_FILE = "participants.xlsx"
POSTER_SUBMISSIONS ="Posters"
SLIDE_SUBMISSIONS = "Slides"
FACULTY_MASTER_LIST = "Facultylist"
missing_info_faculty_file = "missing_info_faculty.xlsx"
SHEET_LIST = [POSTER_SUBMISSIONS, SLIDE_SUBMISSIONS]

def sheet_parser(raw_file, list):
    df = [pd.read_excel(raw_file, sheet, header=0, keep_default_na=False, dtype={'Time/Poster N': str, "Room/Session": str} ) for sheet in list]
    merged_df = pd.concat(df, ignore_index=True)
    merged_df = merged_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    merged_df = merged_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    return merged_df

with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = sheet_parser(raw_file, SHEET_LIST)
    f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
    f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)

# Initially, clean datarame is just a copy of raw, but we add new fields for multiple mentors.
clean_df = pd.DataFrame({
    'Session': df["Room/Session"],
    'Time': df["Time/Poster N"],
    'Name': df["Name"],
    'Status': df["You are:"], #Student or Faculty
    'Project Title': df["What is the title of your presentation?"],
    'Abstract': df["What is the abstract of your presentation?"],
    'Location': df["Where did you do the research?"],
    'Faculty': df["What is the name of your faculty mentor or mentors?"],
    'Faculty Email': df["What is the email (or emails) of your faculty mentor (or mentors)?"],
    'Presentation Type': df["What type of presentation would you prefer?"]#PPT or Poster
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



