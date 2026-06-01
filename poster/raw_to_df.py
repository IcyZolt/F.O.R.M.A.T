import pandas as pd
import helper_methods as helper

# Assumptions: applications_file contains the set of applications from the form
# with possible changes to the fields made after the submission. 
# Changes are recorded in the "Notes" field, added to the applications.
# It is further assumed that we add "Session" and "Time/number" fields to the application.
# Applicant information is in Sheet1, and faculty info is added in "Facultylist"
# worksheet.


APPLICATION_FILE = "2026_poster_applications.xlsx"
STUDENT_SUBMISSIONS ="Sheet1"
FACULTY_MASTER_LIST = "Facultylist"
missing_info_faculty_file = "missing_info_faculty.xlsx"

# Read APPLICATION_FILE and produce two dataframes: one with applications, another with 
# faculty mentor data.

with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = pd.read_excel(raw_file, STUDENT_SUBMISSIONS, header=(0), keep_default_na=False, dtype={'Time/number': str})
    df = df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    df = df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
    f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    
# Initially, clean datarame is just a copy of raw, but we add new fields for multiple mentors.
clean_df = pd.DataFrame({
    #'Session': df["Session"],
    #'Time_Number': df["Time/number"],
    'Name': df["Your first and last name"],
    'Email': df["Student ID number"],
    'College': df["What is your academic college?"], 
    'School Type': df["Please check all that apply. Are you:"], #Undergraduate, Graduate, or Honors student?
    'Project Title': df["Your project title"],
    'Abstract': df["Abstract of your project. (This field accepts text only.)"],
    'Faculty': df["Name(s) of the faculty who mentored the project"],
    'Faculty_email': df["Email address(es) of faculty who mentored the project."],
    'Collaborators': df["If this was a group project, please list the names of student collaborators."],
    'Support': df["Acknowledgement of support. If the project was supported by funding, please acknowledge here."],
    'Co-Presenters': df["Please list the names and emails of all the student co-presenters."],
    'Presentation Type': df["Which presentation sessions are you interested in?"],
    'Need poster': df["If you are presenting a poster, do you already have a poster printed, or will you need to print it?"],
    'Need absence':  df["Will you or any of your co-presenters need a confirmation for an excused absence from a class?"],
    #'Flag Notes': df["Notes"],
})


# Now we split email addresses of faculty and populate the clean_df fields.

# Apply the function to the email column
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


missing_info1 = clean_df[clean_df['Faculty College'] == "M"]
missing_info1 = missing_info1[['Name', 'Faculty_email']]

missing_info2 = clean_df[clean_df['Faculty College2'] == "M"]
missing_info2 = missing_info2[['Name', 'Faculty2_email']]

missing_info3 = clean_df[clean_df['Faculty College3'] == "M"]
missing_info3 = missing_info3[['Name', 'Faculty3_email']]

missing_info = pd.concat([missing_info1,missing_info2,missing_info3],ignore_index=True)

# Save the list of usernames with missing 'info' to an Excel file
if len(missing_info) == 0:
    print("No missing faculty information")
else:
    missing_info.to_excel(missing_info_faculty_file, index=False)
    
# Now we check for irregular acknowledgements:
 
def check_new_entries():
    return None   



