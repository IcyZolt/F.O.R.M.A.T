import pandas as pd
import helper_methods as helper


APPLICATION_FILE = "applications(2).xlsx"
STUDENT_SUBMISSIONS ="Sheet1"
FACULTY_MASTER_LIST = "Facultylist"
MISSING_INFO_FACULTY_FILE = "missing_info_faculty.xlsx"

SCRIPT_OUTPUT_FOLDER = "(Output)"
STUDENT_OUTPUT_FOLDERS = "Students Isolated"
APPLICATION_FOLDER = "Project application"
RESUME = "Your ResumeCV"
RECOMMENDATIONS = "Recommendations"
SUBMISSION_FOLDER_LIST = [APPLICATION_FOLDER, RESUME, RECOMMENDATIONS, SCRIPT_OUTPUT_FOLDER]
PREFIX_DICT = dict(zip(SUBMISSION_FOLDER_LIST,["App_","CV_","Rec_","Cover_"]))
GLOBAL_FILE_SEARCH_LEVEL = "."

with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = pd.read_excel(raw_file, STUDENT_SUBMISSIONS, header=(0), keep_default_na=False, dtype={'Time/number': str})
    df = df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    df = df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
    f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    
clean_df = pd.DataFrame({
    'Name': df["Name"],
    'Email': df["Email"],
    'Project Title': df["What is the title of your project?"],
    'Abstract': df["Plain-language summary of no more than 200 words that describes your project for those unfamiliar with your discipline. "],
    'Faculty': df["What is the name of your faculty mentor?"],
    'Faculty_email': df["What is the email address of your faculty mentor?"],
})

clean_df[['Faculty_email', 'Faculty2_email', 'Faculty3_email']] = clean_df['Faculty_email'].apply(helper.split_emails).apply(pd.Series)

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

if len(missing_info) == 0:
    print("No missing faculty information")
else:
    missing_info.to_excel(MISSING_INFO_FACULTY_FILE, index=False)
    
def check_new_entries():
    return None   



