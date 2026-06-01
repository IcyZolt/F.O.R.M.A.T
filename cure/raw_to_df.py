import pandas as pd
import helper_methods as helper
import re
import os

#lets assume: applications_file contains the set of applications from the form
#with possible changes to the fields made after the submission. 
#Applicant information is in Sheet1, and faculty info is added in "Facultylist" worksheet
APPLICATION_FILE = "2026 CURE Poster Session (1-139)_noduplicates.xlsx"
PREPROCESSED_FILE = os.path.join("(Output)", "CURE_with_poster_numbers.xlsx")
STUDENT_SUBMISSIONS = "Sheet1"
FACULTY_MASTER_LIST = "Facultylist"
missing_info_faculty_file = "missing_info_faculty.xlsx"

#read APPLICATION_FILE and produce two dataframes: one with applications, another with faculty mentor data.
if os.path.exists(PREPROCESSED_FILE):
    print(f"Using pre-processed file: {PREPROCESSED_FILE}")
    clean_df = pd.read_excel(PREPROCESSED_FILE, header=0, keep_default_na=False, dtype={'Poster Number': str})
    clean_df = clean_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    clean_df = clean_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    
    #Clean collaborators: remove N/A, text in parentheses, and clean up
    def clean_collaborators(val):
        if not isinstance(val, str) or val.strip() in ("", "n/a"):
            return ""
        val = re.sub(r'\([^)]*\)', '', val)  # remove parentheses content
        val = re.sub(r',?\s*N/?A\s*,?', '', val, flags=re.IGNORECASE)  # remove N/A
        return re.sub(r',\s*$', '', val.strip())
    clean_df['Collaborators'] = clean_df['Collaborators'].apply(clean_collaborators)
    
    missing_info = pd.DataFrame()
else:
    print(f"Using original file: {APPLICATION_FILE}")
    with pd.ExcelFile(APPLICATION_FILE) as raw_file:
        df = pd.read_excel(raw_file, STUDENT_SUBMISSIONS, header=(0), keep_default_na=False, dtype={'Poster': str})
        df = df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
        df = df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
        f_df = pd.read_excel(raw_file, FACULTY_MASTER_LIST, header=(0))
        f_df = f_df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
        f_df = f_df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)

    #Fields with raw input, slightly cleaned up when we read it:
    clean_df = pd.DataFrame({
        'Poster Number': df.get("Poster", ""),
        'Name': df["Name"],
        'Email': df["Email address"],
        'College': df["What is your academic college?"].apply(lambda x: helper.college_abbrev(x) if pd.notna(x) else x),
        'School Type': df["Please check all that apply. Are you:"],
        'Project Title': df["Your project title"],
        'Abstract': df["Abstract of your project. (This field accepts text only.)"],
        'Faculty': df["Name(s) of the faculty who mentored the project"],
        'Faculty_email': df["Email address(es) of faculty who mentored the project."],
        'Collaborators': df["If this was a group project, please list the names of student collaborators."],
        'Support': df["Acknowledgement of support. If the project was supported by funding, please acknowledge here."],
        'TU Course?': df["Was this research done as a part of a course at TU?"],
        'Course ID': df["What is the number of the course for which you did the project?"],
        'Need absence': df["Will you need an excused absence letter?"],
    })

    #Normalize the newline-separated list cells into comma-separated strings
    for _col in ['Collaborators', 'Faculty', 'Faculty_email']:
        clean_df[_col] = clean_df[_col].apply(lambda x: re.sub(r'[\r\n]+', ', ', str(x).strip()).strip(', ') if isinstance(x, str) else x)

    #Clean collaborators: remove N/A, text in parentheses, and clean up
    def clean_collaborators(val):
        if not isinstance(val, str) or val.strip() in ("", "n/a"):
            return ""
        val = re.sub(r'\([^)]*\)', '', val)  # remove parentheses content
        val = re.sub(r',?\s*N/?A\s*,?', '', val, flags=re.IGNORECASE)  # remove N/A
        return re.sub(r',\s*$', '', val.strip())
    clean_df['Collaborators'] = clean_df['Collaborators'].apply(clean_collaborators)

    #split email addresses of faculty and populate the clean_df fields.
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

#check for irregular acknowledgements:
def check_new_entries():
    return None
