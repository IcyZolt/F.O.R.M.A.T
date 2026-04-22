import pandas as pd
import re
import os

#Toggles
SESSION_DATA_AVAILABLE = True #set 'True' when the the 'Poster Session' column is available in the df.
TIME_DATA_AVAILABLE = True #set 'True' once the 'Time' column associated with the orals is in the df.
EXCEL_SORT_BY_STUDENT_COLLEGE = True#set 'True' to group by student college; False for faculty college
EXCEL_SORT_ALPHABETICAL = True#set 'True' to sort alphabetically; False for by session/time


acknowledgement_length = 5
college_list = ['COE', 'CBE', 'CHP', 'COFAC', 'CLA', 'FCSM']
_NA_PATTERN = re.compile(r'^\s*n[/\\.\-]?a\s*$', re.IGNORECASE)
_EMAIL_PATTERN = re.compile(r'^[^\s@]+@[^\s@]+\.[^\s@]+$') #Minimal email sanity check: must contain @ and a dot after it.

def split_emails(email_str):
    if pd.isna(email_str) or str(email_str).strip() == "":
        return [None, None, None]

    raw = str(email_str).strip()

    #treat the entire field as n/a if it matches
    if _NA_PATTERN.match(raw):
        return ["na", None, None]

    #Split on semicolons, commas, or the word 'and' (whole word, any case).
    #Intentionally NOT splitting on bare whitespace or '/' to avoid
    #fragmenting names or n/a values.
    tokens = re.split(r'\s*(?:;|,|\band\b)\s*', raw, flags=re.IGNORECASE)

    emails = [t.strip().lower() for t in tokens if _EMAIL_PATTERN.match(t.strip())] #only keep tokens that look like email addresses

    return (emails + [None, None, None])[:3]

def lookup_faculty(email_str, info_dict):
    if pd.isna(email_str) or email_str is None:
        return {'Faculty': '', 'Department': '', 'College': ''}

    if email_str == "na" or _NA_PATTERN.match(str(email_str)): #someone explicitly wrote n/a
        return {'Faculty': 'N/A', 'Department': '', 'College': 'NA'}

    return info_dict.get(email_str, {'Faculty': '', 'Department': '', 'College': 'M'})

def flag_short_text(text, note, warning="Check acknowledgements"):
    if pd.notna(text) and text.strip():
        if len(text.split()) < acknowledgement_length:
            return (note + "; " if note else "") + warning
    return note

# general methods
def generate_file_path_and_name(folder, base_name, extension, version=1):
    if not os.path.exists(folder):
        os.makedirs(folder)
        
    outFile = os.path.join(folder, f'{base_name}_v{version}.{extension}')
    
    while os.path.exists(outFile):
        print(f"File {outFile} already exists")
        version += 1
        outFile = os.path.join(folder, f'{base_name}_v{version}.{extension}')
    
    return outFile

def header_name(sheet):
    name = ""
    match sheet:
        case "CHP":
            name = "College of Health Professions\n"
        case "FCSM":  
            name = "Fisher College of Science and Mathematics\n"
        case "COE": 
            name = "College of Education\n"
        case "CLA": 
            name = "College of Liberal Arts\n"
        case "COFAC": 
            name = "College of Fine Arts and Communication\n"
        case "CBE": 
            name = "College of Business and Economics\n"
        case "Honors College":
            name = "This is a list titles and abstracts of all the presentations led by the Honors College students at the Forum. \
            Presentations are organized alphabetically by the last name of the lead presenter."
    return name

def college_abbrev(college_name):
    if not college_name:
        return None
    name = str(college_name).strip()
    upper = name.upper()
    if upper in college_list or upper == "HONORS COLLEGE":
        return upper
    lower = name.lower()
    if "health professions" in lower:
        return "CHP"
    elif "fisher" in lower and "science" in lower:
        return "FCSM"
    elif "education" in lower:
        return "COE"
    elif "liberal arts" in lower:
        return "CLA"
    elif "fine arts" in lower:
        return "COFAC"
    elif "business" in lower:
        return "CBE"
    elif "science" in lower and "mathematics" in lower:
        return "FCSM"
    elif "honors" in lower:
        return "HONORS COLLEGE"
    return upper if upper else None

ORAL_SESSIONS = ["Session 1", "Session 2", "Session 3"]
POSTER_SESSIONS = ["Poster A", "Poster B"]
sessions_list = ORAL_SESSIONS + POSTER_SESSIONS  # combined, for backwards compatibility

def session_name(session):
    name = ""
    match session:
        case "Session 1":
            name = "Oral Presentations, Session 1, 1pm to 3pm, UU323\n"
        case "Session 2":  
            name = "Oral Presentations, Session 2, 1pm to 3pm, UU319\n"
        case "Session 3": 
            name = "Oral Presentations, Session 3, 1pm to 3pm, UU321\n"
        case "Poster A": 
            name = "Poster Presentations, 11am to 1pm\n"
        case "Poster B": 
            name = "Poster Presentations, 4pm to 6pm\n"
    return name

def session_info(session):
    name = ""
    match session:
        case "Session 1":
            name = "UU 323"
        case "Session 2":  
            name = "UU 319"
        case "Session 3": 
            name = "UU 321"
        case "Poster A": 
            name = "11am to 1pm"
        case "Poster B": 
            name = "4pm to 6pm"
    return name