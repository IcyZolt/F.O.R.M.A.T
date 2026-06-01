import pandas as pd
import re
import os

# Toggles
POSTER_NUMBERS_AVAILABLE = True  # set 'True' when poster numbers are in the input; set 'False' to auto-assign
EXCEL_SORT_BY_STUDENT_COLLEGE = True  # set 'True' to group by student college; False for faculty college
EXCEL_SORT_ALPHABETICAL = True  # set 'True' to sort alphabetically; False for poster number order

cure_course_list = ['BIOL 410', 'BIOL 412', 'BIOL 318', 'BIOL 483', 'BIOL 418', 'FRSC 622', 'IDIS 470', 'HONR 370']
acknowledgement_length = 5
college_list = ['COE', 'CBE', 'CHP', 'COFAC', 'CLA', 'FCSM']
_NA_PATTERN = re.compile(r'^\s*n[/\\.\-]?a\s*$', re.IGNORECASE)
_EMAIL_PATTERN = re.compile(r'^[^\s@]+@[^\s@]+\.[^\s@]+$')

def split_emails(email_str):
    if pd.isna(email_str) or str(email_str).strip() == "":
        return [None, None, None]

    raw = str(email_str).strip()

    if _NA_PATTERN.match(raw):
        return ["na", None, None]

    tokens = re.split(r'\s*(?:;|,|\band\b)\s*', raw, flags=re.IGNORECASE)
    emails = [t.strip().lower() for t in tokens if _EMAIL_PATTERN.match(t.strip())]

    return (emails + [None, None, None])[:3]

def lookup_faculty(email_str, info_dict):
    if pd.isna(email_str) or email_str is None:
        return {'Faculty': '', 'Department': '', 'College': ''}

    if email_str == "na" or _NA_PATTERN.match(str(email_str)):
        return {'Faculty': 'N/A', 'Department': '', 'College': 'NA'}

    return info_dict.get(email_str, {'Faculty': '', 'Department': '', 'College': 'M'})

def flag_short_text(text, note, warning="Check acknowledgements"):
    if pd.notna(text) and text.strip():  # Check if not empty
        if len(text.split()) < acknowledgement_length:
            return (note + "; " if note else "") + warning
    return note

#General Methods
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
            Presentations are organized alphabetically by the last name of the lead presenter." #Honors Description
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

poster_sessions = ["Poster A", "Poster B"]
sessions_list = poster_sessions

def session_name(session):
    name = ""
    match session:
        case "Poster A":
            name = "Poster Presentations, 11am to 1pm\n"
        case "Poster B":
            name = "Poster Presentations, 4pm to 6pm\n"
    return name

def session_info(session):
    name = ""
    match session:
        case "Poster A":
            name = "11am to 1pm"
        case "Poster B":
            name = "4pm to 6pm"
    return name

def cure_group_name(group):
    label = ""
    match group:
        case "Yes, a course with more than 4 students":
            label = "Course-based projects"
        case "Yes, a course with 4 students or fewer":  
            label = "Independent study projects"
        case "No": 
            label = "Independent research projects"
    return label

def course_id_fix(input):
    if not isinstance(input, str) or not input.strip():
        return ""
    match = re.search(r"([A-Za-z]+).*?(\d{3})", input)
    if match:
        return f"{match.group(1).upper()} {match.group(2)}"
    return input.strip().upper()
    
def check_cure_course(input):
    fixed_id = course_id_fix(input)
    return fixed_id in cure_course_list
        
def correct_cure_course_ID(input):
    fixed_id = course_id_fix(input)
    for courseID in cure_course_list:
        if fixed_id == courseID:
            return courseID
    return fixed_id

def set_cell_color(cell, color_hex):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd) 