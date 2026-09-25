import pandas as pd
from datetime import datetime
import re
import os

# Toggles
SESSION_DATA_AVAILABLE = True  #set 'True' once the 'Session' column is in the input.
TIME_DATA_AVAILABLE = True  #set 'True' once actual clock times are provided (else 'Order' is used as poster/talk number).
EXCEL_SORT_BY_STUDENT_COLLEGE = True  #set 'True' to group by student college; note the summer form has no student-college question, so Faculty College is used.
EXCEL_SORT_ALPHABETICAL = True  #set 'True' to sort alphabetically; False for session/time order

acknowledgement_length = 5
college_list = ['COE', 'CBE', 'CHP', 'COFAC', 'CLA', 'FCSM']
ORAL_SESSIONS = ["Room 160", "Room 162", "Room 165", "Room 264", "Room 266"]
POSTER_SESSIONS = ["Session 1", "Session 2", "Session 3", "Session 4"]
sessions_list = POSTER_SESSIONS + ORAL_SESSIONS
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
    if pd.notna(text) and text.strip():
        if len(text.split()) < acknowledgement_length:
            return (note + "; " if note else "") + warning
    return note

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
        case "160":
            name = "Room 160\n"
        case "162":
            name = "Room 162\n"
        case "165":
            name = "Room 165\n"
        case "264":
            name = "Room 264\n"
        case "266":
            name = "Room 266\n"
        case "Poster":
            name = "Poster Session\n"
    return name

def session_name(session):
    name = ""
    match session:
        case "Session 1":
            name = "Poster Session 1, Main Floor\n"
        case "Session 2":
            name = "Poster Session 2, Main Floor\n"
        case "Session 3":
            name = "Poster Session 3, Main Floor\n"
        case "Session 4":
            name = "Poster Session 4, Main Floor\n"
        case "Room 160":
            name = "Talk Session, Room 160\n"
        case "Room 162":
            name = "Talk Session, Room 162\n"
        case "Room 165":
            name = "Talk Session, Room 165\n"
        case "Room 264":
            name = "Talk Session, Room 264\n"
        case "Room 266":
            name = "Talk Session, Room 266\n"
    return name

def session_info(session):
    name = ""
    match session:
        case "Session 1":
            name = "Main Floor"
        case "Session 2":
            name = "Main Floor"
        case "Session 3":
            name = "Main Floor"
        case "Session 4":
            name = "Main Floor"
        case "Room 160":
            name = "Room 160\n"
        case "Room 162":
            name = "Room 162\n"
        case "Room 165":
            name = "Room 165\n"
        case "Room 264":
            name = "Room 264\n"
        case "Room 266":
            name = "Room 266\n"
    return name

def display_time(val):
    def _fmt(t):
        h = t.hour % 12 or 12
        return f"{h}:{t.minute:02d}pm"
    if pd.isna(val):
        return None
    if isinstance(val, str):
        if not val.strip():
            return None
        for fmt in ("%I:%M:%S", "%I:%M"):
            try:
                t = datetime.strptime(val.strip(), fmt)
                return _fmt(t)
            except ValueError:
                continue
        return val.strip()
    try:
        return _fmt(val)
    except (AttributeError, TypeError):
        return None

def parse_time(t):
    if isinstance(t, str) and ':' in t:
        return datetime.strptime(t, "%I:%M:%S").time()
    if hasattr(t, 'hour'):
        return t
    return None

def sort_by_time(df, session_col='Session', time_col='Time_Number'):
    df = df.assign(Parsed_Time=df[time_col].apply(parse_time))
    df = df.sort_values(by=[session_col, "Parsed_Time"]).reset_index(drop=True)
    df = df.drop(columns="Parsed_Time")

    return df

def set_cell_color(cell, color_hex):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)