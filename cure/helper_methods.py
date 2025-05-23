import pandas as pd
import re
import os
#from rapidfuzz import fuzz

"""
The hex color code for blue accent 5 lighter 80% is #bdf8e
"""


cure_course_list = ['BIOL 410', 'BIOL 412', 'BIOL 318', 'BIOL 483', 'BIOL 418', 'FRSC 622', 'IDIS 470', 'HONR 370']
acknowledgement_length = 5
college_list = ['COE', 'CBE', 'CHP', 'COFAC', 'CLA', 'FCSM']

def split_emails(email_str):
    if pd.isna(email_str):  # If there are missing values
        return [None, None, None]
    
    # Split by common separators: comma, semicolon, slash, spaces, or 'and'
    emails = re.split(r'[;,/\s]+|\b and \b', email_str.strip(), flags=re.IGNORECASE)
    emails = [email.lower() for email in emails]

    # Ensure the list of emails has exactly three elements, fill missing with None
    return (emails + [None, None, None])[:3]

def lookup_faculty(email_str, info_dict):
    if pd.isna(email_str):
        return info_dict.get(email_str, {'Faculty': '', 'Department': '', 'College': ''})
    else:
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

sessions_list = ["Oral A","Oral B","Oral C","Poster A","Poster B"]

def session_name(session):
    name = ""
    match session:
        case "Oral A":
            name = "Oral Presentations, Session A, 1pm to 3pm, UU323\n"
        case "Oral B":  
            name = "Oral Presentations, Session B, 1pm to 3pm, UU319\n"
        case "Oral C": 
            name = "Oral Presentations, Session C, 1pm to 3pm, UU321\n"
        case "Poster A": 
            name = "Poster Presentations, 11am to 1pm\n"
        case "Poster B": 
            name = "Poster Presentations, 4pm to 6pm\n"
    return name

def session_info(session):
    name = ""
    match session:
        case "Oral A":
            name = "UU 323"
        case "Oral B":  
            name = "UU 319"
        case "Oral C": 
            name = "UU 321"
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
    course_id = re.sub(r"\.\w+$", "", input)
    match = re.match(r"([A-Za-z]+)[\s\-]?(\d+)", course_id)
    if match:
        subject = match.group(1).upper()
        number = match.group(2)
        return f"{subject} {number}"
    return course_id.upper()
    
def check_cure_course(input):
    fixed_id = course_id_fix(input)
    for courseID in cure_course_list:
        if isinstance(fixed_id, str) and fixed_id in cure_course_list:
            return True
    return False
        
def correct_cure_course_ID(input):
    fixed_id = course_id_fix(input)
    for courseID in cure_course_list:
        if isinstance(fixed_id, str) and fixed_id in cure_course_list:
            return courseID
    return input

def set_cell_color(cell, color_hex):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd) 

def check_new_entries(): #Work on later
    return None

