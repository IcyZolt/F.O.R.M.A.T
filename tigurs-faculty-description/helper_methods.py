import pandas as pd
from datetime import datetime
import re
import os
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
#fork of summer-conference
 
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
        case _:
            name = sheet
    return name

def add_bookmark(paragraph, bookmark_name):
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    tag = run._r
    
    start = OxmlElement('w:bookmarkStart')
    start.set(qn('w:id'), str(hash(bookmark_name) % 10000000))
    start.set(qn('w:name'), bookmark_name)
    tag.addprevious(start)
    
    end = OxmlElement('w:bookmarkEnd')
    end.set(qn('w:id'), str(hash(bookmark_name) % 10000000))
    tag.addnext(end)

def add_hyperlink(paragraph, bookmark_name, text):
    """Add a hyperlink to a bookmark within the document"""
    p = paragraph._p
    
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('w:anchor'), bookmark_name)
    
    new_run = OxmlElement('w:r')
    
    rPr = OxmlElement('w:rPr')
    
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)
    
    color = OxmlElement('w:color')
    color.set(qn('w:val'), '0000FF')
    rPr.append(color)
    
    new_run.append(rPr)
    
    text_elem = OxmlElement('w:t')
    text_elem.text = text
    new_run.append(text_elem)
    
    hyperlink.append(new_run)
    p.append(hyperlink)

def create_bookmark_name(project_title, name):

    clean_title = ''.join(c for c in project_title if c.isalnum() or c == ' ')
    clean_name = ''.join(c for c in name if c.isalnum() or c == ' ')
    bookmark = f"{clean_title}_{clean_name}".replace(' ', '_')

    bookmark = 'bm_' + bookmark[:37]
    return bookmark