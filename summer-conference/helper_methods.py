import pandas as pd
from datetime import datetime
import re
import os
 
acknowledgement_length = 5
session_list = ["160", "162", "165", "264", "266", "A", "B"]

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
        case "160":
            name = "Session A, Room 160\n"
        case "162":  
            name = "Session B, Room 162\n"
        case "165": 
            name = "Session C, Room 165\n"
        case "264": 
            name = "Session D, Room 264\n"
        case "266": 
            name = "Session E, Room 266\n"
        case "Poster A": 
            name = "Poster Presentations, Main Floor, X to Y\n"
        case "Poster B": 
            name = "Poster Presentations, Main Floor, X to Y\n"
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

def parse_time(t):
    if isinstance(t, str) and ':' in t:
        return datetime.strptime(t, "%I:%M:%S").time()
    return None

def sort_by_time(df, session_col='Session', time_col='Time'):
    df = df.assign(Parsed_Time=df[time_col].apply(parse_time))
    df = df.sort_values(by=[session_col, "ParsedTime"]).reset_index(drop=True)
    df = df.drop(columns="ParsedTime")

    return df


