import pandas as pd
import re
import os
 
acknowledgement_length = 5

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

#General Methods
def generate_file_path_and_name(folder, base_name, extension, overwrite=True, console_feedback=False, version=1):
    if not os.path.exists(folder):
        os.makedirs(folder)

    match overwrite:
        case True:
            outFile = os.path.join(folder, f'{base_name}.{extension}')
                
        case False:
            outFile = os.path.join(folder, f'{base_name}_v{version}.{extension}')
            while os.path.exists(outFile):
                print(f"File {outFile} already exists")
                version += 1
                outFile = os.path.join(folder, f'{base_name}_v{version}.{extension}')
            

    if console_feedback == True:
        print(f"Word files created in {folder} folder.")
    return outFile

def folder_lookup(folder_list):
    if not isinstance(folder_list, (list, tuple)):
        raise TypeError("folder_list must be a list or tuple of folder names")

    try:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    except NameError:
        base_dir = os.getcwd()

    target_path = os.path.abspath(os.path.join(base_dir, *folder_list))
    return target_path

def name_file_extraction(filename):
    true_name, _ = os.path.splitext(filename)
    if '_' in true_name:
        return true_name.split('_')[-1].strip()
    else:
        return true_name.strip()


