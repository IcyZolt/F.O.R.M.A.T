import pandas as pd
import re
import os
 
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

def name_file_extraction(filename):
    true_name, _ = os.path.splitext(filename)
    if '_' in true_name:
        return true_name.split('_')[-1].strip()
    else:
        return true_name.strip()





