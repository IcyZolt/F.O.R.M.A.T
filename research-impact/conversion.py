from docx2pdf import convert
import helper_methods as helper
import raw_to_df as rtd
import os
import shutil

def create_name_folders(base_path):
    student_directory = os.path.join(base_path, rtd.SCRIPT_OUTPUT_FOLDER, rtd.STUDENT_OUTPUT_FOLDERS)
    os.makedirs(student_directory, exist_ok=True)

    for name in rtd.clean_df['Name']:
        folder_name = name.strip()
        folder_path = os.path.join(student_directory, folder_name)

        os.makedirs(folder_path, exist_ok=True)
        print(f"Created folder: {folder_path}")

def grab_files(file_path):
    if not os.path.isdir(file_path):
        raise ValueError(f"'{file_path}' is not a valid directory.")

    valid_files = []
    for filename in os.listdir(file_path):
        if (filename.lower().endswith(".docx") or filename.lower().endswith(".pdf")) and not filename.startswith("~$"):
            full_path = os.path.join(file_path, filename)
            valid_files.append(full_path)

    return valid_files

def pdf_processing(files):
    for file in files:
        filename = os.path.basename(file)
        student_name = helper.name_file_extraction(filename).strip()

        try:
            convert(file)
            print(f"Converted: {filename}")
        except Exception as err:
            print(f"Failed to convert {filename}: {err}")
                
                
def file_processing(files, output_base, prefix):
    for file in files:
        filename = os.path.basename(file)
        student_name = helper.name_file_extraction(filename).strip()

        student_folder = os.path.join(output_base, student_name)
        os.makedirs(student_folder, exist_ok=True)
        
        print(student_folder)

        filename = prefix + student_name + ".pdf"
        #file moving shenanigans
        dest_file_path = os.path.join(student_folder, filename)
        
        print(dest_file_path)
        
        shutil.copy2(file, dest_file_path)

#seperate debug process now
if __name__ == "__main__":
    try:
        script_directory = helper.folder_lookup([])
        parent_directory = os.path.abspath(os.path.join(script_directory, rtd.GLOBAL_FILE_SEARCH_LEVEL))
        #Joseph's workspase is set up so that "OUTPUT" and all necessary folder directories are outside the script directory
        #adjust above line as needed to get expected results.

        input_directory = os.path.join(parent_directory, convert.SCRIPT_OUTPUT_FOLDER, convert.STUDENT_FOLDERS)
        output_directory = os.path.join(parent_directory, rtd.SCRIPT_OUTPUT_FOLDER, rtd.STUDENT_OUTPUT_FOLDERS)
        os.makedirs(output_directory, exist_ok=True)

        create_name_folders(parent_directory)

        for folder_name in rtd.SUBMISSION_FOLDER_LIST:
            folder_path = os.path.join(parent_directory, folder_name)

            if not os.path.isdir(folder_path):
                print(f"Warning: Folder not found: {folder_path}")
                continue

            word_files = grab_files(folder_path,'.docx')
            
            if word_files:
                pdf_processing(word_files)
            
            pdf_files = grab_files(folder_path,'.pdf')            
            
            file_processing(pdf_files, output_directory, rtd.PREFIX_DICT[folder_name])

    except Exception as err:
        print(f"Error: {err}")

