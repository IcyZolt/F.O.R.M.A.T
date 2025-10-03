from docx2pdf import convert
import helper_methods as helper
import raw_to_df as rtd
import os
import shutil


APPLICATION_FOLDER = "Project application"
RESUME = "Your ResumeCV"
RECOMMENDATIONS = "Recommendations"
SCRIPT_OUTPUT_FOLDER = "OUTPUT"
SUBMISSION_FOLDER_LIST = [APPLICATION_FOLDER, RESUME, RECOMMENDATIONS, SCRIPT_OUTPUT_FOLDER] 

STUDENT_FOLDERS = "Student Isolated"

def create_name_folders(base_path):
    student_directory = os.path.join(base_path, STUDENT_FOLDERS)
    os.makedirs(student_directory, exist_ok=True)

    for name in rtd.clean_df['Name']:
        folder_name = name.strip()
        folder_path = os.path.join(student_directory, folder_name)

        os.makedirs(folder_path, exist_ok=True)
        print(f"Created folder: {folder_path}")

def grab_docx_files(file_path):
    if not os.path.isdir(file_path):
        raise ValueError(f"'{file_path}' is not a valid directory.")

    docx_files = []
    for filename in os.listdir(file_path):
        if filename.lower().endswith(".docx") and not filename.startswith("~$"): #ignore temp files if found
            full_path = os.path.join(file_path, filename)
            docx_files.append(full_path)

    return docx_files

def file_conversion(docx_files):
    for file in docx_files:
        filename = os.path.basename(file)
        base = os.path.dirname(file)
        student_name = helper.name_file_extraction(filename)
        studnet_folder = os.path.join(base, student_name)

        os.makedirs(studnet_folder, exist_ok=True)
        try:
            convert(file)
            print(f"Converted: {filename}")
        except Exception as e:
            print(f"Failed to convert {filename}: {e}")

        #file moving shenanigans
        shutil.move(file, os.path.join(studnet_folder, filename))
        pdf_file = os.path.splitext(file)[0] + ".pdf"
        if os.path.exists(pdf_file):
            shutil.move(pdf_file, os.path.join(studnet_folder, os.path.basename(pdf_file)))
        else:
            print(f"PDF not found for {filename}")


if __name__ == "__main__":
    try:
        script_directory = helper.folder_lookup([])
        parent_directory = os.path.abspath(os.path.join(script_directory, ".."))

        for folder_name in SUBMISSION_FOLDER_LIST:
            folder_path = os.path.join(parent_directory, folder_name)

            if not os.path.isdir(folder_path):
                print(f"Warning: Folder not found: {folder_path}")
                continue

            docx_files = grab_docx_files(folder_path)
            file_conversion(docx_files)

    except Exception as err:
        print(f"Error: {err}")
