from pypdf import PdfWriter
from collections import deque
import helper_methods as helper
import raw_to_df as rtd
import os

def verify_files(file, check_all_files=False):
    #Idea: Have a method that does a check for the following files in a student folder
    #Cover, Summary, Resume, Teacher Reccomendation
    existing_files = [f for f in os.listdir(file) if f.lower().endswith(".pdf")]
    missing = []

    for prefix in rtd.PREFIX_DICT.values():
        found = any(f.startswith(prefix) for f in existing_files)
        if not found:
            missing.append(prefix)

    if check_all_files:
        if missing:
            print(f"Missing files in {file}: {', '.join(missing)}")
            return False
        else:
            print(f"All required files found for {file}")
            return True
    else:
        return missing

def queue(folder_path):
    #Idea: Queue up the diles in the reuqired order for when the merge function is preformed 
    queue = deque()
    for student_name in os.listdir(folder_path):
        student_folder = os.path.join(folder_path, student_name)
        if not os.path.isdir(student_folder):
            continue

        pdfs = [f for f in os.listdir(student_folder) if f.lower().endswith(".pdf")]
        if pdfs:
            queue.append(student_folder)

    print(f"Queued {len(queue)} student folders for merging.")
    return queue


def file_merge(student_folder, output_folder):
    #the actual file merging process
    merger = PdfWriter()
    existing_pdfs = [f for f in os.listdir(student_folder) if f.lower().endswith(".pdf")]
    student_name = os.path.basename(student_folder).strip()

    if not existing_pdfs:
        print(f"No PDFs found to merge in {student_folder}")
        return None

    sorted_pdfs = []
    for prefix in rtd.PREFIX_DICT.values():
        for file in existing_pdfs:
            if file.startswith(prefix):
                sorted_pdfs.append(file)

    for file in existing_pdfs:
        if file not in sorted_pdfs:
            sorted_pdfs.append(file)

    merged_output_path = helper.generate_file_path_and_name(output_folder, f"{student_name}_Complete", "pdf", overwrite=True)

    for pdf in sorted_pdfs:
        pdf_path = os.path.join(student_folder, pdf)
        try:
            merger.append(pdf_path)
        except Exception as err:
            print(f"Failed to merge {pdf}: {err}")

    merger.write(merged_output_path)
    merger.close()

#    print(f"Merged PDF created: {merged_output_path}")
    return merged_output_path

def merge_all_students(base_input_folder, output_folder):
    student_queue = queue(base_input_folder)
    while student_queue:
        student_folder = student_queue.popleft()
        verify_files(student_folder)
        file_merge(student_folder, output_folder)

#seperate debug process now
if __name__ == "__main__":
    try:
        script_directory = helper.folder_lookup([])
        parent_directory = os.path.abspath(os.path.join(script_directory, rtd.GLOBAL_FILE_SEARCH_LEVEL))

        input_directory = os.path.join(parent_directory, rtd.SCRIPT_OUTPUT_FOLDER, rtd.STUDENT_OUTPUT_FOLDERS)
        output_directory = os.path.join(parent_directory, rtd.SCRIPT_OUTPUT_FOLDER, rtd.STUDENT_OUTPUT_FOLDERS)

        print("Starting PDF merges")
        merge_all_students(input_directory, output_directory)
        print("All student PDFs merged successfully")

    except Exception as err:
        print(f"Error during merging: {err}")
