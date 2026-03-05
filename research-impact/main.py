import raw_to_df as rtd
import df_to_word as word
import helper_methods as helper
import conversion as convert_process
import merge as merge_process

import subprocess
import os
import shutil


specific_student_list = [] #later experimental thing

def main(debug = False):
    try:
        script_directory = helper.folder_lookup([])
        parent_directory = os.path.abspath(os.path.join(script_directory, ".."))

        if debug == True:
            word.create_dummy_submission_files(rtd.clean_df, parent_directory)
            
        #Joseph's workspase is set up so that "OUTPUT" and all necessary folder directories are outside the script directory
        #adjust above line as needed to get expected results (add/remove period [1-2]).
        
        input_directory = os.path.join(parent_directory, rtd.SCRIPT_OUTPUT_FOLDER, rtd.STUDENT_OUTPUT_FOLDERS)
        output_directory = os.path.join(parent_directory, rtd.SCRIPT_OUTPUT_FOLDER, rtd.STUDENT_OUTPUT_FOLDERS)
        os.makedirs(output_directory, exist_ok=True)
        
        print("Generating Word Reports...")
        word.df_report(rtd.clean_df, doc_type="Complete")

        print("Organizing and Converting Files...")
        convert_process.create_name_folders(parent_directory)

        for folder_name in rtd.SUBMISSION_FOLDER_LIST:
            folder_path = os.path.join(parent_directory, folder_name)

            if not os.path.isdir(folder_path):
                print(f"Warning: Folder not found: {folder_path}")
                continue

            word_files = convert_process.grab_files(folder_path,'.docx')
            
            if word_files:
                convert_process.pdf_processing(word_files)
            
            pdf_files = convert_process.grab_files(folder_path,'.pdf')            

            convert_process.file_processing(pdf_files, output_directory, rtd.PREFIX_DICT[folder_name])

        print("Starting PDF merges...")
        merge_process.merge_all_students(input_directory, output_directory)
        print("All student PDFs merged successfully")

    except Exception as err:
        print(f"Error during process: {err}")

if __name__ == "__main__":
    main()

