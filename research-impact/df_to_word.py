from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
import raw_to_df as rtd
import helper_methods as helper
import os

SUMMARY_FOLDER = os.path.join("(Output)", "Summaries")
os.makedirs(SUMMARY_FOLDER, exist_ok=True)

def df_report(df, doc_type):
    match doc_type:
        case "Cover":
            print("Cover Pages...")
            cover_page(df)

        case "Summary":
            print("Summary Pages...")
            summary_page(df)

        case "Complete":
            print("Complete Pages...")
            complete_page(df)

        case "All":
            print("ALL Pages...")
            df_report(df, "Cover")
            print("Cover Pages Generated")

            df_report(df, "Summary")
            print("Summary Pages Generated")

        case _:
            raise ValueError(f"Unknown doc_type: {doc_type}")
        
def cover_page(df):
    for index, row in df.iterrows():

        doc = Document()   # ← NEW DOCUMENT HERE

        name = row["Name"]
        word_outFile = helper.generate_file_path_and_name(SUMMARY_FOLDER, f'Cover_{name}', 'docx')

        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        title = paragraph.add_run("Research Impact Award Application")
        title.bold = True
        title.font.size = Pt(24)

        name_run = paragraph.add_run(f"\nStudent: {name}")
        name_run.font.size = Pt(16)

        faculty_run = paragraph.add_run(f"\nFaculty Mentor(s): {row['Faculty']}")
        faculty_run.font.size = Pt(12)

        doc.save(word_outFile)

def summary_page(df):
    for index, row in df.iterrows():
        doc = Document()
        name = row["Name"]
        word_outFile = helper.generate_file_path_and_name(SUMMARY_FOLDER, f'Summary_{name}', 'docx')

        doc.add_heading(row['Project Title'])
        doc.add_paragraph(row['Abstract'])

        doc.save(word_outFile)

def complete_page(df):
    for index, row in df.iterrows():

        doc = Document()

        name = row["Name"]
        word_outFile = helper.generate_file_path_and_name(SUMMARY_FOLDER, f'Complete_{name}', 'docx')

        cover = doc.add_paragraph()
        cover.alignment = WD_ALIGN_PARAGRAPH.CENTER

        title = cover.add_run("Research Impact Award Application")
        title.bold = True
        title.font.size = Pt(24)

        name_run = cover.add_run(f"\nStudent: {name}")
        name_run.font.size = Pt(16)

        faculty_run = cover.add_run(f"\nFaculty Mentor(s): {row['Faculty']}")
        faculty_run.font.size = Pt(12)

        doc.add_heading(row['Project Title'], level=1)
        doc.add_paragraph(row['Abstract'])

        doc.save(word_outFile)

df_report(rtd.clean_df, doc_type="Complete")

#testing & debug
def create_dummy_submission_files(df, base_directory):
    for folder_name in rtd.SUBMISSION_FOLDER_LIST:
        folder_path = os.path.join(base_directory, folder_name)
        os.makedirs(folder_path, exist_ok=True)

    for index, row in df.iterrows():

        name = row["Name"].strip()
        faculty = row.get("Faculty", "Faculty Name")
        project_title = row.get("Project Title", "Sample Project Title")
        abstract = row.get("Abstract", "Sample abstract text.")

        for folder_name in rtd.SUBMISSION_FOLDER_LIST:

            folder_path = os.path.join(base_directory, folder_name)
            lower_folder = folder_name.lower()

            doc = Document()

            if "application" in lower_folder:
                doc.add_heading("Research Impact Award Application", level=1)
                doc.add_paragraph(f"Student: {name}")
                doc.add_paragraph(f"Faculty Mentor(s): {faculty}")
                doc.add_heading(project_title, level=2)
                doc.add_paragraph(abstract)

            elif "resume" in lower_folder:
                doc.add_heading(name, level=1)
                doc.add_paragraph("Education:")
                doc.add_paragraph("• B.S. in Computer Science (Expected 2026)")
                doc.add_paragraph("\nExperience:")
                doc.add_paragraph("• Research Assistant")
                doc.add_paragraph("• Teaching Assistant")
                doc.add_paragraph("\nSkills:")
                doc.add_paragraph("• Python")
                doc.add_paragraph("• Data Analysis")
                doc.add_paragraph("• Technical Writing")

            elif "recommend" in lower_folder:
                doc.add_heading("Letter of Recommendation", level=1)
                doc.add_paragraph(
                    f"I am pleased to recommend {name} for the Research Impact Award."
                )
                doc.add_paragraph(
                    "They demonstrate exceptional academic and research capability."
                )
                doc.add_paragraph("\nSincerely,")
                doc.add_paragraph(faculty)

            else:
                doc.add_paragraph(f"Dummy file for {name} in {folder_name}")

            file_name = f"{name}.docx"
            file_path = os.path.join(folder_path, file_name)

            doc.save(file_path)

        print(f"Created submission files for: {name}")

    print("\nAll dummy submission files created inside submission folders.")




