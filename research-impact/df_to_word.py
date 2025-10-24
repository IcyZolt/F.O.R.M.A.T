from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
import raw_to_df as rtd
import helper_methods as helper


def df_report(df, doc_type):
    doc = Document()
    match doc_type:
        case "Cover":
            print("Cover Pages...")
            cover_page(df, doc)

        case "Summary":
            print("Summary Pages...")
            summary_page(df, doc)

        case "Complete":
            print("Complete Pages...")
            complete_page(df, doc)
            
        case "All":
            print("ALL Pages...")
            df_report(df, "Cover")
            print("Cover Pages Generated")

            df_report(df, "Summary",)
            print("Summary Pages Generated")

        case _:
            raise ValueError(f"Unknown doc_type: {doc_type}")
        
def cover_page(df, doc):
    for index, row in df.iterrows():
        name = row["Name"]
        word_outFile = helper.generate_file_path_and_name('(Output)', f'Cover_{name}', 'docx')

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

def summary_page(df, doc):
    for index, row in df.iterrows():
        name = row["Name"]
        word_outFile = helper.generate_file_path_and_name('(Output)', f'Summary_{name}', 'docx')

        title = doc.add_heading(row['Project Title'])
        abstract_text = row['Abstract']
        doc.add_paragraph(abstract_text)
        doc.save(word_outFile)

def complete_page(df, doc):
    for index, row in df.iterrows():
        name = row["Name"]
        word_outFile = helper.generate_file_path_and_name('(Output)', f'Complete_{name}', 'docx')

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
        abstract_text = row['Abstract']
        doc.add_paragraph(abstract_text)

        doc.save(word_outFile)

df_report(rtd.clean_df, doc_type="All")

#testing & debug
def create_dummy_word_files(df):
    count = 0
    for name in df['Name']:
        doc = Document()
        
        doc.add_paragraph(f"This is a dummy Word document for: {name}")
        
        safe_name = name
        
        file_path = helper.generate_file_path_and_name("(Output)", safe_name, 'docx', file_update=False)
        
        doc.save(file_path)

    print("Word files created in (OUTPUT) folder.")




