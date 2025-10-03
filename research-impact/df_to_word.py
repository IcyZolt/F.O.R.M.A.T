from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
import raw_to_df as rtd
import helper_methods as helper
from datetime import datetime

garbage_response_list = [None, "n/a", ""]
REPORT_TITLE = "2025 Student Research Forum"
REPORT_MAIN_HEADING = "April 17, University Union"
REPORT_DESCRIPTION = "This is a list titles of all the presentations at the Forum. \
        Presentations are organized by academic college, and within each college alphabetically by the \
        last name of the lead presenter."

def df_report(df, doc, doc_type):
    for index, row in df.iterrows():
        content = doc.add_paragraph('')

        match doc_type: 
            case "Cover":
                print("cover page random text work on later")
            case "Summary":
                print("summary page random text work on later")


def cover_page(name):
    word_outFile = helper.generate_file_path_and_name('OUTPUT', f'Cover{name}','docx')

    
def summary_page(name):
    word_outFile = helper.generate_file_path_and_name('OUTPUT', f'Summary{name}_Docs_Session_Output','docx')



#Old Stuff            
