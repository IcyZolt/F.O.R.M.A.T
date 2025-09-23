from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import raw_to_df as rtd
import helper_methods as helper
from datetime import datetime

garbage_response_list = [None, "n/a", ""]
REPORT_TYPE = "Full" #"Poster", "Oral", "Full", or "" (empty field)
REPORT_NAME = "Summer Conference"
REPORT_TITLE = "2025 Student Summer Conference"
REPORT_MAIN_HEADING = "Month XX, Undergraduate"
REPORT_DESCRIPTION = "This is a list titles of all the presentations at the Forum. \
        Presentations are organized by academic college, and within each college alphabetically by the \
        last name of the lead presenter."

from datetime import datetime
from docx.shared import Pt

def df_report(df, doc, abstract=True, location=True, info='None'):
    last_session = None

    for index, row in df.iterrows():
        current_session = row['Session']

        if current_session != last_session:
            if last_session is not None:
                doc.add_page_break()

            heading = doc.add_paragraph('')

            char = "A"
            if 'A' in current_session or 'B' in current_session:
                heading_run = heading.add_run(f"Main Floor, Poster Session {current_session}")
            else:
                heading_run = heading.add_run(f"Session {char}, Room #{current_session}")

            char = chr(ord(char) + 1) if char != 'Z' else 'A'

            heading_run.bold = True
            heading_run.font.size = Pt(14)
            last_session = current_session

        content = doc.add_paragraph('')

        if 'A' in current_session or 'B' in current_session:
            content.add_run(f"Poster number {row['Time']}: ")
        else:
            formatted_time = datetime.strptime(row['Time'], "%I:%M:%S")
            content.add_run(f"Presenting at {formatted_time.hour}:{formatted_time.minute:02d}pm: ")

        content.add_run(f"{row['Project Title']}\n").bold = True
        content.add_run("Student researcher: ")
        content.add_run(row['Name'] + "\n").italic = True

        if row['Faculty2'] == "":
            content.add_run("Faculty mentor: ")
            content.add_run(row['Faculty']).italic = True
        else:
            content.add_run("Faculty mentors: ")
            content.add_run(", ".join(filter(None, row[['Faculty', 'Faculty2', 'Faculty3']]))).italic = True

        dept_list = row[['Faculty Dept', 'Faculty dept 2', 'Faculty dept 3']]
        content.add_run("; ".join(f"{fac} ({dept})" for fac, dept in zip(row[['Faculty', 'Faculty2', 'Faculty3']],row[['Faculty Dept', 'Faculty dept 2', 'Faculty dept 3']]) if fac))
        if abstract:
            abstract_text = doc.add_paragraph('')
            run = abstract_text.add_run("Abstract. ")
            run.bold = True
            run.font.size = Pt(10)
            run = abstract_text.add_run(row['Abstract'].replace("\n", ""))
            run.font.size = Pt(10)

        if location and row['Location'] != "":
            location_text = doc.add_paragraph('')
            run = location_text.add_run("Place of Research: ")
            run.italic = True
            run.font.size = Pt(10)
            run = location_text.add_run(row['Location'].replace("\n", "") + "\n")
            run.font.size = Pt(10)


def raw_poster_session_report(df, doc):
    for index, row in df.iterrows():
        record = doc.add_paragraph('')
        record.add_run(row["Name"])
        record.add_run(row["Need poster"] + "\n").bold == True
        record.add_run(row["Project Title"])
        
def clean_poster_session_report(df, doc):
    table = doc.add_table(1,3)
    table.style='Light Shading'
    tab_row = table.rows[0].cells
    tab_row[0].add_paragraph("Presenters")
    tab_row[0].width = Inches(3)
    tab_row[1].add_paragraph("Presentation title")
    tab_row[1].width = Inches(3)
    
    for index, row in df.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].add_paragraph(row["Name"])
        row_cells[1].add_paragraph(row["Project Title"]+ "\n") 
                                      
def custom_report(df, title, description = "", session_list = False):           
    document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)
    document.add_heading(REPORT_DESCRIPTION,0)
    document.add_heading(REPORT_MAIN_HEADING,1)
    document.add_heading(description, 1)
    
    match session_list:
        case True:
            word_outFile = helper.generate_file_path_and_name('OUTPUT', f'{title}_Docs_Session_Output','docx')
            clean_poster_session_report(df, document)    
            document.save(word_outFile)      
        case False:
            word_outFile = helper.generate_file_path_and_name('OUTPUT', f'{title}_Docs_Detailed_Output','docx')
            df_report(df, document, info = 'Session')
            document.save(word_outFile)  

# Define some custom reports:
def full_report(organize = 'Name'):
    word_outFile = helper.generate_file_path_and_name('OUTPUT', 'Full_Docs_Output','docx')
    
    document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)

    document.add_heading(REPORT_TITLE,0)
    document.add_heading(REPORT_MAIN_HEADING + "\n",1).italic = True
    df_report(rtd.clean_df, document, abstract=False, location=False)
    document.save(word_outFile)
    print(f"Word file saved to {word_outFile}")

def sessions_report():
    room_sessions = ["160", "162", "165", "264", "266"]
    for session in room_sessions:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        session_data = session_data.sort_values(by='Time')
        custom_report(session_data, session, f"{helper.session_name(session)}")
    
    poster_sessions = ['Poster A', 'Poster B']
    for session in poster_sessions:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
        session_data = session_data.sort_values(by='LastName')
        custom_report(session_data, session, f"{helper.session_name(session)}")

def specific_session_report(type):
    room_sessions = ["160", "162", "165", "264", "266"]
    poster_sessions = ['Poster A', 'Poster B'] 
    match type:
        case "Oral":
            for session in room_sessions:
                session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
                print(session_data)
                session_data = session_data.sort_values(by='Time')
                custom_report(session_data, session, f"{helper.session_name(session)}", session_list = True)
        case "Poster":
            for session in poster_sessions:
                session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
                session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
                session_data = session_data.sort_values(by='LastName')
                custom_report(session_data, session, f"{helper.session_name(session)}", session_list = True)

if REPORT_TYPE == "":
    sessions_report()
elif REPORT_TYPE == "Full":
    full_report()
else:
    specific_session_report(REPORT_TYPE)

