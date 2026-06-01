import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
import raw_to_df as rtd
import helper_methods as helper
from datetime import datetime

garbage_response_list = [None, "n/a", ""]
TEMPLATE_PATH = 'assets/OURCI Template.docx'  # Set to 'template.docx' to use a template for Word generation
REPORT_TYPE = "Oral" #"Poster", "Oral", "Full", or "" (empty field)
REPORT_NAME = "Poster Session 2026"
REPORT_TITLE = "2026 Student Research Forum"
REPORT_MAIN_HEADING = "April 23, University Union"
REPORT_DESCRIPTION = "This is a list titles of all the presentations at the Forum. \
        Presentations are organized by academic college, and within each college alphabetically by the last name of the lead presenter."

def df_report(df, doc, abstract=True, support=True, info='None'):
    for index, row in df.iterrows():
        content = doc.add_paragraph('')
        content.add_run(f"{row['Project Title']}\n").bold = True
        if row['Collaborators'] == "" or row['Collaborators'] == 'n/a'.casefold():
            content.add_run("Student researcher: ")
            content.add_run(row['Name']+"\n").italic = True
        else:
            content.add_run("Student researchers: ")
            content.add_run(row['Name'] + ",").italic = True
            content.add_run(" " + row['Collaborators']+"\n").italic = True 
        
        faculty_list = [str(row[f]).strip() for f in ['Faculty', 'Faculty2', 'Faculty3']
                        if pd.notna(row[f]) and str(row[f]).strip() not in ("", "nan")]
        if len(faculty_list) <= 1:
            content.add_run("Faculty mentor: ")
            content.add_run(faculty_list[0] if faculty_list else "").italic = True
        else:
            content.add_run("Faculty mentors: ")
            content.add_run(", ".join(faculty_list)).italic = True
            
        content.paragraph_format.space_after = Inches(0)
        content.paragraph_format.keep_with_next = True
            
        content = doc.add_paragraph('')
        
        if helper.SESSION_DATA_AVAILABLE and helper.TIME_DATA_AVAILABLE:
            if info == 'Session':
                if 'Session' in row['Session'] and row['Time_Number']:
                    try:
                        formatted_time = datetime.strptime(row['Time_Number'],"%I:%M:%S")
                        content.add_run(f"Presenting at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                    except ValueError:
                        try:
                            formatted_time = datetime.strptime(row['Time_Number'],"%I:%M")
                            content.add_run(f"Presenting at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                        except ValueError:
                            content.add_run(f"Presenting at {row['Time_Number']}\n")
                elif 'Poster' in row['Session'] and row['Time_Number']:
                    content.add_run(f"Poster #{row['Time_Number']}\n")
                    content.add_run("")
            if info == 'Full':
                if 'Session' in row['Session'] and row['Time_Number']:
                    try:
                        formatted_time = datetime.strptime(row['Time_Number'],"%I:%M:%S")
                        content.add_run(f"Oral presentation in {helper.session_info(row['Session'])} at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                    except ValueError:
                        try:
                            formatted_time = datetime.strptime(row['Time_Number'],"%I:%M")
                            content.add_run(f"Oral presentation in {helper.session_info(row['Session'])} at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                        except ValueError:
                            content.add_run(f"Oral presentation in {helper.session_info(row['Session'])} at {row['Time_Number']}\n")
                elif 'Poster' in row['Session'] and row['Time_Number']:
                    content.add_run(f"Poster presentation, {helper.session_info(row['Session'])}, Poster #{row['Time_Number']}\n")
        
        if abstract:
            run = content.add_run("Abstract. ")
            run.bold = True
            font = run.font
            font.size = Pt(10)
            run = content.add_run(row['Abstract'].replace("\n",""))
            font = run.font
            font.size = Pt(10)
            content = doc.add_paragraph('') 
                
        if support and row['Support'] != "":
            run = content.add_run("Acknowledgements. ")
            font = run.font
            run.italic = True
            font.size = Pt(10)
            run = content.add_run(row['Support'].replace("\n","")+"\n")
            font = run.font
            font.size = Pt(10)
            
def raw_poster_session_report(df, doc):
    for index, row in df.iterrows():
        record = doc.add_paragraph('')
        collaborators = row["Collaborators"]
        presenter_text = row["Name"] + (", " + collaborators if collaborators and collaborators not in (None, "", "n/a") else "")
        record.add_run(presenter_text + ". ")
        record.add_run(row["Need poster"] + "\n").bold == True
        record.add_run(row["Project Title"])
        
def clean_poster_session_report(df, doc):
    table = doc.add_table(1,3)
    table.style='Light Shading'
    tab_row = table.rows[0].cells
    tab_row[0].add_paragraph("Poster #")
    tab_row[0].width = Inches(0.8)
    tab_row[1].add_paragraph("Student")
    tab_row[1].width = Inches(2.2)
    tab_row[2].add_paragraph("Presentation title")
    tab_row[2].width = Inches(3)
    
    for index, row in df.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].add_paragraph(str(row["Time_Number"]) if row["Time_Number"] else "")
        collaborators = row["Collaborators"]
        if collaborators and collaborators not in (None, "", "n/a"):
            presenter_text = row["Name"] + ", " + collaborators
        else:
            presenter_text = row["Name"]
        row_cells[1].add_paragraph(presenter_text)
        row_cells[2].add_paragraph(row["Project Title"]+ "\n")

def clean_oral_session_report(df, doc):
    table = doc.add_table(1,3)
    table.style='Light Shading'
    tab_row = table.rows[0].cells
    tab_row[0].add_paragraph("Time")
    tab_row[0].width = Inches(0.8)
    tab_row[1].add_paragraph("Student")
    tab_row[1].width = Inches(2.2)
    tab_row[2].add_paragraph("Presentation title")
    tab_row[2].width = Inches(3)
    
    for index, row in df.iterrows():
        row_cells = table.add_row().cells
        time_val = str(row["Time_Number"]) if row["Time_Number"] else ""
        if time_val:
            try:
                try:
                    formatted_time = datetime.strptime(time_val, "%I:%M:%S")
                except ValueError:
                    formatted_time = datetime.strptime(time_val, "%I:%M")
                time_val = f"{formatted_time.hour}:{formatted_time.minute:02d}"
            except ValueError:
                pass
        row_cells[0].add_paragraph(time_val)
        collaborators = row["Collaborators"]
        if collaborators and collaborators not in (None, "", "n/a"):
            presenter_text = row["Name"] + ", " + collaborators
        else:
            presenter_text = row["Name"]
        row_cells[1].add_paragraph(presenter_text)
        row_cells[2].add_paragraph(row["Project Title"]+ "\n")  
                                      
def custom_report(df, title, description = "", session_list = False, abstracts = False, template_path = None, session_type = "Poster"):           
    if template_path:
        document = Document(template_path)
    else:
        document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)
    document.add_heading(REPORT_DESCRIPTION,0)
    document.add_heading(REPORT_MAIN_HEADING,1)
    document.add_heading(description, 1)
    
    match session_list:
        case True:
            word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}_Docs_Session_Output','docx')
            if session_type == "Oral":
                clean_oral_session_report(df, document)
            else:
                clean_poster_session_report(df, document)    
            document.save(word_outFile)      
        case False:
            word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}_Docs_Detailed_Output','docx')
            df_report(df, document, abstract=abstracts, info = 'Session')
            document.save(word_outFile)  

#Define some custom reports:
def full_report(organize = 'College', template_path = None):
    word_outFile = helper.generate_file_path_and_name('(Output)', 'Full_Docs_Output','docx')
    
    if template_path:
        document = Document(template_path)
    else:
        document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)

    document.add_heading(REPORT_TITLE,0)
    document.add_heading(REPORT_MAIN_HEADING + "\n",1).italic = True

    if organize == 'College':          
        document.add_paragraph(REPORT_DESCRIPTION)
 
        for college_name in helper.college_list:
            college_data =  rtd.clean_df[(rtd.clean_df['Faculty College'] == college_name) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
            college_data['LastName'] = college_data['Name'].astype(str).str.split().str[-1]
            college_data = college_data.sort_values(by='LastName')
            document.add_heading(helper.header_name(college_name), 1) 
            df_report(college_data, document, abstract=True)
    else:
        df_report(rtd.clean_df[rtd.clean_df['Faculty College'] != 'NA'], document, abstract=True)
    
    document.save(word_outFile)
    print(f"Word file saved to {word_outFile}")

def sessions_report(template_path=None):
    oral_sessions = helper.ORAL_SESSIONS
    poster_sessions = helper.POSTER_SESSIONS

    if helper.SESSION_DATA_AVAILABLE:
        for session in oral_sessions:
            session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
            session_data = session_data.sort_values(by='Time_Number') if helper.TIME_DATA_AVAILABLE else session_data
            custom_report(session_data, session, f"{helper.session_name(session)}", abstracts=True, template_path=template_path, session_type="Oral")
        
        for session in poster_sessions:
            session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
            session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
            session_data = session_data.sort_values(by='LastName')
            custom_report(session_data, session, f"{helper.session_name(session)}", abstracts=True, template_path=template_path, session_type="Poster")
    else:
        #toggle fallback
        print("Warning: helper.SESSION_DATA_AVAILABLE is False. Generating combined report for all sessions.")
        all_data = rtd.clean_df[rtd.clean_df['Faculty College'] != 'NA'].copy()
        all_data['LastName'] = all_data['Name'].astype(str).str.split().str[-1]
        all_data = all_data.sort_values(by='LastName')
        custom_report(all_data, "All_Sessions", "All Sessions (session data not yet available)", abstracts=True, template_path=template_path)

def specific_session_report(type, template_path=None):
    oral_sessions = helper.ORAL_SESSIONS
    poster_sessions = helper.POSTER_SESSIONS

    if helper.SESSION_DATA_AVAILABLE:
        match type:
            case "Oral":
                for session in oral_sessions:
                    session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                    session_data = session_data.sort_values(by='Time_Number') if helper.TIME_DATA_AVAILABLE else session_data
                    custom_report(session_data, session, f"{helper.session_name(session)}", session_list=True, abstracts=True, template_path=template_path, session_type="Oral")
            case "Poster":
                for session in poster_sessions:
                    session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                    session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
                    session_data = session_data.sort_values(by='LastName')
                    custom_report(session_data, session, f"{helper.session_name(session)}", session_list=True, abstracts=True, template_path=template_path, session_type="Poster")
    else:
        #another fallback
        print(f"Warning: helper.SESSION_DATA_AVAILABLE is False. Filtering by 'Presentation Type' instead of assigned Session.")
        match type:
            case "Oral":
                fallback_data = rtd.clean_df[(rtd.clean_df['Presentation Type'].str.contains('Oral', case=False, na=False)) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                fallback_data['LastName'] = fallback_data['Name'].astype(str).str.split().str[-1]
                fallback_data = fallback_data.sort_values(by='LastName')
                custom_report(fallback_data, "Oral_All", "Oral Presentations (session data not yet available)", session_list=True, abstracts=True, template_path=template_path, session_type="Oral")
            case "Poster":
                fallback_data = rtd.clean_df[(rtd.clean_df['Presentation Type'].str.contains('Poster', case=False, na=False)) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                fallback_data['LastName'] = fallback_data['Name'].astype(str).str.split().str[-1]
                fallback_data = fallback_data.sort_values(by='LastName')
                custom_report(fallback_data, "Poster_All", "Poster Presentations (session data not yet available)", session_list=True, abstracts=True, template_path=template_path, session_type="Poster")

if REPORT_TYPE == "":
    sessions_report(template_path=TEMPLATE_PATH)
elif REPORT_TYPE == "Full":
    full_report(template_path=TEMPLATE_PATH)
else:
    specific_session_report(REPORT_TYPE, template_path=TEMPLATE_PATH)