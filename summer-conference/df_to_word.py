import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import raw_to_df as rtd
import helper_methods as helper

garbage_response_list = [None, "n/a", ""]
TEMPLATE_PATH = 'assets/OURCI Template.docx'  # set to None to skip the template
REPORT_TYPE = "Full"  # "Poster", "Oral", "Full", or "" (empty field = all session reports)
REPORT_NAME = "Summer Conference"
REPORT_TITLE = "2025 Student Summer Conference"
REPORT_MAIN_HEADING = "Month XX, Undergraduate Research Center at 10 West"
REPORT_DESCRIPTION = "This is a list of presentation titles and abstracts from the 2025 Student Summer Conference. \
    Presentations are organized by session, and within each session alphabetically by the last name of the lead presenter."

def faculty_list(row):
    return [str(row[f]).strip() for f in ['Faculty', 'Faculty2', 'Faculty3']
            if pd.notna(row[f]) and str(row[f]).strip() not in ("", "nan", "N/A")]

def session_line(row):
    if not helper.SESSION_DATA_AVAILABLE:
        return ""
    session = str(row['Session'])
    time_val = str(row['Time_Number']) if helper.TIME_DATA_AVAILABLE else ""

    if 'Poster' in session:
        if helper.TIME_DATA_AVAILABLE and time_val:
            return f"Poster presentation, {helper.session_info(session)}, Poster #{time_val}"
        return f"Poster presentation, {helper.session_info(session)}"

    if helper.TIME_DATA_AVAILABLE and time_val:
        return f"Oral presentation in {helper.session_info(session)} at {helper.display_time(time_val)}"
    return f"Oral presentation in {helper.session_info(session)}"

def df_report(df, doc, info='None'):
    for index, row in df.iterrows():
        content = doc.add_paragraph('')
        if str(row['Session']) in helper.ORAL_SESSIONS:
            time_val = helper.display_time(row['Time_Number']) if helper.TIME_DATA_AVAILABLE else ""
            label = f"Talk Time: {time_val}: " if time_val else "Talk: "
        else:
            label = f"Poster #{row['Poster Number']}: "
        run = content.add_run(label)
        run.bold = True
        content.add_run(f"{row['Project Title']}\n")

        content.add_run("Student Research: ")
        student = content.add_run(f"{row['Name']}\n")
        student.italic = True

        faculty = str(row['Faculty Name']).strip()
        if faculty and not faculty.lower().startswith(('dr.', 'dr ', 'professor', 'prof.', 'prof ')):
            faculty = "Dr. " + faculty
        content.add_run("Faculty Mentor: ")
        mentor = content.add_run(faculty)
        mentor.italic = True
        content.add_run(f" ({str(row['Faculty Department']).strip()})\n")

def clean_poster_session_report(df, doc):
    table = doc.add_table(1, 3)
    table.style = 'Light Shading'
    tab_row = table.rows[0].cells
    tab_row[0].add_paragraph("Poster #")
    tab_row[0].width = Inches(0.8)
    tab_row[1].add_paragraph("Student")
    tab_row[1].width = Inches(2.2)
    tab_row[2].add_paragraph("Presentation title")
    tab_row[2].width = Inches(3)

    for index, row in df.iterrows():
        row_cells = table.add_row().cells
        poster = str(row.get("Poster Number", ""))
        row_cells[0].add_paragraph(poster)
        row_cells[1].add_paragraph(row["Name"])
        row_cells[2].add_paragraph(row["Project Title"] + "\n")

def clean_oral_session_report(df, doc):
    table = doc.add_table(1, 3)
    table.style = 'Light Shading'
    tab_row = table.rows[0].cells
    tab_row[0].add_paragraph("Time")
    tab_row[0].width = Inches(0.8)
    tab_row[1].add_paragraph("Student")
    tab_row[1].width = Inches(2.2)
    tab_row[2].add_paragraph("Presentation title")
    tab_row[2].width = Inches(3)

    for index, row in df.iterrows():
        row_cells = table.add_row().cells
        time_val = helper.display_time(str(row["Time_Number"])) if helper.TIME_DATA_AVAILABLE else ""
        row_cells[0].add_paragraph(time_val)
        row_cells[1].add_paragraph(row["Name"])
        row_cells[2].add_paragraph(row["Project Title"] + "\n")

def custom_report(df, title, description="", session_list=False, abstracts=False, template_path=None, session_type="Poster"):
    if template_path:
        document = Document(template_path)
    else:
        document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)
    document.add_heading(REPORT_DESCRIPTION, 0)
    document.add_heading(REPORT_MAIN_HEADING, 1)
    document.add_heading(description, 1)

    match session_list:
        case True:
            word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}_Docs_Session_Output', 'docx')
            if session_type == "Oral":
                clean_oral_session_report(df, document)
            else:
                clean_poster_session_report(df, document)
            document.save(word_outFile)
        case False:
            word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}_Docs_Detailed_Output', 'docx')
            df_report(df, document, info='Session')
            document.save(word_outFile)

def full_report(template_path=None):
    word_outFile = helper.generate_file_path_and_name('(Output)', 'Full_Docs_Output', 'docx')

    if template_path:
        document = Document(template_path)
    else:
        document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)

    document.add_heading(REPORT_TITLE, 0)
    document.add_heading(REPORT_MAIN_HEADING + "\n", 1).italic = True

    for session in helper.sessions_list:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        if len(session_data) == 0:
            continue
        session_data = session_data.sort_values(by='Poster Number')
        document.add_heading(helper.session_name(session).strip(), 1)
        df_report(session_data, document)

    document.save(word_outFile)
    print(f"Word file saved to {word_outFile}")

def sessions_report(template_path=None):
    if not helper.SESSION_DATA_AVAILABLE:
        print("Warning: helper.SESSION_DATA_AVAILABLE is False. Generating a single combined report.")
        all_data = rtd.clean_df.copy()
        all_data['LastName'] = all_data['Name'].astype(str).str.split().str[-1]
        all_data = all_data.sort_values(by='LastName')
        custom_report(all_data, "All_Sessions", "All Sessions (session data not yet available)",
                      abstracts=True, template_path=template_path)
        return

    for session in helper.ORAL_SESSIONS:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        if helper.TIME_DATA_AVAILABLE:
            session_data = session_data.sort_values(by='Time_Number')
        custom_report(session_data, session, f"{helper.session_name(session)}",
                      session_list=True, abstracts=False, template_path=template_path, session_type="Oral")

    for session in helper.POSTER_SESSIONS:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
        session_data = session_data.sort_values(by='LastName')
        custom_report(session_data, session, f"{helper.session_name(session)}",
                      session_list=True, abstracts=False, template_path=template_path, session_type="Poster")

def specific_session_report(type, template_path=None):
    if not helper.SESSION_DATA_AVAILABLE:
        print(f"Warning: helper.SESSION_DATA_AVAILABLE is False. Generating all-session report instead.")
        sessions_report(template_path=template_path)
        return

    sessions = helper.ORAL_SESSIONS if type == "Oral" else helper.POSTER_SESSIONS
    for session in sessions:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        if type == "Oral" and helper.TIME_DATA_AVAILABLE:
            session_data = session_data.sort_values(by='Time_Number')
        else:
            session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
            session_data = session_data.sort_values(by='LastName')
        custom_report(session_data, session, f"{helper.session_name(session)}",
                      session_list=True, abstracts=False, template_path=template_path, session_type=type)

if REPORT_TYPE == "":
    sessions_report(template_path=TEMPLATE_PATH)
elif REPORT_TYPE == "Full":
    full_report(template_path=TEMPLATE_PATH)
else:
    specific_session_report(REPORT_TYPE, template_path=TEMPLATE_PATH)