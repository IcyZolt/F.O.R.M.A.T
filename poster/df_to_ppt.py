import pandas as pd
from pptx import Presentation
from docx.shared import Inches, Pt
import raw_to_df as rtd
import helper_methods as helper
from datetime import datetime
from lxml import etree

POWERPOINT_THEME = "assets/TU-Empty.pptx" #Leave blank if not using a theme
POWERPOINT_NAME = "CURE 2025"
REPORT_TYPE = "" #"Poster", "Oral", or "" (empty field)

def add_run(paragraph, text, bold=False, italic=False):
    run = paragraph.add_run()
    run.text = text
    run.font.bold = bold
    run.font.italic = italic
    run.font.size = Pt(14)
    paragraph.bullet = False

def powerpoint_report(df, pptx_title, info = 'Session'):
    powerpoint_outfile = helper.generate_file_path_and_name('(Output)', f'{pptx_title}_Powerpoint_Output','pptx')
    
    prs = Presentation(POWERPOINT_THEME)
    #Note: You can use custom themes as long as it's saved as an empty powerpoint 
    #(using raw theme formats directly (.potx) throws an error)
    
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = pptx_title + " Powerpoint Report"
    
    slide_layout = prs.slide_layouts[1]
    entries_per_slide = 3
    num_entries = len(df)

    for i in range(0, num_entries, entries_per_slide):
        slide = prs.slides.add_slide(slide_layout)
        title = slide.shapes.title
        content = slide.shapes.placeholders[1]
        title.text = pptx_title + " Presentations"
        title.text_frame.paragraphs[0].font.size = Pt(20) 
        text_frame = content.text_frame
        text_frame.clear() 

        for j in range(i, min(i + entries_per_slide, num_entries)):
            row = df.iloc[j]
            p = content.text_frame.add_paragraph()
            p.bullet = False

            add_run(p, f"{row['Project Title']}\n", italic = True)
            if row['Collaborators'] == "" or row['Collaborators'] == 'n/a'.casefold():
                add_run(p, "Student researcher: ")
                add_run(p, row['Name']+"\n", bold = True)
            else:
                add_run(p, "Student researchers: ")
                add_run(p, row['Name'] + ", " + row['Collaborators']+"\n", bold = True)
            
            faculty_list = [str(row[f]).strip() for f in ['Faculty', 'Faculty2', 'Faculty3']
                            if pd.notna(row[f]) and str(row[f]).strip() not in ("", "nan")]
            if len(faculty_list) <= 1:
                add_run(p, "Faculty mentor: ")
                add_run(p, (faculty_list[0] if faculty_list else "") + "\n", italic=True)
            else:
                add_run(p, "Faculty mentors: ")
                add_run(p, ", ".join(faculty_list) + "\n", italic=True)
            
            if helper.SESSION_DATA_AVAILABLE and helper.TIME_DATA_AVAILABLE:
                if info == 'Session':
                    if 'Session' in row['Session'] and row['Time_Number']:
                        try:
                            formatted_time = datetime.strptime(row['Time_Number'],"%I:%M:%S")
                            add_run(p, f"Presenting at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                        except ValueError:
                            try:
                                formatted_time = datetime.strptime(row['Time_Number'],"%I:%M")
                                add_run(p, f"Presenting at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                            except ValueError:
                                add_run(p, f"Presenting at {row['Time_Number']}\n")
                    elif 'Poster' in row['Session'] and row['Time_Number']:
                        add_run(p, f"Poster #{row['Time_Number']}\n")
                        
                if info == 'Full':
                    if 'Session' in row['Session'] and row['Time_Number']:
                        try:
                            formatted_time = datetime.strptime(row['Time_Number'],"%I:%M:%S")
                            add_run(p, f"Oral presentation in {helper.session_info(row['Session'])} at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                        except ValueError:
                            try:
                                formatted_time = datetime.strptime(row['Time_Number'],"%I:%M")
                                add_run(p, f"Oral presentation in {helper.session_info(row['Session'])} at {formatted_time.hour}:{formatted_time.minute:02d}pm\n")
                            except ValueError:
                                add_run(p, f"Oral presentation in {helper.session_info(row['Session'])} at {row['Time_Number']}\n")
                    elif 'Poster' in row['Session'] and row['Time_Number']:
                        add_run(p, f"Poster presentation, {helper.session_info(row['Session'])}, Poster #{row['Time_Number']}\n")  
                    
        for paragraph in content.text_frame.paragraphs:
            if paragraph._pPr is None:
                paragraph._pPr = etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
            paragraph._pPr.insert(0, etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}buNone"))
            
    prs.save(powerpoint_outfile)
                                       
def ppt_session_report():
    oral_sessions = helper.ORAL_SESSIONS
    poster_sessions = helper.POSTER_SESSIONS

    if helper.SESSION_DATA_AVAILABLE:
        for session in oral_sessions:
            session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
            session_data = session_data.sort_values(by='Time_Number') if helper.TIME_DATA_AVAILABLE else session_data
            powerpoint_report(session_data, session)

        for session in poster_sessions:
            session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
            session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
            session_data = session_data.sort_values(by='LastName')
            powerpoint_report(session_data, session)
    else:
        print("Warning: SESSION_DATA_AVAILABLE is False. Generating combined PowerPoint for all sessions.")
        all_data = rtd.clean_df[rtd.clean_df['Faculty College'] != 'NA'].copy()
        all_data['LastName'] = all_data['Name'].astype(str).str.split().str[-1]
        all_data = all_data.sort_values(by='LastName')
        powerpoint_report(all_data, "All_Sessions")
        
def specific_session_report(type):
    oral_sessions = helper.ORAL_SESSIONS
    poster_sessions = helper.POSTER_SESSIONS

    if helper.SESSION_DATA_AVAILABLE:
        match type:
            case "Oral":
                for session in oral_sessions:
                    session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                    session_data = session_data.sort_values(by='Time_Number') if helper.TIME_DATA_AVAILABLE else session_data
                    powerpoint_report(session_data, session)
            case "Poster":
                for session in poster_sessions:
                    session_data = rtd.clean_df[(rtd.clean_df['Session'] == session) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                    session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
                    session_data = session_data.sort_values(by='LastName')
                    powerpoint_report(session_data, session)
    else:
        print(f"Warning: helper.SESSION_DATA_AVAILABLE is False. Filtering by 'Presentation Type' instead of assigned Session.")
        match type:
            case "Oral":
                fallback_data = rtd.clean_df[(rtd.clean_df['Presentation Type'].str.contains('Oral', case=False, na=False)) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                fallback_data['LastName'] = fallback_data['Name'].astype(str).str.split().str[-1]
                fallback_data = fallback_data.sort_values(by='LastName')
                powerpoint_report(fallback_data, "Oral_All")
            case "Poster":
                fallback_data = rtd.clean_df[(rtd.clean_df['Presentation Type'].str.contains('Poster', case=False, na=False)) & (rtd.clean_df['Faculty College'] != 'NA')].copy()
                fallback_data['LastName'] = fallback_data['Name'].astype(str).str.split().str[-1]
                fallback_data = fallback_data.sort_values(by='LastName')
                powerpoint_report(fallback_data, "Poster_All")

if REPORT_TYPE == "":
    ppt_session_report()
else:
    specific_session_report(REPORT_TYPE)