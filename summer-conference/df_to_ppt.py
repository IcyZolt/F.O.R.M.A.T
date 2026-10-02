import os
import pandas as pd
from pptx import Presentation
from pptx.util import Pt
import raw_to_df as rtd
import helper_methods as helper
from lxml import etree

POWERPOINT_THEME = "assets/TU-Empty.pptx"  #Leave blank/None if not using a theme
if not os.path.exists(POWERPOINT_THEME):
    POWERPOINT_THEME = None
POWERPOINT_NAME = "Summer Conference 2025"
REPORT_TYPE = ""  # "Poster", "Oral", or "" (empty field = all sessions)

def add_run(paragraph, text, bold=False, italic=False):
    run = paragraph.add_run()
    run.text = text
    run.font.bold = bold
    run.font.italic = italic
    run.font.size = Pt(14)
    paragraph.bullet = False

def faculty_list(row):
    return [str(row[f]).strip() for f in ['Faculty', 'Faculty2', 'Faculty3']
            if pd.notna(row[f]) and str(row[f]).strip() not in ("", "nan", "N/A")]

def write_entry(text_frame, row):
    p = text_frame.add_paragraph()
    p.bullet = False

    session = str(row['Session'])
    if helper.SESSION_DATA_AVAILABLE and session in helper.POSTER_SESSIONS \
            and pd.notna(row['Poster Number']) and str(row['Poster Number']).strip():
        add_run(p, f"Poster #{row['Poster Number']}: ", bold=True)

    add_run(p, row['Name'] + "\n", bold=True)
    add_run(p, f"{row['Project Title']}\n", italic=True)

    fac = faculty_list(row)
    if len(fac) <= 1:
        add_run(p, "Mentored by: ")
        add_run(p, (fac[0] if fac else "") + "\n", italic=True)
    else:
        add_run(p, "Mentored by: ")
        add_run(p, ", ".join(fac) + "\n", italic=True)

    if helper.SESSION_DATA_AVAILABLE and helper.TIME_DATA_AVAILABLE and row['Time_Number']:
        add_run(p, f"Time: {helper.display_time(row['Time_Number'])}\n")

    if p._pPr is None:
        p._pPr = etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
    p._pPr.insert(0, etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}buNone"))

def powerpoint_report(df, pptx_title):
    powerpoint_outfile = helper.generate_file_path_and_name('(Output)', f'{pptx_title}_Powerpoint_Output', 'pptx')

    if POWERPOINT_THEME:
        prs = Presentation(POWERPOINT_THEME)
    else:
        prs = Presentation()

    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = pptx_title + " Powerpoint Report"

    slide_layout = prs.slide_layouts[1]
    entries_per_slide = 3

    def new_slide(title_text):
        slide = prs.slides.add_slide(slide_layout)
        t = slide.shapes.title
        t.text = title_text
        t.text_frame.paragraphs[0].font.size = Pt(20)
        t.text_frame.paragraphs[0].font.bold = True
        text_frame = slide.shapes.placeholders[1].text_frame
        text_frame.clear()
        return text_frame

    if helper.SESSION_DATA_AVAILABLE and 'Session' in df.columns:
        for session in df['Session'].unique():
            group_df = df[df['Session'] == session]
            if str(session).strip() == '':
                title_text = "Unassigned Presentations"
            elif str(session).isdigit():
                title_text = f"Room #{session} Presentations"
            else:
                title_text = f"Main Floor, {session} Presentations"
            text_frame = new_slide(title_text)
            entries = 0
            for _, row in group_df.iterrows():
                if entries >= entries_per_slide:
                    text_frame = new_slide(title_text)
                    entries = 0
                write_entry(text_frame, row)
                entries += 1
    else:
        title_text = pptx_title + " Presentations"
        text_frame = new_slide(title_text)
        entries = 0
        for _, row in df.iterrows():
            if entries >= entries_per_slide:
                text_frame = new_slide(title_text)
                entries = 0
            write_entry(text_frame, row)
            entries += 1

    prs.save(powerpoint_outfile)
    print(f"Powerpoint file saved to {powerpoint_outfile}")

def all_session_report():
    if not helper.SESSION_DATA_AVAILABLE:
        print("Warning: helper.SESSION_DATA_AVAILABLE is False. Generating combined PowerPoint for all sessions.")

    all_data = rtd.clean_df.copy()
    all_data = all_data[all_data['Name'].astype(str).str.strip() != '']
    session_rank = {session: i for i, session in enumerate(helper.sessions_list)}
    all_data['_session_rank'] = all_data['Session'].map(session_rank).fillna(len(session_rank))
    all_data['_entry_num'] = pd.to_numeric(all_data['Poster Number'], errors='coerce').fillna(float('inf'))
    all_data = all_data.sort_values(by=['_session_rank', '_entry_num'])
    all_data = all_data.drop(columns=['_session_rank', '_entry_num'])

    powerpoint_report(all_data, "All_Sessions")

def specific_session_report(type):
    if not helper.SESSION_DATA_AVAILABLE:
        print(f"Warning: helper.SESSION_DATA_AVAILABLE is False. Generating combined PowerPoint instead.")
        all_session_report()
        return

    sessions = helper.ORAL_SESSIONS if type == "Oral" else helper.POSTER_SESSIONS
    for session in sessions:
        session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
        if type == "Oral" and helper.TIME_DATA_AVAILABLE:
            session_data = session_data.sort_values(by='Time_Number')
        else:
            session_data['LastName'] = session_data['Name'].astype(str).str.split().str[-1]
            session_data = session_data.sort_values(by='LastName')
        powerpoint_report(session_data, session)

if REPORT_TYPE == "":
    all_session_report()
else:
    specific_session_report(REPORT_TYPE)