from pptx import Presentation
from docx.shared import Inches, Pt
import raw_to_df as rtd
import helper_methods as helper
from datetime import datetime
from lxml import etree

POWERPOINT_THEME = "TU-Empty.pptx"
POWERPOINT_NAME = "Summer Conference 2025"

def add_run(paragraph, text, bold=False, italic=False):
    run = paragraph.add_run()
    run.text = text
    run.font.bold = bold
    run.font.italic = italic
    run.font.size = Pt(18)
    paragraph.bullet = False



def powerpoint_report(df, pptx_title):
    powerpoint_outfile = helper.generate_file_path_and_name('OUTPUT', f'{pptx_title}_Powerpoint_Output','pptx')
    
    prs = Presentation(POWERPOINT_THEME)

    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = pptx_title + " Powerpoint Report"
    slide_layout = prs.slide_layouts[1]
    entries_per_slide = 3

    current_session = None
    entries_on_slide = 0
    slide = None

    for index, row in df.iterrows():
        session = row["Session"]

        if (slide is None or session != current_session or entries_on_slide >= entries_per_slide):
            slide = prs.slides.add_slide(slide_layout)
            title = slide.shapes.title
            content = slide.shapes.placeholders[1]

            if session.isdigit():
                title.text = f"Room #{session} Presentations"
            else:
                title.text = f"Main Floor, Poster {session} Presentations"

            title.text_frame.paragraphs[0].font.size = Pt(24)
            title.text_frame.paragraphs[0].font.bold = True

            text_frame = content.text_frame
            text_frame.clear()

            entries_on_slide = 0

        p = content.text_frame.add_paragraph()
        p.bullet = False

        try:
            formatted_time = datetime.strptime(row['Time'], "%I:%M:%S")
            add_run(p, f"{formatted_time.hour}:{formatted_time.minute:02d}pm. ", bold=True)
        except (ValueError, TypeError):
            add_run(p, f"Poster {row['Time']}. ", bold=True)

        add_run(p, row['Name'] + "\n", bold=True)
        add_run(p, f"{row['Project Title']}\n", italic=True)

        if row['Faculty2'] == "":
            add_run(p, "Mentored by: ")
            add_run(p, row['Faculty'] + "\n", italic=True)
        else:
            add_run(p, "Mentored by: ")
            add_run(p, ", ".join(filter(None, row[['Faculty','Faculty2','Faculty3']])) + "\n", italic=True)

        if p._pPr is None:
            p._pPr = etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
        p._pPr.insert(0, etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}buNone"))

        current_session = session
        entries_on_slide += 1

    prs.save(powerpoint_outfile)
  
    
sorted_df_last_name = rtd.clean_df.assign(last_name= rtd.clean_df["Name"].str.split().str[-1]).sort_values(by="last_name", ascending = True).drop(columns="last_name")
sorted_df_session = helper.sort_by_time(rtd.clean_df)
powerpoint_report(sorted_df_session, POWERPOINT_NAME)                                
