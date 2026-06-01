from pptx import Presentation
from docx.shared import Inches, Pt
import raw_to_df as rtd
import helper_methods as helper
from lxml import etree

POWERPOINT_THEME = "assets/TU-Empty.pptx"
POWERPOINT_NAME = "CURE 2026"

def add_run(paragraph, text, bold=False, italic=False):
    run = paragraph.add_run()
    run.text = text
    run.font.bold = bold
    run.font.italic = italic
    run.font.size = Pt(14)
    paragraph.bullet = False

def powerpoint_report(df, pptx_title):
    powerpoint_outfile = helper.generate_file_path_and_name('(Output)', f'{pptx_title}_Powerpoint_Output', 'pptx')

    prs = Presentation(POWERPOINT_THEME)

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
        title.text_frame.paragraphs[0].font.bold = True
        text_frame = content.text_frame
        text_frame.clear()

        for j in range(i, min(i + entries_per_slide, num_entries)):
            row = df.iloc[j]
            p = content.text_frame.add_paragraph()
            p.bullet = False

            add_run(p, f"{row['Project Title']}\n", italic=True)
            if row['Collaborators'] == "" or row['Collaborators'] == 'n/a'.casefold():
                add_run(p, "Student researcher: ")
                add_run(p, row['Name'] + "\n", bold=True)
            else:
                add_run(p, "Student researchers: ")
                add_run(p, row['Name'] + ", " + row['Collaborators'] + "\n", bold=True)

            faculty_list = [str(row[f]).strip() for f in ['Faculty', 'Faculty2', 'Faculty3']
                            if str(row[f]).strip() not in ("", "nan", "N/A")]
            if len(faculty_list) <= 1:
                add_run(p, "Faculty mentor: ")
                add_run(p, (faculty_list[0] if faculty_list else "") + "\n", italic=True)
            else:
                add_run(p, "Faculty mentors: ")
                add_run(p, ", ".join(faculty_list) + "\n", italic=True)

            if helper.POSTER_NUMBERS_AVAILABLE:
                add_run(p, f"Poster #{row['Poster Number']}\n")

        for paragraph in content.text_frame.paragraphs:
            if paragraph._pPr is None:
                paragraph._pPr = etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
            paragraph._pPr.insert(0, etree.Element("{http://schemas.openxmlformats.org/drawingml/2006/main}buNone"))

    prs.save(powerpoint_outfile)

sorted_df = rtd.clean_df.assign(last_name=rtd.clean_df["Name"].str.split().str[-1]).sort_values(by="last_name", ascending=True).drop(columns="last_name")
powerpoint_report(sorted_df, POWERPOINT_NAME)
