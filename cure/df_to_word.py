import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import raw_to_df as rtd
import helper_methods as helper

garbage_response_list = [None, "n/a", ""]
GLOBAL_CELL_COLOR = 'ADD8E6'
CURE_REPORT_NAME = "CURE_REPORT"
CURE_REPORT_DESCRIPTION = ""
WORD_TEMPLATE = 'assets/OURCI Template.docx'

def cure_report(df, doc, sort_ID):
    course_group_list = ["Yes, a course with more than 4 students", "Yes, a course with 4 students or fewer", "No"]
    df = df.copy()
    df["Course ID"] = df["Course ID"].apply(helper.course_id_fix)

    for course_group in course_group_list:
        try:
            specific_group = df.groupby("TU Course?").get_group(course_group)
        except KeyError:
            print(f'Entries under "{course_group}" could not be found.')
            continue

        doc.add_paragraph(helper.cure_group_name(course_group), style='Heading 1')
        sort_key = "Course ID" if sort_ID else "Faculty"
        sorted_groups = specific_group.groupby(sort_key)

        for key, group_df in sorted_groups:
            doc.add_paragraph(str(key), style='Heading 2')
            cure_rows = []
            non_cure_rows = []

            for _, row in group_df.iterrows():
                if helper.check_cure_course(row["Course ID"]):
                    cure_rows.append(row)
                else:
                    non_cure_rows.append(row)

            if non_cure_rows:
                group_writer(non_cure_rows, doc, sort_key=sort_key, color=GLOBAL_CELL_COLOR)
            elif cure_rows:
                group_writer(cure_rows, doc, sort_key=sort_key, color=GLOBAL_CELL_COLOR)

def group_writer(group, doc, sort_key, color=""):
    n = 4 if sort_key == "Course ID" else 3
    table = doc.add_table(1, n)
    table.autofit = False
    table.style = 'Light Shading'
    tab_row = table.rows[0].cells

    if helper.POSTER_NUMBERS_AVAILABLE:
        tab_row[0].text = "Poster #"
        tab_row[0].width = Inches(0.7)
        tab_row[1].text = "Presenters"
        tab_row[1].width = Inches(1.8)
        tab_row[2].text = "Presentation Title"
        if sort_key == "Course ID":
            tab_row[3].text = "Faculty Mentor"
            tab_row[3].width = Inches(1.5)
            tab_row[2].width = Inches(2.2)
        else:
            tab_row[2].width = Inches(4.0)
    else:
        tab_row[0].text = "Presenters"
        tab_row[0].width = Inches(1.8)
        tab_row[1].text = "Presentation Title"
        if sort_key == "Course ID":
            tab_row[2].text = "Faculty Mentor"
            tab_row[2].width = Inches(1.5)
            tab_row[1].width = Inches(2.2)
        else:
            tab_row[1].width = Inches(4.7)

    for index, row in enumerate(group):
        poster = str(row.get("Poster Number", ""))
        name = row.get("Name", "")
        collaborator = row.get("Collaborators", "")
        title = row.get("Project Title", "")
        faculty = row.get("Faculty", "") if sort_key == "Course ID" else ""

        row_cells = table.add_row().cells
        if helper.POSTER_NUMBERS_AVAILABLE:
            row_cells[0].text = poster
            row_cells[0].width = Inches(0.7)
            row_cells[1].text = name + (", " + collaborator if collaborator else "")
            row_cells[2].text = title
            if sort_key == "Course ID":
                row_cells[3].text = faculty
        else:
            row_cells[0].text = name + (", " + collaborator if collaborator else "")
            row_cells[1].text = title
            if sort_key == "Course ID":
                row_cells[2].text = faculty

        if color and index % 2 == 0:
            for cell in row_cells:
                helper.set_cell_color(cell, color)

        if helper.POSTER_NUMBERS_AVAILABLE:
            for paragraph in row_cells[0].paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()

def faculty_report(df, title="Faculty_report", template_path=None):
    if template_path:
        doc = Document(template_path)
    else:
        doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.size = Pt(12)
    doc.add_heading("2026 CURE Poster Session", 0)
    doc.add_heading("May XX, Science Complex, 1 to 3pm", 1)

    df["last_name"] = df["Faculty"].str.split().str[-1]

    df_sorted = df.sort_values("last_name")
    sorted_groups = df_sorted.groupby("Faculty", sort=False)

    for key, group_df in sorted_groups:
        doc.add_paragraph(str(key), style='Heading 2')

        group_df = group_df.sort_values("Poster Number")
        faculty_rows = []
        for _, row in group_df.iterrows():
            faculty_rows.append(row)

        group_writer(faculty_rows, doc, sort_key="Faculty", color=GLOBAL_CELL_COLOR)

    word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}', 'docx')
    doc.save(word_outFile)


def student_report(df, title="Student_report", template_path=None):
    if template_path:
        doc = Document(template_path)
    else:
        doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.size = Pt(12)
    doc.add_heading("2026 CURE Poster Session", 0)
    doc.add_heading("May XX, Science Complex, 1 to 3pm", 1)

    student_rows = []
    for _, row in df.iterrows():
        student_rows.append(row)

    group_writer(student_rows, doc, sort_key="Students", color=GLOBAL_CELL_COLOR)
    word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}', 'docx')
    doc.save(word_outFile)


def custom_report(df, title, description="", generate_by_course=False, template_path=None):
    if template_path:
        document = Document(template_path)
    else:
        document = Document()
    style = document.styles['Normal']
    font = style.font
    font.size = Pt(12)
    document.add_heading("2026 CURE Research Forum", 0)
    document.add_heading("May XX, University Union", 1)
    document.add_heading(description, 1)

    match generate_by_course:
        case True:
            word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}_Docs_Output_CID', 'docx')
            cure_report(df, document, sort_ID=True)
            document.save(word_outFile)
            print(f"CURE Report (sorted by course ID) saved to {word_outFile}")
        case False:
            word_outFile = helper.generate_file_path_and_name('(Output)', f'{title}_Docs_Output_FAC', 'docx')
            cure_report(df, document, sort_ID=False)
            document.save(word_outFile)
            print(f"CURE Report (sorted by faculty) saved to {word_outFile}")

sorted_df = rtd.clean_df.assign(last_name=rtd.clean_df["Name"].str.split().str[-1]).sort_values(by="last_name", ascending=True).drop(columns="last_name")
#student_report(sorted_df, template_path=WORD_TEMPLATE)
#faculty_report(sorted_df, template_path=WORD_TEMPLATE)
custom_report(sorted_df, 'CURE', 'Test 2026', generate_by_course=True, template_path=WORD_TEMPLATE)