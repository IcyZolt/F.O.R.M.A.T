from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import raw_to_df as rtd
import helper_methods as helper
from datetime import datetime

garbage_response_list = [None, "n/a", ""]
REPORT_NAME = "TIGURS 2026"
REPORT_DESCRIPTION = "The TIGURS program offers a wide range of potential projects. In the Table of Contents \
    below each project title, faculty member, and department is listed. A longer description \
    can be found by clicking on the project title, which will link to a paragraph long description \
    of the project. Students are encouraged to select projects from this list for their application\
    form. In the form students will be able to indicate interest in multiple projects. For students \
    who are interested in other potential fields not listed here for projects please contact the \
    Office of Undergraduate Research and Creative Inquiry ourci@towson.edu. Students are encouraged \
    to reach out to faculty on the email listed in the project description with any questions"

def table_of_contents(group, doc):
    college = group["College"].iloc[0]
    doc.add_heading(helper.header_name(college), level=1)
    group = group.sort_values(by=["Project Title", "Name", "Department"], na_position="last")

    for _, row in group.iterrows():
        bookmark_name = helper.create_bookmark_name(row["Project Title"], row["Name"])
        
        title_para = doc.add_paragraph(style="List Bullet")
        helper.add_hyperlink(title_para, bookmark_name, row["Project Title"])
        title_para.paragraph_format.space_after = 0
        
        name_para = doc.add_paragraph(f'{row["Name"]} (Dept. of {row["Department"]})')
        name_para.paragraph_format.left_indent = Inches(0.25)
        name_para.paragraph_format.space_before = 0
        name_para.paragraph_format.space_after = 0
            
def summary_page(group, doc):
    college = group["College"].iloc[0]
    college_heading = doc.add_heading(helper.header_name(college), level=1)
    group = group.sort_values(by=["Project Title", "Name"], na_position="last")
    
    for _, row in group.iterrows():
        bookmark_name = helper.create_bookmark_name(row["Project Title"], row["Name"])
        
        header = f"{row['Project Title']}, {row['Name']}"
        header_para = doc.add_paragraph(header)
        helper.add_bookmark(header_para, bookmark_name)
        
        doc.add_paragraph(row["Abstract"])
        doc.add_paragraph()  
    
def full_report(df):
    doc = Document()
    word_outFile = helper.generate_file_path_and_name('(Output)', f'{REPORT_NAME}','docx')
    doc.add_heading(REPORT_NAME, level=1)
    doc.add_paragraph(REPORT_DESCRIPTION)
    grouped = df.groupby("College")
    
    for college in helper.college_list:
        try:
            specific_college = grouped.get_group(college)
        except KeyError:
            print(f'Entries under "{college}" could not be found.')
            continue
        table_of_contents(specific_college, doc)
    
    doc.add_page_break()
    
    for college in helper.college_list:
        try:
            specific_college = grouped.get_group(college)
        except KeyError:
            continue
        summary_page(specific_college, doc)
    
    doc.save(word_outFile)

full_report(rtd.clean_df)