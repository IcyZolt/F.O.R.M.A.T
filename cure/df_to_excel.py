import pandas as pd
import raw_to_df as rtd
import helper_methods as helper

REPORT_TYPE = "College"  # "Session" or "College"

def college_report():
    print("College col:", 'College' if helper.EXCEL_SORT_BY_STUDENT_COLLEGE else 'Faculty College')
    print("Unique in clean_df:", rtd.clean_df['College'].unique())
    excel_outFile = helper.generate_file_path_and_name('OUTPUT', 'Full_Excel_Output', 'xlsx')

    college_col = 'College' if helper.EXCEL_SORT_BY_STUDENT_COLLEGE else 'Faculty College'

    with pd.ExcelWriter(excel_outFile, engine='openpyxl') as writer:

        for abbrev in helper.college_list:
            college_data = rtd.clean_df[rtd.clean_df[college_col] == abbrev]
            if helper.EXCEL_SORT_ALPHABETICAL:
                college_data = college_data.sort_values(by='Name')
            sheet_name = helper.header_name(abbrev).strip().replace('\n', '')[:31]
            if len(college_data) > 0:
                college_data.to_excel(writer, sheet_name=sheet_name, index=False)

        honors_data = rtd.clean_df[rtd.clean_df['School Type'].str.contains('Honors', case=False, na=False)]
        if helper.EXCEL_SORT_ALPHABETICAL:
            honors_data = honors_data.sort_values(by='Name')
        honors_data.to_excel(writer, sheet_name='Honors College', index=False)

    print(f"Excel file saved to {excel_outFile}")


def sessions_report():
    excel_outFile = helper.generate_file_path_and_name('OUTPUT', 'Sessions_Excel_Output', 'xlsx')

    with pd.ExcelWriter(excel_outFile, engine='openpyxl') as writer:

        for session in helper.sessions_list:

            session_data = rtd.clean_df[rtd.clean_df['Session'] == session]
            session_data.to_excel(writer, sheet_name=session, index=False)

        missing_session_data = rtd.clean_df[rtd.clean_df['Session'] == '']
        if len(missing_session_data) == 0:
            print("No missing session assignments")
        else:
            missing_session_data.to_excel(writer, sheet_name='Missing', index=False)

    print(f"Excel file saved to {excel_outFile}")

match REPORT_TYPE:
    case "Session":
        sessions_report()
    case "College":
        college_report()
    case "":
        sessions_report()
        college_report()
