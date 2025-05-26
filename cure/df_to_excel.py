import pandas as pd
import raw_to_df as rtd
import helper_methods as helper

REPORT_TYPE = "College" #"Session" or "College"
def college_report():
    excel_outFile = helper.generate_file_path_and_name('OUTPUT','Full_Excel_Output','xlsx')

    with pd.ExcelWriter(excel_outFile, engine='openpyxl') as writer:    
        for college_name in helper.college_list:
    
            college_data = rtd.clean_df[rtd.clean_df['Faculty College'] == college_name]
            college_data.to_excel(writer, sheet_name=college_name, index=False)
    
        honors_data = rtd.clean_df[rtd.clean_df['School Type'].str.contains('Honors', case=False, na=False)]
        honors_data.to_excel(writer, sheet_name='Honors College', index=False)
    
    print(f"Excel file saved to {excel_outFile}")
    

def sessions_report():
    excel_outFile = helper.generate_file_path_and_name('OUTPUT','Sessions_Excel_Output','xlsx')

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