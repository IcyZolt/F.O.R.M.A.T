import pandas as pd
import raw_to_df as rtd
import helper_methods as helper

#Excel Sheet Writer
REPORT_TYPE = "Session" #"Session" or "College"

def sessions_report():
    excel_outFile = helper.generate_file_path_and_name('OUTPUT','Sessions_Excel_Output','xlsx')
    
    with pd.ExcelWriter(excel_outFile, engine='openpyxl') as writer:  
        
        for session in helper.session_list:

            session_data = rtd.clean_df[rtd.clean_df['Session'] == session].copy()
            session_data.to_excel(writer, sheet_name=session, index=False)
            print(session_data)
            print(rtd.clean_df)
    
        missing_session_data = rtd.clean_df[rtd.clean_df['Session'] == '']

        if len(missing_session_data) == 0:
            print("No missing session assignments")
        else:
            missing_session_data.to_excel(writer, sheet_name='Missing', index=False)
   
    print(f"Excel file saved to {excel_outFile}")

# match REPORT_TYPE:
#     case "Session":
sessions_report()

    
