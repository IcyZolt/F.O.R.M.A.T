import pandas as pd
import helper_methods as helper

#lets define some contstants
APPLICATION_FILE = "RankingsSynthetic.xlsx"
STUDENT_SUBMISSIONS ="Sheet1"
SCRIPT_OUTPUT_FOLDER = "(Output)"


with pd.ExcelFile(APPLICATION_FILE) as raw_file:
    df = pd.read_excel(raw_file, STUDENT_SUBMISSIONS, header=(0), keep_default_na=False, dtype={'Completion time': str})
    df = df.apply(lambda col: col.str.strip() if col.dtype == "object" else col)
    df = df.apply(lambda x: str(x).replace('\r', '').replace('\n', '') if isinstance(x, str) else x)
    df["Name"] = df["Name"].apply(lambda x: x.split('.', 1)[1] if '.' in x else x)
    df["Name"] = df["Name"].str.strip()
    clean_df = df.loc[:, df.columns[df.columns.get_loc("Completion time"):]]


