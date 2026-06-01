import pandas as pd
import raw_to_df as rtd
import helper_methods as helper


score_ranking = {"Abstain": "abs", "Weak": 0, "Average": 1, "Very good": 2, "Excellent": 3}

def score_report():
    excel_outFile = helper.generate_file_path_and_name(rtd.SCRIPT_OUTPUT_FOLDER, "Clean_Score_Card", 'xlsx')
    
    score_data = rtd.clean_df.copy()
    
    score_data = merge_latest_entries(score_data)

    score_columns = score_data.columns[score_data.columns.get_loc("Name") + 1:]
    score_data[score_columns] = score_data[score_columns].replace(score_ranking)
    
    score_data = transpose_sheet(score_data)
    calculations = math_operations(score_data.copy())

    with pd.ExcelWriter(excel_outFile, engine='openpyxl') as writer:  
        score_data.to_excel(writer, sheet_name="Scores", index=False)
        calculations.to_excel(writer, sheet_name="Scores with math", index=False)
        
    print(f"Excel file saved to {excel_outFile}")

def transpose_sheet(df, index_columnumn='Name'):
    df = df.set_index(index_columnumn)
    transposed_df = df.T.copy()
    transposed_df = transposed_df.reset_index().rename(columns={'index': index_columnumn})

    return transposed_df

def math_operations(df):
    numeric_cols = df.columns[1:]
    numeric_data = df[numeric_cols].apply(pd.to_numeric, errors='coerce')

    df['Average'] = numeric_data.mean(axis=1)
    df['Sum'] = numeric_data.sum(axis=1)
    df['Mode'] = numeric_data.mode(axis=1, dropna=True).iloc[:, 0]
    df["abs_count"] = (df == "abs").sum(axis=1)

    return df

def merge_latest_entries(df):
    df['Completion time'] = pd.to_datetime(df['Completion time'])
    df = df.sort_values(by='Completion time')
    data_cols = [col for col in df.columns if col not in ['Completion time', 'Name']]
    merged_rows = []
    grouped = df.groupby('Name', sort=False)
    
    for name, group in grouped:
        group = group.sort_values(by='Completion time')
        merged = group.iloc[0].copy()


        for _, row in group.iloc[1:].iterrows():
            for col in data_cols:
                if pd.notna(row[col]) and row[col] != '':
                    merged[col] = row[col]
        
        merged['Completion time'] = group['Completion time'].max()
        
        merged_rows.append(merged)
    
    merged_df = pd.DataFrame(merged_rows).reset_index(drop=True)
    
    return merged_df

score_report()


