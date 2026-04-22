import argparse
import pandas as pd
from pathlib import Path


def match_and_update(read_path: Path, write_path: Path, output_path: Path | None = None):
    read_df = pd.read_excel(read_path, skiprows=2, header=None)
    read_df = read_df[[2, 4]].rename(columns={2: 'Poster ID', 4: 'Student ID number'})
    read_df = read_df.dropna(subset=['Student ID number'])

    write_df = pd.read_excel(write_path, sheet_name=0)

    if 'Poster ID' not in write_df.columns:
        write_df['Poster ID'] = None

    flags = []
    updated_count = 0

    def normalize_id(val):
        if pd.isna(val):
            return None
        val = str(val).strip()
        return val.zfill(7)

    read_df['_norm_id'] = read_df['Student ID number'].apply(normalize_id)
    read_df['Poster ID'] = read_df['Poster ID'].astype(str)
    write_df['_norm_id'] = write_df['Student ID number'].apply(normalize_id)
    write_df['Poster ID'] = write_df['Poster ID'].astype(str)

    id_to_poster = dict(zip(read_df['_norm_id'], read_df['Poster ID']))

    for idx, row in write_df.iterrows():
        norm_id = row['_norm_id']
        if norm_id in id_to_poster:
            write_df.at[idx, 'Poster ID'] = id_to_poster[norm_id]
            updated_count += 1
        else:
            name = row.get('Name', row.get('Your first and last name', 'Unknown'))
            flags.append(f"Student ID {norm_id} ({name}) - no match found in read file")

    if output_path is None:
        output_path = Path('flags.txt')

    if flags:
        output_path.write_text('\n'.join(flags))
        print(f"Flagged {len(flags)} unmatched entries -> {output_path}")
    else:
        output_path.write_text('')
        print("No flags generated")

    write_df.drop(columns=['_norm_id'], inplace=True)
    write_df.columns = write_df.columns.astype(str)
    xl = pd.ExcelFile(write_path)
    sheet_name = xl.sheet_names[0]
    with pd.ExcelWriter(write_path, engine='xlsxwriter') as writer:
        write_df.to_excel(writer, sheet_name=sheet_name, index=False)
    print(f"Updated {updated_count} rows in {write_path}")


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Match Student IDs between Excel files')
    parser.add_argument('read_file', type=Path, help='Source Excel file with Student ID numbers')
    parser.add_argument('write_file', type=Path, help='Target Excel file to update')
    parser.add_argument('--output', '-o', type=Path, default=None, help='Output flags file (default: flags.txt)')
    args = parser.parse_args()

    match_and_update(args.read_file, args.write_file, args.output)