these are a list of helper functions used throughout the program. This is to document the general function of each method to
```
split_emails(email_str)
```
- Takes in an email and splits it by common separators: comma, semicolon, slash, spaces, or 'and'.
- The split emails are then read and ensured that the list of emails has exactly three elements. Missing entries are filled in as a ‘None’ field.

```
lookup_faculty(email_str, info_dict)
```
- This takes in the name of a faculty member and. If the faculty member isn’t found in the list 

```
flag_short_text(text, note, warning="Check acknowledgements")
```
- .

```
generate_file_path_and_name(folder, base_name, extension, version=1, overwrite = False)
```
- Generates a file name and saves it to a specified folder path. If an existing file with the same name already exists then it will create a new version of that file. This can be changed to overwrite the file/
	- *Example*: ‘Full_Docs_Output_v1’ is created for the document output
	- On a second run ‘Full_Docs_Output_v1‘Exists so the new file will be saved to ‘Full_Docs_Output_v2’

```
header_name(sheet)
```
- Provides an appropriate header name for based on the sheet input ['COE', 'CBE', 'CHP', 'COFAC', 'CLA', 'FCSM', Honors]
- 

```
session_name(session)
```
- Provides the corresponding session type for for 

```
session_info(session)
```
