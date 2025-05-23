(**raw_to_df.py**)

*What is a DataFrame?*
A DataFrame is a type of data structure that organizes data into a spreadsheet like format (a two dimensional array/table). 

This script sets necessary parameters that scripts you will run (df_to_excel, df_to_word, and df_to_ppt) that takes in the raw application file and sets the required DataFrame

The following is needed
- The Excel application file with the following sheets (by default it will look for a file called ‘Applications.xlsx’)
	- The applications (default named ‘Sheet1’)
	- A ‘master list’ with all known faculty (named ‘FacultyList’)
 
Once the file is recognized the following occurs for *every cell*
- A DataFrame is created for both the submissions and the Faculty Master List
- Leading and trailing whitespaces are removed in
- Carriage returns are removed 

A copy of the original data is made is made based on the fields. This is what the other scripts will use when…

Questions are currently set as the ones used from the 2025 submission forms, It is important to match the questions of the forum with the ones used in the code or change the questions inside the 
### **Parameter Editing**

If you would like to use another file name as your application file then this is what you will change
*Application File*
```
applications_file = "Applications.xlsx"
```

If you would like to add new fields for new questions to be seen. it is also possible by adding them through raw_to_df.py and applying throughout the program when needed in the following way
```
variable = df["Question"]

variable          df            ["Question"]
↑                 ↑             ↑
Variable Name     DataFrame     Question Field

```
 
This can also be useful to edit existing parameters. If you have an existing field but you would like to change so it matches your wording directly then you would open and edit this file

*Example: **Editing Forum Questions***
- Original:
```
faculty = df["Name(s) of the faculty who mentored the project"]
```
- Edited:
```
faculty = df["Faculty Mentors"]
```

*Example: **Adding New Parameters***
The default field for student names looks like this
```
name = df["Name"]
```

If new application files require individual first and last name fields then  
```
first_name = df["First Name"]
last_name = df["Last Name"]
```
However, this will also require any part of the program that used the old parameter **to also reflect these changes** including withing this script. The name variable in this case is used globally so all the scripts will need to receive their corresponding edits