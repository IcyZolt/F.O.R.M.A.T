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

### Application Questions
---
Questions are currently set as the ones used from the 2025 submission forms, It is important to match the questions of the forum with the ones used in the code or change the questions inside the application to match accordingly. Below are the questions that were used. Unless specified the applicant or the user is intended to write a text entry.

*Internal Fields* (Does not show up in actual application but must be added internally)
- “Poster Number”
- *Standard Poster Session Specific
	- “Session"
		- Groups: “Poster A”; “Poster B”; “Poster C”; “Oral A”; “Oral B”
	- "Time/number"

General Application Questions
- “Name”
- “Email address”
- “What is your academic college?”
-  “Please check all that apply. Are you:’
	- Fields: Undergraduate; Graduate; Honors student? (Allow Multi-Select)
- “Your project title”
- “Abstract of your project. (This field accepts text only.)”
- “Name(s) of the faculty who mentored the project”
- “Email address(es) of faculty who mentored the project.”
- “If this was a group project, please list the names of student collaborators.”
- “Acknowledgement of support. If the project was supported by funding, please acknowledge here.”

*Standard Poster Session Specific Questions*
- “Which presentation sessions are you interested in?”
	- This is a multi-select field that contains timeslots for different poster presentation times (*ex: “Poster presentation 4pm to 6pm” or “Poster presentation 11am to 1pm”). This can be subject to change in the future. The only constant field is the following:
		- “Oral presentation for an audience”
- “Will you or any of your co-presenters need a confirmation for an excused absence from a class?”
	- Fields: “Yes”; “No”
- “If you are presenting a poster, do you already have a poster printed, or will you need to print it?”
	- Fields: “Yes, I will need to print a poster“; “No, I already have a poster”; “I am really hoping to give an oral presentation”

*CURE Specific Application Questions*
- "Was this research done as a part of a course at TU?"
	- Fields: "Yes, a course with more than 4 students"; "Yes, a course with 4 students or fewer"; "No" (Single Select)
- “What is the number of the course for which you did the project?”
	- Field: Student enters Course ID
- "Will you need an excused absence letter?”
	- Fields: “Yes”; "No"
 
### Faculty Master List
---
The Faculty Master List is a list of faculty members that have confirmed student researchers. This is used to match up the names that students may provide on the application with the ones on the master list and replace them with their proper identification and formatting.

If there are faculty that are not on the master list that a student provides then that faculty is considered ‘missing’. An excel file called *missing_info_faculty.xlsx* will be created at the root of the project folder. It will also show any project that the faculty mentor is associated with. 

If there is a missing faculty member from the master list generated entries my not show up as intended. It’s important that this list gets updated frequently with any new faculty because of this issue.

### **Parameter Editing**
---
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
