# Form Organization and Reporting Management Automation Tool (F.O.R.M.A.T)

## Description
F.O.R.M.A.T is a collection of programs made for automated cleaning and processing of hundreds of application files for Towson’s University’s various poster sessions.

Once the application file is processed you are able to generate specific files depending on your needs.
- Excel File(s) - Cleaned and formatted version of the student application file that also notes any f
- Word File - Formatted and organized report that lists the students and details of their project.  
- PowerPoint File - Formatted presentation that lists every student faculty’s name, poster number/oral presentation time, 

The script names and general function are shared between the two projects events that it was made for however there are specific functions made for each event. The poster session events are the following:
- *Student Research and Creative Inquiry Forum*: Poster & Oral
- *Course-based Undergraduate Research Experiences* (CUREs)

## Application File Matrix
The questions required to put on the forum should contain questions that match the fields use and preferably remain consistent. The following is how the application excel sheet should be structured
- Applications.xlsx
	1. First sheet contains all student applications (‘Sheet1’ if poster, ‘Submitted’ if CURE)
	2. Second sheet contains a master list of participating faculty (Named ‘FacultyList’)

## Minimum Requirements
- A computer that runs Windows 10 or 11
	- MacOS & Linux are untested however if the below requirements are met then it should run well
- Python v3.12
- Visual Studio Code or Spyder
	- Any other IDE testing is unknown
- Microsoft Office (Specifically Word, Powerpoint, and Excel)
- Microsoft Office (Specifically Word, PowerPoint, Excel, and Forms)
	- Microsoft Forums is the current (June 2025) standard of how students fill out their applications

## Installation & Execution steps
*Application File*

This is steps onto how to retrieve the application file needed to run the program
1. Open [Microsoft Forms](https://forms.office.com/) and go to the student researcher application 
2. Navigate to the 'Responses' tab
3. Click the dropdown arrow next to the Excel button and select 'Download a copy'. This will download an Excel file with all the responses’
4. Move the file from the Downloads folder into where you put the downloaded program
5. You still need the master list within the downloaded application file so make sure to import that properly.

*Program Installation*
1. For individuals apart of Towson University refer to this [guide](http://hdl.handle.net/11603/24089)
2. Download the .zip File & extract to your file path of choice
3. There will be two folders (2025 CURRENT/Poster & 2025 CURE). That will be the folder you will open in your chosen IDE.
4. Depending on your IDE
	- In Spyder
		- On the top left corner look for ‘Projects’, then click 'Open Project', then search for where you place the extracted files
	- In Visual Studio Code
		- On the top left corner look for ‘File’, then click ‘Open Folder’ then search for where you place the extracted files
5. Note: Test executing python script files without the need of an IDE

*Running the Program*
1. Once you properly have your IDE click on any of the following scripts
	1. df_to_word.py (Word file Generation)
	2. df_to_excel.py (Excel file Generation)
	3. df_to_ppt.py (PowerPoint file Generation)
2. Press the ‘Run/Play’ button on the top screen of either IDE
3. The files that you want will be in a new called ‘OUTPUT’. This will be located within the project folder
4. Go back to your file explorer where you put the program and open the OUTPUT folder. Then open any of the files you have generated.
   
## Licensing?
This program is property of Towson University & its Undergraduate Research Department. If outsourced or forked for any reason then credit to the original authors and contributors must be provided.

## Credits
This project was originally developed and maintained and by the following people. Development subject to close by by June 1, 2025

Authors:
- **Alexei Kolesnikov** - Original Author & Project Lead
- **Joseph Turkson** - Main Editor, Developer, Researcher, Documentation

Contributors:
- **Shade Thompson** - Tester, General Feedback

External Python Libraries / Dependencies:
- **[python-pandas](https://pandas.pydata.org/docs/)** -  A library for data analysis and manipulation. Used for handling structured data like tables and spreadsheets (or in this case excel files).
- **[python-docx](https://python-docx.readthedocs.io/en/latest/)** - A library that allowed for the creation and editing of Word (.docx) documents programmatically.
- [**python-pptx**](https://python-pptx.readthedocs.io/en/latest/) - A library that allowed for the creation and editing of PowerPoint (.pptx) presentations programmatically.
- [**python-lxml**](https://lxml.de/) - Library that allowed for for parsing and working with hidden XML and HTML data. Specifically used for how *python-pptx* handled certain data once generated
