# Form Organization and Reporting Management Automation Tool (F.O.R.M.A.T)

## Description
=====
F.O.R.M.A.T is a collection of programs made for automated cleaning and processing of application files for Towson University’s various poster sessions and into their respective files. 
- Excel File(s) - Cleaned and formatted version of the student application file that flags down
- Word File - Formatted report that lists the students and details of 
- PowerPoint File - Formatted presentation that lists every student faculty’s name, poster number/oral presentation time, 

The script names and general function are shared between the two projects events that it was made for however depending on the event there are specific functions and made for them. The poster session events are the following:
- *Student Research and Creative Inquiry Forum*: Poster & Oral
- *Course-based Undergraduate Research Experiences* (CUREs)
## Minimum Requirements
=====
- A computer that runs Windows 10 or 11
	- MacOS & Linux are untested however if the below requirements are met then it should run well
- Python v3.12
- Visual Studio Code or Spyder
	- Any other IDE testing is unknown
- Microsoft Word
- Microsoft PowerPoint
- Microsoft Excel

## Installation & Execution steps
=====
1. 
2. Download the Zip File & Extract
3. There will be two folders (2025 CURRENT & 2025 CURE). Depending on the type of event open that folder.
4. Note: Test executing python script files without the need of an IDE
## Licensing?
=====
This program is property of Towson University & its Undergraduate Research Department. If outsourced or forked for any reason then credit to the original authors and contributors must be provided.
## Credits
=====
This project was originally developed and maintained and by the following people. Development subject to close by by June 1, 2025

Authors:
- **Alexei Kolesnikov** - Original Author & Project Lead
- **Joseph Turkson** - Main Editor, Researcher, Documentation

Contributors:
- **Shade Thompson** - Tester, General Feedback

External Python Libraries / Dependencies:
- **[python-pandas](https://pandas.pydata.org/docs/)** -  A library for data analysis and manipulation. Used for handling structured data like tables and spreadsheets (or in this case excel files).
- **[python-docx](https://python-docx.readthedocs.io/en/latest/)** - A library that allowed for the creation and editing of Word (.docx) documents programmatically.
- [**python-pptx**](https://python-pptx.readthedocs.io/en/latest/) - A library that allowed for the creation and editing of PowerPoint (.pptx) presentations programmatically.
- [**python-lxml**](https://lxml.de/) - Library that allowed for for parsing and working with hidden XML and HTML data. Specifically used for how *python-pptx* handled certain data once generated
