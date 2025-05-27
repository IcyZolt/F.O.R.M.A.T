(df_to_word.py)  

**df_to_word.py** generates Word documents of all the student presenters within the application. It can range from a detailed report to a chart containing discrete information. Structure and display will depend on the kind of document that you will want to generate as well as the program event itself.

*Poster Session*  
• For the standard poster session two types of reports can be generated.  
1. A detailed report that displays details about the applicant and their project like their abstract and acknowledgements. Sorted by college 
2. A chart that only displays the student and faculty names, and their project name

*Cure Session*  
For CURE sessions there is a different criteria for. Student projects will be put in one of the following groups
- CURE course students
- Course-based projects (courses with 4 or more students, not on CURE list)
- Independent study projects (courses with fewer than 4)
- Independent research projects (None)

Even though they’re grouped in this way the subsections of the report can be generated and sorted by the following
- Faculty Name
- Course ID

By default students will be will be put into the last 3 main groups. However, if they are under “Course-based projects” and If the course they put matches a CURE based course they they will be groped as *CURE Course Students*. A list of known current CURE courses can be found in the Helper Methods documentation.
