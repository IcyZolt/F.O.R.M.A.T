(**df_to_ppt.py**)

**df_to_ppt.py** generates a PowerPoint presentation of all the student presenters within the following structure
- Project Title
- Student Name(s)
- Faculty Mentor(s)
- Poster Number | Oral Time

It’s sorted by the last name of the students descending. This report is meant to be used as a base for the actual event in order to display the students participating at the poster session as well as where every student is stationed based on their poster number. It does not reflect what the final version of the slideshow should be.

### PowerPoint Themes
---
PowerPoint themes can be used to genera can before of an *empty PowerPoint file*. (.pptx) When using themes for the slideshow during generation please consider the following
- Using a non empty file will cause any slide that was left in to show up before the actual generated report. 
- The program (or rather the package used for this program) doesn't allow for the direct use of raw template files (.potx) and throw an error if there is any attempt to do so.  

If you have a raw template that you'd like to use do the following
- Create an empty presentation based on the raw template file
- Place the empty PowerPoint in the root of the
- Change the name of the empty PowerPoint to ‘TU-Empty.pptx’
	- if not you can change the constant directly
```
POWERPOINT_THEME = "TU-Empty.pptx"
```
