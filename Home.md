**[Download xer-reader](https://app.box.com/s/ekbmwk5sywp8q3ve0po4)**


---



XER READER , a free Primavera viewer, is an Excel Macro that reads an xer and : 

- Generate Project statistics.

- Draw a Gantt chart grouped by WBS

- Generate S curve Based on Duration (Actual and Forecast) ( experimental )

- [Print Calendars.](https://www.plannertuts.com/primavera-p6-calendar-print/)


- Print a WBS split [by level](https://www.plannertuts.com/how-to-import-wbs-from-excel-to-primavera-p6-using-the-sdk/).

- [Generate Some DCMA 14 metrics.](https://www.plannertuts.com/xer-reader-free-tool-run-dcma-14-point-checks/)



---

**Contents** :
[How it Works](https://github.com/djouallah/xer-reader/wiki/#How_it_Works)
[Useful Links](http://code.google.com/p/xer-reader/#Useful_Links)
[ChangeLog](http://code.google.com/p/xer-reader/#Change_Log)
[Disclaimer](http://code.google.com/p/xer-reader/#Disclaimer)

![http://xer-reader.googlecode.com/svn/trunk/Gantt.png](https://github.com/djouallah/xer-reader/blob/master/Gantt.png)


---


![http://xer-reader.googlecode.com/svn/trunk/Dashboard.png](https://github.com/djouallah/xer-reader/blob/master/Dashboard.png)


---


![http://xer-reader.googlecode.com/svn/trunk/Mile.jpg](https://github.com/djouallah/xer-reader/blob/master/Mile.png)


---

![http://xer-reader.googlecode.com/svn/trunk/Tables.png](https://github.com/djouallah/xer-reader/blob/master/Tables.png)



---


# How it Works #

Primavera XER file is a CSV, in other words, it is simply a text file, that you can open using your preferred editor ( notepad, excel etc), that's really a very good thing, as it means it is easy to parse, the same can not be said about MS Project file MPP as it is a binary format, yes you can still read but it is much more complex.

I have written here an introduction to the  [xer](https://www.plannertuts.com/understanding-primavera-xer-files/) file format, have a look, it will explain to you how the data is stored.


so basically what the macro do is read an xer and use the extracted information to show useful things.
let's give a high level view on how the Macro works.

**1**- As an example select the xer file "Lincoln Hospital Project Rehab Center.xer".

**2**- The code will read the file path: "C:\05- XER- READER\Lincoln Hospital Project Rehab Center.xer", and assigned it to sXerFileName
```

Sub Read_Xer()
Dim fd As Office.FileDialog

    Set fd = Application.FileDialog(msoFileDialogFilePicker)

   With fd

      .AllowMultiSelect = False
      .Title = "Please select the file."
      .Filters.Clear
      .Filters.Add "XER", "*.xer"
     If .Show = True Then
        sXerFileName = .SelectedItems(1) 'replace txtFileName with your textbox
     Else
     sXerFileName = ""
     End If
   End With
      
End Sub

```


**3**- It will use sXerFileName  to import the xer to a temporary excel sheet "import".

Please notice the data is imported in a block as it is quite fast, we don't loop through all the rows as the xer parser builder utility do ( Probably they have a good reason to do that)

```
      With ThisWorkbook.Sheets("import").QueryTables.Add(Connection:="TEXT;" & sXerFileName, Destination:=ThisWorkbook.Sheets("import").Range("$A$1"))
      End With
```

**4**- Then the code loop through the first column to look for "%T" ( read the tutorial about the xer to understand the "%T") , when it founds one, it copy the row number and the table name

```
For x = 1 To LastRow(ds)
If ds.Cells(x, 1) = "%T" Then

Table = ds.Cells(x, 2)

Worksheets.Add(After:=Worksheets("Table_Summary")).Name = table
Worksheets(table).Visible = False

next x
```


**5**- The code will copy from the temporary sheet "import" using the row number and the table name to create new sheets.


**6**- Ok we still have a little problem, the table "PROJWBS", which store the WBS, has the WBS structure stored as Parent id, child id, which is a very powerful way to represent hierarchical data ( have a look at his [tutorial](https://www.plannertuts.com/using-primaveras-xer-file-parser-import-wbs-from-excel-without-the-sdk/)), unfortunately using the data in that format is still way complex for me, fortunately open source rocks, i found this [code](http://stackoverflow.com/questions/9821545/how-to-build-parent-child-data-table-in-excel) from **Tony Dallimore**, that do exactly what i want, ( Disclaimer, i still trying to figure out how his code works, my mind can't grasp recursing functions!).

**7**- Using the previous code and some added modification, we have now the Table WBS, with WBS Path, level, order.


**8**- The hardest part is done, we have a spreadsheet with a bunch of tables.

**9**- initially i tried to use Vlookup and index/match to select the data from the different tables,(yes i know that's dump and slow, but that's all what i knew at that time) then one day after a random search, i come across [this](http://chandoo.org/wp/2012/04/02/using-excel-as-your-database/), needless to say it was one of those "What the hell moment", all those wasted years doing vlookup, and playing around with ms access, and Excel with a simple connection string in VBA can act as a real database. any it is never to late to learn new stuff.


**10**- in order to generate the metrics, i use SQL queries:
for example in order to show the Project name.


```
SELECT  [wbs_name]  FROM [PROJWBS$] WHERE [proj_node_flag] = 'Y' 
```



yes  [PROJWBS$] is a sheet name and Excel use it as the table name !!!! ( yes i know it is amazing)

now, let's calculate Activity percent complete

```

iif([target_drtn_hr_cnt]=0,0,iif(cdbl([target_drtn_hr_cnt])<cdbl([remain_drtn_hr_cnt]),0,cdbl(cdbl([target_drtn_hr_cnt]-[remain_drtn_hr_cnt])/cdbl([target_drtn_hr_cnt])))) as [D_percent]," & _

iif([complete_pct_type]='CP_Drtn',[D_percent],iif([complete_pct_type]='CP_Phys',val([phys_complete_pct])/100,iif([remain_work_qty]+[act_work_qty]+[remain_equip_qty]+[act_equip_qty]=0,0,(([act_work_qty]+[act_equip_qty])/([remain_work_qty]+[act_work_qty]+[remain_equip_qty]+[act_equip_qty]))))) as [percent] " & _

```

P6 is quite powerful when it come to Activity Percent complete, the logic of the Previous SQL Query is :

if the task percent complete type is duration then % = ( original duration - remaining duration) / original duration

> if original duration = 0 or original duration > remaining duration then % = 0.

if the task percent complete type is physical then % = physical ( user input value, not calculated)


if the task percent complete type is unit then % = ( Actual labor unit + Actual nonlabor unit) /(Actual labor unit + Actual nonlabor unit+ Remaining labor unit + Remaining nonlabor unit)

if the denominator is 0 then % = 0



**11**- the SQL Queries for Activities are straightforward, the issue is how to deal with the WBS.

basically i use the WBS Path in order to summarize data for the Parent WBS

for example for the WBS "Lincoln Hospital", I select all the WBS node where WBS Path contains "Lincoln Hospital" in SQL you write it like this
```
inner JOIN [WBS_List$] ON [WBS_List$].[Path] like [wbs$].[Path] & '.%'.
```
again thanks for this forum [post](http://bytes.com/topic/access/answers/918805-how-do-i-link-two-tables-only-partial-match)


**12**- Generate DCMA 14 metrics, for the baseline duration, we use Original Duration for the duration field, only the first 10 metrics are conducted as no baseline is used, DCMA does not include the milestones, which is strange !!, i added a section for it.


**13**- The way the Data is summarized at the WBS level.
  * Start is the earliest date for activities that belong to the WBS node.
  * Finish is the Latest date for activities that belong to the WBS node.
  * Total Float is the lowest TF for activities that belong to the WBS node. ( as P3 do it)
  * activity % complete is using Cost at completion labor units as weight factor ( in Primavera it is called Performance % complete)
  * Labor Earned value = Activity % complete x budget at completion hours.
  * Cost Earned value = Activity % complete x Cost at completion hours.


**14**- To draw a bar chart, the code will use the start, finish and restart date to draw "Line shape" that represent the tasks.


```
 With .Shapes.AddLine(Startx + GAP * Fa, Starty, Startx + A_Duration * Fa + GAP * Fa, Starty)
               
                 .Line.DashStyle = msoLineSolid
                 .Line.Weight = 10#
End with 
```





# Useful Links #


- A comprehensive training manual for DCMA 14 analysis [Link](http://guidebook.dcma.mil/79/Online_Version_IMP-IMS_11_21_09.pptx)


- A critical view of DCMA 14 from a Primavera expert ( spoiler, DCMA 14 sucks) [Link](http://www.ronwinterconsulting.com/DCMA_14-Point_Assessment.pdf)



- A guide to SQL join
[here](http://stackoverflow.com/questions/565620/difference-between-join-and-inner-join?lq=1)





# Change Log #


**Rev 0.78**

- Select the fields to be displayed in the gantt chart



**Rev 0.77**

- WBS code is more efficient now, thanks to Tony Dallimore.

- New experimental S curve based on duration.


**Rev 0.75**

- Support Xer with multiple projects.

**Rev 0.71**

- Show the Exceptions if the calendar inherit from a global Calendar.


**Rev 0.70**

- add the option to print calendars

**Rev 0.69**

- still Jet is a mystery for me, sometimes it return Text instead of number, and vice versa !!!!, so easy fix, add val for any numbers you find :)


**Rev 0.68**

-if the xer is based on Primavera 6.1, assume 8 hours per day ( the option to use the calendar assigned to task was introduced in Primavera P6.7).

- sometimes tasks on progress have null values for Total float and early start and early finish, ok in theory they should not !! fix it by adding Not isnull ().

# Disclaimer #

there is no guaranty whatever that the Metrics are accurate, Tested using Excel 2007 32 Bit  and Excel 2013 64 Bit, still in beta stage, please if you encounter an error, send me an email with the detailed description and the system used using the provided sample xer file.

this software is done in my free time, my employer is not involved in any way possible.
