# Powerlifting Templates

This project contains two spreadsheet workbooks and four scripts for powerlifting coaching.

- The **athlete workbook** plans and records one 4-week training block for one athlete.
- The **coach workbook** collects the data from many athlete workbooks and shows team progress.

Both workbooks work in Microsoft Excel and in Google Sheets. Each workbook has one script for each application. The workbooks are optimized for Google Sheets.

The current template version is **2.0**. Both workbooks show the version on the Configuration tab, cell B3. Always use an athlete workbook and a coach workbook that have the same version.

## Terms

| Term | Meaning |
|---|---|
| Athlete | The person who trains. The coach workbook uses the word "lifter" for the athlete. |
| Block | One 4-week training cycle. One copy of the athlete workbook holds one block. |
| e1RM | Estimated one-repetition maximum. The workbooks calculate it from load, reps and RPE. |
| RPE | Rate of perceived exertion, on a scale of 4 to 10. |
| Set type | Work, LD (load drop), RD (rep drop), Repeat, AMRAP, Timed or Interval. |
| CS, PS, TS | Central stress, peripheral stress and total stress. TS = CS + PS. |

## Files

| File | Purpose |
|---|---|
| `AthleteTemplate.xlsx` | The athlete workbook. Make one copy for each athlete and each block. |
| `AthleteTemplate_Excel.bas` | Excel macros. They show or hide training days and exercise slots, and they reset the workbook data. |
| `AthleteTemplate_AppsScript.gs` | Google Sheets script. It does the same work as the Excel macros, and it shows or hides rows automatically. |
| `CoachWorkbook.xlsx` | The coach workbook. Use one copy for the full team. |
| `CoachWorkbook_Excel.bas` | Excel macro. It imports the Data tab from athlete workbook files. |
| `CoachWorkbook_AppsScript.gs` | Google Sheets script. It imports the Data tab from athlete Google Sheets. |
| `archive/` | Earlier template revisions. Git ignores this folder. |

## Cell colors

Both workbooks use the same color code:

- **Yellow cells with blue text** are coach inputs.
- **Light blue cells** are athlete inputs on the Week tabs.
- **Green text** shows a value that a formula copies from another tab.
- **Orange cells with a ✱ mark** show a week where the coach overrides the calculated sets, reps or RPE.

Do not type in cells that have no color. These cells contain formulas.

## Athlete workbook

### Tabs

| Tab | Content |
|---|---|
| Configuration | Athlete profile, schedule, weekly plan, settings, exercise library, RPE chart and block protocol. |
| Week 1 to Week 4 | One tab for each week. Each tab has up to 7 training days, with up to 8 exercise slots and 5 sets for each slot. The Week 4 tab also has the starting inputs for the next block. |
| Analysis | e1RM for each exercise, meet projection, weekly totals, stress index and forecast. |
| Data | One row for each set. Formulas fill this tab. Do not type in it. |

### Import the athlete workbook into Excel

1. Copy `AthleteTemplate.xlsx`. Give the copy the athlete name and the block number, for example `A Athlete - Block 1.xlsx`.
2. Open the copy in Excel.
3. Excel calculates all formulas when it opens the file. Wait until the calculation stops.
4. To use the macro, continue with the next procedure. Without the macro, all formulas still work, but you must hide or unhide the rows manually when you change the number of days or exercises.

### Install the athlete macro in Excel

1. Select **File > Save As**. Save the workbook as **Excel Macro-Enabled Workbook (.xlsm)**.
2. Push **Alt+F11** to open the Visual Basic editor.
3. Select **File > Import File**. Select `AthleteTemplate_Excel.bas`.
4. Close the Visual Basic editor.
5. Push **Alt+F8**. Select **ApplyTrainingDays**. Select **Run**.

The macro hides each day section that is above the value in **Training Days per Week** (Configuration, cell B24). It also hides each exercise slot that is above the value in **Exercises per Day** (cell B25). It does this on the Week tabs and in the block protocol. Run the macro again each time you change one of these values.

To run the macro automatically, add this code to the Configuration tab code module in the Visual Basic editor:

```vb
Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Range("TrainingDays,ExercisesPerDay")) Is Nothing Then ApplyTrainingDays
End Sub
```

### Import the athlete workbook into Google Sheets

1. Upload `AthleteTemplate.xlsx` to Google Drive.
2. Open the file. Select **File > Save as Google Sheets**.
3. Give the new Google Sheet the athlete name and the block number.
4. Share the Google Sheet with the athlete. The athlete needs edit access to log sets.
5. Share the Google Sheet with the coach. The coach import script needs view access at minimum.

### Install the athlete script in Google Sheets

1. In the Google Sheet, select **Extensions > Apps Script**.
2. Delete the sample code in the editor.
3. Paste all the text from `AthleteTemplate_AppsScript.gs`.
4. Select **Save**.
5. Reload the Google Sheet. A **Powerlifting** menu appears.
6. If Google asks for permission to run the script, give the permission.

The script runs each time that the Google Sheet opens. It also runs each time that you change **Training Days per Week** or **Exercises per Day**. To run it manually, select **Powerlifting > Refresh visible days & exercises**.

### Reset the workbook data

In Google Sheets, use the **Powerlifting** menu. In Excel, push **Alt+F8** and run the macro.

| Google Sheets menu item | Excel macro | What it clears | What it keeps |
|---|---|---|---|
| Reset logged athlete data | `ResetLoggedData` | Athlete loads, sets, reps, times, RPE, notes, bodyweight and session RPE on all Week tabs | The protocol, the prescribed loads and the Week 1 carry-in |
| Reset training block | `ResetTrainingBlock` | The logged data, the prescribed loads and the block protocol. It asks if you also want to clear the Week 1 carry-in | The profile, schedule, weekly plan, settings, exercise library and RPE chart |

In Google Sheets, use **File > Version history** to undo a reset. In Excel, you cannot undo a macro. Save a copy first.

### Set up a new block

The coach completes these steps on the Configuration tab before Week 1 starts.

1. **Section 1, Athlete Profile.** Type the athlete name, date of birth, sex, bodyweight, weight class, federation, division, equipment and units. The athlete name must agree exactly with the name in the coach workbook roster.
2. **Section 2, Schedule & Countdown.** Type the block number, the block start date, the training days per week (1 to 7) and the exercises per day (1 to 8). Type each planned competition in the competition table. The workbook selects the next competition automatically.
3. **Section 3, Weekly Plan & Training Days.** Select a phase for each week. Type the RPE and set adjustments for each week. Type the day offset and the session focus for each training day.
4. **Section 4, Evaluation & Forecast Settings.** Change the tolerances and forecast settings if the defaults are not correct for the athlete.
5. **Section 5, Exercise Library.** Type up to 30 exercises. Rows 1 to 3 must be the competition squat, bench press and deadlift. For each exercise, type the category, the tested 1RM, the date tested, the movement, CS × and PS ×.
6. **Section 6, RPE Chart.** The chart covers 1 to 15 reps and RPE 4 to 10. Change the chart only if the athlete uses a different RPE-to-percentage table. The values must decrease from left to right and from top to bottom. The values for 13 to 15 reps and for RPE 4 to 5.5 are extrapolated from the published chart.
7. **Section 7, Block Protocol.** For each day and each exercise slot, select the exercise. Type the protocol for up to 5 sets. Read the instructions in the section header for the set types and the weekly progression.

### Categories and movements

The Analysis tab uses the **Category** column to calculate tonnage:

| Category | Analysis row |
|---|---|
| Squat, Squat CE, Squat SDE, Squat SPE | Squat tonnage |
| Bench, Bench CE, Bench SDE, Bench SPE | Bench tonnage |
| Deadlift, Deadlift CE, Deadlift SDE, Deadlift SPE | Deadlift tonnage |
| Upper Accessory, Lower Accessory, and all GPE categories | Accessory tonnage (incl. GPE) |

The Analysis tab uses the **Movement** column to calculate the stress index. The stress tables have one row each for Squat, Push, Pull, Hinge and Other.

### Set types

| Set type | What the athlete does |
|---|---|
| Work | The main set. Use Sets × Reps @ RPE. Increase the load until the set agrees with the target RPE. |
| LD 5 or LD 10 | Load drop. Decrease the load of the set above by 5 % or 10 %. |
| RD 1 to RD 5 | Rep drop. Use the same load as the set above, with 1 to 5 fewer reps. |
| Repeat | Do the set above again. Leave Sets, Reps and RPE empty to copy the set above exactly. Type a Sets value only to change the number of repeats. |
| AMRAP | Do as many reps as possible, and stop at the target RPE. If the RPE is empty, the target is RPE 10. The Reps value is an optional minimum. The athlete must type the completed reps. |
| Timed | Do Sets × seconds. Type the seconds in the **Reps / Secs** column. |
| Interval | Do Sets × work seconds, with a rest between sets. Type the work seconds in **Reps / Secs** and the rest seconds in **Drop / Rest (s)**. |

Set 1 of each exercise can be Work, AMRAP, Timed or Interval. If you select LD, RD or Repeat for set 1, the workbook uses Work.

Timed and Interval sets count for sets logged, compliance and timed work. They have no e1RM, no tonnage and no stress value. For these sets, the load is optional.

### Log a training week

Before the week starts, the coach can type a **Prescribed Load** for each set in the yellow cells. The Week tab compares the athlete load with the prescribed load and with the estimated load.

The athlete completes these steps on the Week tab for the current week.

1. Find the day section for the training day.
2. For each set, type the actual load, sets, reps and RPE in the light blue cells. For Timed and Interval sets, type the seconds in the reps column. If the sets or reps agree with the prescription, you can leave those cells empty.
3. Type notes in the notes row below each exercise.
4. On Weeks 2 to 4, type notes about the previous week in the **Previous week notes** row at the top of the tab.

Each Week tab calculates an end-of-week summary at the top right. The next Week tab copies this summary into its carry-in table. Week 4 sends its summary to the Analysis tab.

### Start the next block

1. Make a copy of the completed athlete workbook for the new block.
2. In the completed workbook, go to the **NEXT-BLOCK STARTING INPUTS** table at the bottom of the Week 4 tab. Copy cells C456:F485.
3. In the new workbook, select cell C8 on the Week 1 tab. Select **Paste special > Values only**.
4. In the new workbook, run **Reset training block**. Select **No** when it asks to clear the carry-in.
5. On the Configuration tab, increase the block number by 1. Type the new block start date.
6. Type notes about the previous block in the **Previous block notes** row on the Week 1 tab.

The table uses the best e1RM set from the last week in which the athlete logged each exercise. The rows have the same order as the exercise library. Do not change the order of the library before you paste.

## Coach workbook

### Tabs

| Tab | Content |
|---|---|
| Configuration | Coach and team settings, forecast and flag settings, DOTS coefficients and the roster. |
| Analysis | Progress for one athlete over a window of blocks or weeks. |
| Team | One row for each athlete at the latest block, with flags. |
| Data | The imported set rows from all athlete workbooks. It uses the same 46 columns (A to AT) as the athlete Data tab. |

### Prepare the coach workbook

1. Copy `CoachWorkbook.xlsx`.
2. On the Configuration tab, type the coach name, the team name and the units. The units must agree with the athlete workbooks.
3. In section 3, Roster, type one row for each athlete. The **Lifter** name must agree exactly with the **Athlete Name** in the athlete workbook.
4. Set **Status** to Active, Inactive or Prospect. The Google Sheets import ignores Inactive athletes.
5. The Data tab contains simulated sample data for 4 athletes. Delete it before you import real data. Use the procedure in your application below.

### Import athlete data in Excel

1. Save the coach workbook as **Excel Macro-Enabled Workbook (.xlsm)**.
2. Push **Alt+F11**. Select **File > Import File**. Select `CoachWorkbook_Excel.bas`.
3. To delete the sample data, select the rows from row 5 to the last row of the Data tab. Delete the rows.
4. Push **Alt+F8**. Select **ImportLifterWorkbooks**. Select **Run**.
5. Select one or more athlete workbook files. Select **Open**.
6. A message shows the number of rows that the macro imported.

Each athlete workbook must be saved at least once in Excel or Google Sheets before you import it. Otherwise the formula values do not exist in the file.

### Import athlete data in Google Sheets

1. Convert `CoachWorkbook.xlsx` to a Google Sheet. Use the same steps as for the athlete workbook.
2. Select **Extensions > Apps Script**. Paste all the text from `CoachWorkbook_AppsScript.gs`. Select **Save**.
3. Reload the Google Sheet. A **Coach** menu appears.
4. In the roster, type the URL of each athlete Google Sheet in the **Lifter Workbook URL** column.
5. To delete the sample data, select **Coach > Clear ALL data rows**.
6. Select **Coach > Import all active lifters**. To import one athlete, select **Coach > Import one lifter** and type the athlete name.
7. A message shows the result for each athlete. A WARNING means that some rows contain a different athlete name than the roster, or come from a different template version.
8. If you paste rows into the Data tab manually, select **Coach > Refit data ranges** after you paste.

### How the import works

- The import reads the Data tab of each athlete workbook.
- The import keeps only rows from Weeks 1 to 4 that the coach prescribed or the athlete logged. It ignores the carry-in rows from the previous block.
- For each athlete and block in the import, the import replaces the rows that are already in the coach Data tab. Rows from other blocks do not change.
- In Google Sheets, the import also adjusts the size of the Data tab to the imported rows. This keeps the workbook fast.
- The **Template Ver.** column in the roster shows the template version of the latest block for each athlete. A red cell shows a version that is not the same as the coach workbook version. Workbooks from before version 2.0 show version 1.0.
- You can import the same block again during the block. The import replaces the old rows with the new rows.

## Change the templates

The scripts contain row numbers and column numbers as constants. If you change the layout of a workbook, examine the scripts.

| Script | Constant | Current value | Change it when |
|---|---|---|---|
| Both athlete scripts | `GRID_START` | 39 | You add or delete rows above Day 1 on the Week tabs. |
| Both athlete scripts | `BLOCK_ROWS` | 59 | You change the number of rows in one day section. |
| Both athlete scripts | `PROTOCOL_START` | 142 | You add or delete rows above the block protocol on the Configuration tab. |
| Both athlete scripts | `PROTOCOL_DAY` | 40 | You change the number of protocol rows for one day. |
| Both coach scripts | `TEMPLATE_VERSION` | 2 | You change the template version. Also change cell B3 on both Configuration tabs. |
| Both coach scripts | `FIRST_ROW` | 5 | You move the first data row on the Data tab. |
| Both coach scripts | `NCOLS` and column indexes | 46 (A to AT) | You add, delete or move a column on the Data tab. |

The athlete Data tab and the coach Data tab must keep the same columns. If you change the columns in one workbook, make the same change in the other workbook.

The Google Sheets script in each existing athlete Google Sheet is a separate copy. After you change a script file, paste the new text into each Google Sheet that uses it.
