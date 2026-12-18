# Case Study 2 – Student Marks and Stock Analysis

An Excel case study with two tasks, each worth 25 marks. File: `Case_Study_2_Student_Marks_and_Stock_Analysis.xlsx`.

## Sheets

### `B-25 marks` – Student marks

Analysis of 20 students from four states (Delhi, Gujarat, Bihar, Orissa).

| Task | What it does | Where |
|------|--------------|-------|
| 1 | Grades each student with a nested IF | `StudentMarks[Result]`, `F13:F32` |
| 2 | State summary with COUNTIF, SUMIF, AVERAGEIF and RANK | `B4:F8` |
| 3 | Dataset converted to an Excel Table named `StudentMarks` | `B12:H32` |
| 4 | Joins last name, first name, marks, state and result into one text | `StudentMarks[Concatenate]`, `H13:H32` |

**Grading rules**

| Marks | Result |
|-------|--------|
| below 35 | FAIL |
| 35 to under 50 | PASS |
| 50 to under 60 | 2nd Class |
| 60 to 75 | 1st Class |
| above 75 | DISTINCTION |

**State summary**

| State | Students | Total | Average | Rank |
|-------|---------:|------:|--------:|-----:|
| Delhi | 6 | 417 | 69.50 | 1 |
| Orissa | 4 | 232 | 58.00 | 2 |
| Gujarat | 6 | 322 | 53.67 | 3 |
| Bihar | 4 | 197 | 49.25 | 4 |

### `C-25 marks` – Stock analysis

Daily prices from 1 March to 30 June 2021 (82 trading days): open, high, low, close, shares traded and turnover (Rs. Cr).

| Task | What it does | Where |
|------|--------------|-------|
| 1 | Date dropdowns with VLOOKUP, for 10 dates | dates in `R7:R16`, results in `S7:X16` |
| 2 | Three charts of the June 2021 closing price (line, column, area) | chart objects on the sheet, data `A67:E88` |

- The named range `data` covers `A6:G88` and is used by every VLOOKUP.
- Each date cell in `R7:R16` is a dropdown listing all dates in `A7:A88`.
- Pick a different date in the dropdown and the row updates.

## Key formulas

```
Result       =IF([@Marks]<35,"FAIL",IF([@Marks]<50,"PASS",IF([@Marks]<60,"2nd Class",IF([@Marks]<=75,"1st Class","DISTINCTION"))))
Count        =COUNTIF(StudentMarks[State],B5)
Total        =SUMIF(StudentMarks[State],B5,StudentMarks[Marks])
Average      =AVERAGEIF(StudentMarks[State],B5,StudentMarks[Marks])
Rank         =RANK(E5,$E$5:$E$8,0)
Lookup       =VLOOKUP($R7,data,MATCH(T$6,$A$6:$G$6,0),FALSE)
```

(`[@Marks]` is shorthand for the `StudentMarks[[#This Row],[Marks]]` form stored in the file.)

## How to use

1. Open the file in Excel 2019 or newer, or Excel for Microsoft 365. `CONCAT` is not available in older versions.
2. On `C-25 marks`, click any date in `R7:R16` and choose a date from the dropdown.
3. To add a student, type directly under the last row of the table. The table grows and the formulas fill down.

## Things to know

- The stored value in the Concatenate column was `#NAME?` in the supplied file. The formula is valid; recalculate (Ctrl+Alt+F9) to see the text, for example `Chopra Masum 59 Delhi 2nd Class`.
- The Concatenate order is last name, first name, marks, state, result. The task's own example puts state before marks, so confirm the order your instructor expects.
- The state summary is headed "City" but lists states.
- A state summary formula range such as `$E$5:$E$8` must be widened if you add a new state.

## Verification

A recalculated copy had 116 formulas and 0 errors. Totals, grade counts and June 2021 statistics were also recomputed independently and matched.

## Full report

See the separate project report for the detailed method, results and notes.
