# Data-Cleaning-Excel-Project
Cleaning a messy dataset in Excel: removing duplicates, fixing missing values, and standardizing inconsistent entries, with a full cleaning log.

## Objective
Take a raw enrollment dataset full of duplicates, blanks, wrong data types and inconsistent spellings, and turn it into a consistent table that is ready for analysis. I wanted to do this using only Excel, and to document every decision so someone else can follow and check it.

## Data
- **Source:** training assignment dataset (practice data). *Techcrush.*
- **Size:** 10,000 rows and 20 columns in the raw sheet (`Master_Sheet`).
- **What each row is:** one student enrollment, with the student, location, branch, institution, subject, score, attendance, tuition fee, amount paid and payment status.
- **Reference sheets used for lookups:** `Student_Master` (600 students), `Location_Master`, `Branch_Master`, `Subject_Master`, `Programme_Master`.

  | Sheet | Purpose |
|---|---|
| `Master_Sheet` | Raw data, left untouched |
| `Student_Transactions` | Working sheet: helper-function columns next to each cleaned column, plus a blank-count summary |
| `Student_Master`, `Location_Master`, `Branch_Master`, `Subject_Master`, `Programme_Master` | Lookup tables |
 
**Unique identifier:** I used `Enrollment ID`, not `Student ID`. The same student appears in many enrollments (603 distinct Student IDs across 10,000 rows), so Student ID cannot identify a row.

## Methods
 
Every step is done with built-in Excel features
 
| # | Problem found | Column(s) | Fix | Excel tool |
|---|---|---|---|---|
| 1 | 35 Enrollment IDs appear twice, each time under a different Student ID | Enrollment ID | Both copies of each pair deleted (70 rows). No master list exists to tell which copy is right, and inventing values would be worse | Conditional Formatting (duplicate values) |
| 2 | Dates not stored as dates | Enrollment Date | Converted to short date format | Number format, Text to Columns |
| 3 | Mixed spellings and stray spaces (`female`, ` Male `, `FEMALE`, `Female `) | Gender | Standardized to `Male` / `Female` | `LEN`, `TRIM`, `PROPER` |
| 4 | City values at neighbourhood level (Garki, Wuse, Lekki, Yaba and so on) | City | Replaced with the state's main city, so each state has one city | Find and Replace |
| 5 | Missing values | All columns | Counted blanks per column to see the size of the problem | `COUNTBLANK` |
| 6 | Missing Student ID, Gender, State, Student Name | Student ID, Gender, State, Student Name | Filled from the master sheets where a match exists | `XLOOKUP`, `IF`, `OR` |
| 7 | Inconsistent text and blank institutions | Institution | Cleaned text, and set blanks to `Unknown` (no master sheet to confirm them) | `TRIM`, `PROPER`, Find and Replace |
| 8 | Numbers stored as text, some with a leading apostrophe | Tuition Fee | Tested with `ISNUMBER`, converted with `VALUE`, removed apostrophes | `ISNUMBER`, `VALUE`, Find and Replace |
| 9 | Branch did not match the city | Branch | Rebuilt from the city, `Unknown` when no match | Nested `IF` / `OR` |
| 10 | Stray minus signs in values | Score, Attendance | Removed the `–` sign | Find and Replace |
| 11 | Blank numeric values | Score, Attendance, Tuition Fee, Age, Amount Paid | Calculated each column's median and filled the blanks with it | `AVERAGE`, `MEDIAN`, Go To Special (Blanks) |
| 12 | Blank Payment Status | Payment Status | `Paid` if Amount Paid equals Tuition Fee, `Partial` if less, `Unknown` otherwise | Nested `IF` / `OR` |
 
Median fill values used: Age 14, Score 65.1, Attendance 82.3, Tuition Fee 90,000, Amount Paid 55,000. 

## Key findings
| Check | Before | After |
|---|---|---|
| Rows | 10,000 | 9,930 |
| Duplicate Enrollment IDs | 35 (70 rows) | 0 |
| Blank cells (across 15 columns) | 1,049 | 0 empty cells |
| Gender spellings needing a fix | 119 rows (plus 50 blank) | 2 clean values, no blanks |
| Tuition fees stored as text | 62 | 0 |
| Student IDs recovered from `Student_Master` | 92 blank | 68 recovered, 24 left as `Unknown` |
| Genders recovered from `Student_Master` | 50 blank | 50 recovered |
| States recovered from `Location_Master` | 44 blank | 43 recovered, 1 left as `Unknown` |
| Student Names recovered | 105 blank | 80 recovered, 25 left as `Unknown` |
| Payment Status | 45 blank | Paid 2,459, Partial 7,378, Unknown 93 |

## How to reproduce
1. Download `Excel_Workbook.xlsx` and open it in Excel 365 or Excel 2021 (the `XLOOKUP` function is not available in older versions).
2. Open `Master_Sheet` to see the raw data, then `Student_Transactions` to see the cleaned version.
3. In `Student_Transactions`, each cleaned column sits next to a helper column holding its formula (for example `Gender Function_Trim`, `Branch Function_if`, `Payment Status function`). Click a cell to see the formula.
4. The cleaning order is the order of the table in the Methods section, and the `COUNTBLANK` summary block at the right of the sheet shows the blank count for every column.

 ## Limitations and next steps
- **Duplicates:** deleting both copies removes 70 enrollments that may be genuine. With a source system, I would check them instead of removing them.
- **Mixed column:** 74 Enrollment Dates are the text `Not Specified`, so that column contains dates and text together.
- **Manual process:** all cleaning was done by hand in Excel, so it cannot be re-run automatically. Next step: redo the same cleaning in R or Power Query, so it is reproducible.
