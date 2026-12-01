# Hospital Emergency Room Dashboard in Excel: Monthly Report

An interactive **Hospital Emergency Room (ER) dashboard built entirely in Microsoft Excel (no Power BI)**. It uses an Excel Table, helper columns, PivotTables, PivotCharts, Slicers and Sparklines to track patient volume, waiting time, patient satisfaction and admissions, with month and year filters.
---

## Project Objective
Help hospital management answer:
- How many patients visit the ER each month?
- How long do patients wait, and how many are seen on time vs delayed?
- How satisfied are patients?
- What share of patients get admitted?
- Which age groups and departments see the most patients?
- How does the gender split look?

## Dataset
- **Type:** Hospital emergency room patient records (admission date, patient details, wait time, satisfaction score, department referral, admission status)
- **Period:** Financial year view (Apr to Mar), with a 2023 / 2024 year toggle
- **Key fields:** Patient ID, Admission Date, Gender, Age, Department Referral, Admission Status, Wait Time, Satisfaction Score

## Excel Features Used
| Feature | Purpose |
|---------|---------|
| Excel Table (`tblER`) | Clean, auto-expanding data source |
| Formulas (IF, TEXT, YEAR, AVERAGE) | Helper columns for month, year, delay flag |
| PivotTables | Summaries behind every KPI and chart |
| PivotCharts | Pie, donut, column and bar charts |
| Slicers + Report Connections | Month and Year filters control the whole dashboard |
| Sparklines (area) | Trend lines inside the KPI cards |
| Data Bars | Visual bars in the Admission Status table |
| GETPIVOTDATA | KPI cards that react to the slicers |

---

## Sheets in the Workbook
| Sheet | Contents |
|-------|----------|
| `Data` | Cleaned dataset as table `tblER` with helper columns |
| `Pivots` | All PivotTables used by the dashboard |
| `Dashboard` | Final dashboard: title, KPI cards, charts, slicers |

---

## Data Cleaning in Excel
1. Converted the raw data into an Excel Table (Ctrl + T) and named it `tblER`.
2. Checked duplicates with Data > Remove Duplicates on Patient ID.
3. Checked blanks using filters and `=COUNTBLANK()` on key columns.
4. Standardised text values (Gender, Admission Status, Department Referral) and removed extra spaces with `TRIM()`.
5. Fixed the date column so Excel reads it as a real date, not text.
6. Validated numeric columns: age range, wait time and satisfaction score.
7. Replaced missing department referrals with the label **"None"**.

> Update this section with the results of your own checks.

---

## Helper Columns
Added at the end of `tblER` (adjust the column names to match your data):

| Column | Formula |
|--------|---------|
| `Month` | `=TEXT([@[Admission Date]],"mmm")` |
| `Year` | `=YEAR([@[Admission Date]])` |
| `Month_No` | Financial-year order number (Apr = 1 ... Mar = 12), used to sort the month slicer |
| `Wait_Status` | `=IF([@[Wait Time]]>Target_Wait,"Delay","On Time")` |
| `Admitted_Flag` | `=IF([@[Admission Status]]="Admitted",1,0)` |

`Target_Wait` is a named cell holding the wait-time target. Change this one cell to re-define what counts as a delay.

Age groups are created by right-clicking the Age field in the PivotTable > **Group**: starting at 0, ending at 79, by 10.

---

## Dashboard Details

**Title:** Hospital Emergency Room Dashboard: Monthly Report

### KPI Cards
Values shown for **September 2023**:

| KPI | Value | How it is calculated |
|-----|-------|----------------------|
| No. of Patients | 469 | Count of Patient ID |
| Avg Wait Time | 34.27 | Average of Wait Time |
| Satisfaction Score | 4.98 | Average of Satisfaction Score |

Each card has an **area sparkline** showing the trend over the period. KPI numbers use `GETPIVOTDATA` on a PivotTable connected to the slicers, so they change when a month or year is clicked.

### Admission Status Table
| Status | Patients | % |
|--------|----------|---|
| Not admitted | 220 | 46.91% |
| Admitted | 249 | 53.09% |

Data Bars in the % column show the split at a glance.

### Charts (all PivotCharts)
| # | Chart type | Setup | What it shows |
|---|-----------|-------|---------------|
| 1 | Pie chart | Legend: `Wait_Status`, Values: Count of Patient ID | Delay 55% vs On Time 45% |
| 2 | Donut chart | Legend: `Gender`, Values: Count of Patient ID | Female 47% vs Male 53% |
| 3 | Column chart | Axis: Age group, Values: Count of Patient ID | Patients by age group |
| 4 | Horizontal bar chart | Axis: `Department Referral`, Values: Count of Patient ID, sorted descending | Patients by department referral |

### Slicers
- **Month** (Apr to Mar), custom sorted with `Month_No`
- **Year** (2023 / 2024), styled as toggle buttons

To make them control everything: right-click the slicer > **Report Connections** > tick every PivotTable. All PivotTables must be built from the same table `tblER`.

### Design
| Element | Choice |
|---------|--------|
| Background and cards | Soft green with rounded rectangles |
| Primary chart colour | Blue |
| Highlight colour | Orange (selected slicer, KPI sparklines) |
| Icons | Hospital, patient, hourglass and group icons |
| Layout | Gridlines and headings off, slicers on the left, KPIs on top |

---

## Key Insights (September 2023)
- **469 patients** visited the ER, with an average wait time of **34.27**.
- **55% of patients were delayed** and only 45% were seen on time. Waiting time is the main area to improve.
- **53.09%** of patients were admitted and **46.91%** were not.
- **40-49** is the busiest age group with 66 patients, and **70-79** is the lowest with 52. Patient numbers are spread fairly evenly across ages.
- Most patients (**260**, about 55%) had no department referral. **General Practice (107)** and **Orthopedics (48)** are the top referrals.
- Gender split is nearly balanced: 53% male and 47% female.
- Average satisfaction score is **4.98**.

> These numbers are for the selected month and year. Click other months to compare trends.

## Recommendations
- Add staff during peak hours to cut the 55% delay rate
- Review the triage process, since over half of patients have no referral
- Plan General Practice and Orthopedics capacity around demand
- Track satisfaction against wait time to see if delays hurt the score

---

## How I Built It (Step by Step)
1. Loaded the data and converted it into the table `tblER`.
2. Cleaned the data and added the helper columns.
3. Created one PivotTable per KPI and chart on the `Pivots` sheet.
4. Inserted PivotCharts and formatted them.
5. Built the KPI cards with `GETPIVOTDATA` and added sparklines.
6. Added Month and Year slicers and connected them to all PivotTables.
7. Designed the layout on the `Dashboard` sheet with icons and rounded shapes.

---

## Why Excel Instead of Power BI?
- Works on any laptop with no extra software
- Easy for hospital staff to open, edit and share
- Shows strong fundamentals: formulas, PivotTables and dashboard design

## Repository Structure
```
├── data/            # dataset (CSV)
├── dashboard/       # Hospital_ER_Dashboard.xlsx
├── images/          # dashboard screenshots
└── README.md
```

## Author
VANSH RAJPUT, Aspiring Data Analyst
LinkedIn |https://www.linkedin.com/in/rajputvansh/
