# Construction Project Management Analysis

## Project Overview
This project focuses on analyzing construction project management data using Microsoft Excel to identify operational trends, monitor project performance, and support data-driven decision-making.

## Project Objectives
- Clean and validate construction project data.
- Identify duplicate records, missing values, and data inconsistencies.
- Analyze open, closed, and overdue forms.
- Track outstanding actions across construction projects.
- Identify monthly reporting trends.
- Develop an interactive dashboard to visualize key performance indicators (KPIs).

## Tools and Skills
- Microsoft Excel
- Data Cleaning and Validation
- Excel Formulas and Functions
- Conditional Formatting
- Pivot Tables
- Charts and Data Visualization
- Dashboard Development
- KPI Reporting

## Data Analysis Process
1. Ask - Define business questions.
2. Prepare - Collect and understand the dataset.
3. Process - Clean and validate data.
4. Analyze - Identify patterns and trends.
5. Share - Present findings through dashboards.
6. Act - Provide data-driven recommendations.

## Data Cleaning Progress
- [ ] Check duplicate records
- [ ] Identify missing values
- [ ] Remove unnecessary spaces
- [ ] Standardize data formats
- [ ] Validate date formats
- [ ] Check data consistency

## Project Status
## Phase 1: Ask – Business Understanding

**Status:** Completed

### Business Problem

Construction project management involves tracking multiple projects, inspection forms, outstanding actions, and project statuses. Without effective data analysis, identifying overdue activities, unresolved issues, and project performance trends can be challenging.

This project aims to analyze construction project management data to improve visibility into project performance, identify operational inefficiencies, and support data-driven decision-making.

### Business Objectives

- Monitor overall construction project performance.
- Identify open, closed, and overdue forms.
- Evaluate outstanding actions across construction projects.
- Identify projects with the highest number of unresolved actions.
- Analyze construction reporting trends over time.
- Develop an interactive Excel dashboard to communicate key performance indicators.
- Provide actionable recommendations to improve project monitoring and operational efficiency.

### Key Business Questions

1. How many construction projects and report forms are included in the dataset?
2. What percentage of report forms are open and closed?
3. How many outstanding actions require attention?
4. Which projects have the highest number of open actions?
5. Which projects have the highest number of overdue forms?
6. Which report form types have the most outstanding actions?
7. How does construction reporting activity change over time?
8. What opportunities exist to improve project performance and operational efficiency?

### Target Stakeholders

- Project Managers
- Project Coordinators
- Construction Managers
- Operations Managers
- Quality Assurance Teams
- Business Analysts

### Expected Deliverables

- Cleaned and validated Excel dataset
- Data cleaning documentation
- Key Performance Indicators (KPIs)
- Pivot tables and charts
- Interactive Excel dashboard
- Key findings and actionable business recommendations

 ## Phase 2: Prepare – Data Collection and Understanding

**Status:** Completed

### Dataset Overview

The dataset contains construction project management records, including report forms, project names, status information, action counts, overdue indicators, and reporting dates.

| Dataset Information | Description |
|---|---|
| Dataset Name | Construction Project Management |
| Data Source | Add original dataset source and link |
| Original File Format | CSV |
| Analysis Tool | Microsoft Excel |
| Original Record Count | 10,254 |
| Original Column Count | 17 |
| Data Type | Structured, tabular data |
| Industry | Construction and Project Management |

### Data Dictionary

| Column | Field Name | Description |
|---|---|---|
| A | Ref | Report form reference identifier |
| B | Status | Detailed report status |
| C | Location | Location associated with the record |
| D | Name | Name or title associated with the report |
| E | Created | Date the report was created |
| F | Type | Report or form type |
| G | Status Changed | Date the report status was changed |
| H | Open Actions | Number of outstanding actions |
| I | Total Actions | Total number of associated actions |
| J | Association | Association information related to the record |
| K | OverDue | Overdue status indicator |
| L | Images | Image-related information |
| M | Comments | Comment-related information |
| N | Documents | Document-related information |
| O | Project | Construction project name |
| P | Report Forms Status | Overall report form status |
| Q | Report Forms Group | Report form classification or group |

### Data Preparation Activities

- Imported the original CSV dataset into Microsoft Excel.
- Reviewed the dataset structure, column names, and record count.
- Examined numerical, categorical, and date fields.
- Identified relevant fields required to answer business questions.
- Preserved the original dataset to maintain data integrity.
- Created a separate worksheet for data cleaning and transformation.
- Created a data cleaning log to document validation results and corrective actions.

### Excel Workbook Structure

| Worksheet | Purpose |
|---|---|
| Raw_Data | Preserve the original dataset |
| Cleaned_Data | Store cleaned and validated records |
| Data_Cleaning_Log | Document data quality checks and corrective actions |
| Analysis | Perform exploratory data analysis and develop KPIs |
| Dashboard | Present key metrics and interactive visualizations |

### Data Quality Considerations

The following potential data quality issues were considered before analysis:

- Duplicate records
- Missing values
- Unnecessary spaces
- Inconsistent date formats
- Invalid dates
- Inconsistent action counts
- Unavailable status values
- Missing project names
- Record count discrepancies

### Data Preparation Outcome

The dataset was imported, organized, and reviewed to establish a structured foundation for data cleaning, exploratory data analysis, and dashboard development.

## Phase 3: Process – Data Cleaning and Validation

**Status:** Completed

Data cleaning was performed using Microsoft Excel to ensure data accuracy, consistency, completeness, and reliability before conducting exploratory data analysis.

The original dataset was preserved in the `Raw_Data` worksheet, while all data cleaning activities were performed in the `Cleaned_Data` worksheet. A separate `Data_Cleaning_Log` worksheet was maintained to document cleaning activities, results, and corrective actions.

### 1. Duplicate Records

- Reviewed the dataset for duplicate records.
- Used Excel's Remove Duplicates feature to identify and remove identical records.
- Reviewed repeated reference identifiers to avoid removing legitimate records.

**Excel Formula:**

`=IF(COUNTIF($A$2:$A$10255,A2)>1,"Duplicate","Unique")`

### 2. Missing Values

- Identified missing values across relevant data fields.
- Reviewed missing information before determining appropriate corrective actions.
- Preserved records containing useful information to prevent unnecessary data loss.

**Excel Formula:**

`=COUNTBLANK(Cleaned_Data!A2:A10255)`

### 3. Removal of Unnecessary Spaces

- Reviewed text fields for leading, trailing, and unnecessary spaces.
- Used the TRIM function to standardize text values and improve data consistency.

**Excel Formulas:**

`=TRIM(B2)`

`=SUMPRODUCT(--(Cleaned_Data!B2:B10255<>TRIM(Cleaned_Data!B2:B10255)))`

### 4. Date Format Standardization

- Converted text-formatted dates into valid Excel dates using the Text to Columns feature.
- Standardized the Created and Status Changed date fields.
- Used the ISNUMBER function to verify date conversion.

**Excel Formulas:**

`=ISNUMBER(E2)`

`=ISNUMBER(G2)`

### 5. Date Validation

- Validated Created and Status Changed dates.
- Checked for missing dates, invalid formats, and chronological inconsistencies.
- Confirmed that all records passed the applied date validation checks.

**Excel Formula:**

`=IF(OR(E2="",G2=""),"Missing Date",IF(OR(NOT(ISNUMBER(E2)),NOT(ISNUMBER(G2))),"Invalid Format",IF(G2<E2,"Invalid Date","Valid")))`

### 6. Data Consistency Validation

#### Action Count Validation

- Validated Open Actions and Total Actions.
- Checked for missing, nonnumeric, negative, and inconsistent action counts.
- Verified whether Open Actions exceeded Total Actions.

**Excel Formula:**

`=IF(OR(H2="",I2=""),"Missing Value",IF(OR(NOT(ISNUMBER(H2)),NOT(ISNUMBER(I2))),"Invalid Format",IF(OR(H2<0,I2<0,H2>I2),"Inconsistent","Valid")))`

#### Status Consistency

- Reviewed unique status categories.
- Identified Open, Closed, and unavailable status values.
- Flagged unavailable values to prevent incorrect status classification.

**Excel Formulas:**

`=SORT(UNIQUE(Cleaned_Data!B2:B10255))`

`=SORT(UNIQUE(Cleaned_Data!P2:P10255))`

`=SUMPRODUCT(--ISNA(Cleaned_Data!P2:P10255))`

#### Overdue Indicator Validation

- Reviewed unique overdue indicator values to identify inconsistent categories.

**Excel Formula:**

`=UNIQUE(Cleaned_Data!K2:K10255)`

#### Project Name Consistency

- Reviewed unique project names.
- Identified missing project information.
- Reviewed project naming consistency to support accurate project-level reporting.

**Excel Formulas:**

`=SORT(UNIQUE(Cleaned_Data!O2:O10255))`

`=COUNTBLANK(Cleaned_Data!O2:O10255)`

### 7. Final Record Count Verification

- Compared original and cleaned dataset record counts.
- Verified the number of records removed during data cleaning.
- Reviewed record counts to prevent unintended data loss.

**Original Record Count:**

`=COUNTA(Raw_Data!A:A)-1`

**Final Record Count:**

`=COUNTA(Cleaned_Data!A:A)-1`

**Records Removed:**

`=COUNTA(Raw_Data!A:A)-COUNTA(Cleaned_Data!A:A)`

### Data Cleaning Summary

| Metric | Result |
|---|---|
| Original Records | 10,254 |
| Original Columns | 17 |
| Duplicate Records Removed | Enter actual count |
| Final Record Count | Enter actual count |
| Date Validation Errors | 0 |
| Data Cleaning Status | Completed |

### Excel Functions and Tools Used

- IF
- OR
- NOT
- COUNTIF
- COUNTA
- COUNTBLANK
- SUMPRODUCT
- TRIM
- ISNUMBER
- ISNA
- SORT
- UNIQUE
- Remove Duplicates
- Text to Columns
- Data Filtering
- Data Validation Checks

### Data Cleaning Outcome

The dataset was reviewed and processed using Excel data cleaning and validation techniques to prepare it for exploratory data analysis, KPI development, pivot tables, and dashboard creation.

## Phase 4: Analyze

**Status:** Completed

### 4.1 Report Form Status Analysis

**Objective**

Analyze the distribution of construction report form statuses to evaluate overall project progress and identify outstanding work.

**Methodology**

- Created a Pivot Table to summarize report forms by status.
- Calculated the percentage distribution of Closed, Open, and Unknown report forms.
- Created a Pie Chart in Microsoft Excel to visualize the status distribution.
- Used dynamic Excel formulas to calculate chart labels and percentages.

**Analysis Results**

| Report Form Status | Total Forms | Percentage |
|---|---:|---:|
| Closed | 7,535 | 73.48% |
| Open | 2,717 | 26.50% |
| Unknown | 2 | 0.02% |
| **Total** | **10,254** | **100.00%** |

**Key Findings**

- The dataset contains 10,254 report forms across eight construction projects.
- Approximately 73.48% of all report forms have been closed.
- A total of 2,717 report forms remain open, representing 26.50% of all records.
- Only two report forms have an unknown status, representing 0.02% of the dataset.

**Business Recommendations**

- Prioritize the review and resolution of outstanding report forms.
- Conduct project-level analysis to identify projects with lower closure rates.
- Investigate report forms with unknown statuses to improve data quality.
- Monitor report form closure rates regularly to support project management decisions.

### 4.2 Project Performance Analysis

**Objective**

Evaluate individual construction project performance by comparing report form volumes, outstanding report forms, and closure rates across eight projects.

**Methodology**

- Created a Pivot Table to summarize report forms by project and status.
- Sorted projects by total report form volume.
- Calculated individual project closure rates using Excel's IFERROR function.
- Created a Stacked Bar Chart to compare Closed, Open, and Unknown report forms across projects.

**Key Findings**

- Project 1328 has the highest report form volume, with 4,043 records.
- Project 1328 has 1,399 open report forms, accounting for approximately 65.40% of all outstanding forms.
- Project 1340 has the highest closure rate of 93.95%.
- Projects 1343 and 1345 both achieved a closure rate of 91.92%.
- Project 1335 has the lowest closure rate of 55.85%, followed by Project 1338 at 58.82%.
- Three of the eight projects have closure rates below the overall closure rate of 73.48%.
- Both report forms with unknown statuses belong to Project 1329.

**Business Recommendations**

- Prioritize Project 1328 due to its high volume of outstanding report forms.
- Investigate factors contributing to lower closure rates in Projects 1335 and 1338.
- Review the processes used by projects with higher closure rates to identify potential best practices.
- Investigate unknown report form statuses in Project 1329.
- Establish regular project-level performance monitoring to support resource allocation and operational decision-making.

**Limitations**

Closure rates reflect report form status rather than overall construction completion. Project timelines, complexity, and reporting requirements should also be considered when evaluating project performance.

**Data Visualizations**

![Project Performance](project_performance.png)

![Project Closure Rate](project_closure_rate.png)

### 4.3 Outstanding Action Analysis

**Objective**

Analyze outstanding actions across eight construction projects to evaluate action completion performance, identify unresolved workloads, and support management decision-making.

**Methodology**

- Created an Excel Pivot Table to summarize total actions and open actions by project.
- Calculated completed actions, action completion rates, and open action rates.
- Used the IFERROR function to handle calculation errors.
- Used SORT and CHOOSE functions to dynamically organize outstanding actions in descending order.
- Created a horizontal Bar Chart to visualize outstanding actions by project.

**Analysis Results**

| Key Performance Indicator | Result |
|---|---:|
| Total Actions | 8,865 |
| Open Actions | 545 |
| Completed Actions | 8,320 |
| Action Completion Rate | 93.85% |
| Open Action Rate | 6.15% |

**Project-Level Analysis**

| Project ID | Open Actions | Completion Rate |
|---|---:|---:|
| 1338 | 181 | 71.67% |
| 1328 | 136 | 95.38% |
| 1335 | 114 | 87.94% |
| 1330 | 48 | 97.88% |
| 1329 | 30 | 92.89% |
| 1340 | 20 | 97.87% |
| 1345 | 8 | 97.76% |
| 1343 | 8 | 97.76% |
| **Total** | **545** | **93.85%** |

**Data Visualization**

![Outstanding Actions by Project](outstanding_actions.png)

**Key Findings**

- The overall action completion rate is 93.85%, with 545 actions remaining open.
- Project 1338 has the highest number of outstanding actions (181) and the lowest action completion rate (71.67%).
- Project 1330 has the highest action completion rate of 97.88%.
- Projects 1338, 1328, and 1335 collectively account for 431 outstanding actions, representing 79.08% of all open actions.
- Three of the eight projects have action completion rates below the overall completion rate.

**Business Recommendations**

- Prioritize Project 1338 due to its high outstanding workload and low action completion rate.
- Review resource allocation across Projects 1338, 1328, and 1335.
- Investigate potential causes of unresolved actions and identify opportunities for process improvement.
- Evaluate action management practices used by projects with higher completion rates.
- Establish regular monitoring of outstanding actions and action completion rates to support proactive project management.

**Limitations**

Completed actions are calculated by subtracting open actions from total actions, assuming all non-open actions are completed. Open actions do not necessarily represent overdue actions.

**Excel Skills Demonstrated**

Pivot Tables, SUM aggregation, IFERROR, SORT, CHOOSE, dynamic arrays, KPI calculations, percentage analysis, data visualization, and business reporting.

### 4.4 Overdue Form Analysis

**Objective**

Evaluate overdue report forms across construction projects to identify potential reporting delays and assess project reporting performance.

**Methodology**

- Validated the OverDue field for missing and invalid values.
- Identified that the OverDue column contained Boolean data (TRUE/FALSE).
- Created a numerical helper column named Overdue Flag using the IF function.
- Converted TRUE values to 1 and FALSE values to 0 to support Pivot Table aggregation.
- Created a Pivot Table to summarize total report forms and overdue forms by project.
- Calculated overdue form rates using the IFERROR function.

**Analysis Results**

| Key Performance Indicator | Result |
|---|---:|
| Total Report Forms | 10,254 |
| Total Projects | 8 |
| Open Report Forms | 2,717 |
| Recorded Overdue Forms | 0 |
| Recorded Overdue Rate | 0.00% |

**Key Findings**

- No report forms were recorded as overdue across the eight construction projects.
- The recorded overdue rate is 0.00%.
- Although no overdue forms were identified, 2,717 report forms remain open.
- The absence of recorded overdue forms does not necessarily indicate that all reporting deadlines have been met.

**Business Recommendations**

- Review the accuracy and reliability of the overdue tracking process.
- Incorporate report form due dates into future data collection.
- Establish automated notifications for approaching and missed deadlines.
- Regularly monitor open and overdue report forms to support proactive project management.

**Data Limitations**

The dataset does not contain a dedicated Due Date field, preventing independent verification of overdue report forms.

A separate chart was not created because all projects have identical overdue values. Instead, the overdue form count and rate will be displayed as KPIs in the final dashboard.

**Excel Skills Demonstrated**

Boolean data transformation, helper columns, IF, COUNTIF, COUNTBLANK, IFERROR, data validation, Pivot Tables, KPI calculations, and analytical decision-making.
## Dashboard

### 4.5 Report Type Analysis

**Objective**

Analyze construction report forms by type to identify reporting patterns, evaluate closure performance, and determine which report categories require additional management attention.

**Methodology**

- Created an Excel Pivot Table to categorize report forms by type and status.
- Calculated total, closed, open, and unknown report form counts.
- Calculated closure rates for each report type using the IFERROR function.
- Used SORT and CHOOSE functions to create dynamically sorted summary tables.
- Created horizontal bar charts to visualize reporting volume and closure performance.

**Analysis Results**

| Key Performance Indicator | Result |
|---|---:|
| Total Report Types | 13 |
| Total Report Forms | 10,254 |
| Closed Report Forms | 7,535 |
| Open Report Forms | 2,717 |
| Unknown Status | 2 |
| Overall Closure Rate | 73.48% |

**Report Form Volume by Type**

![Report Form Volume by Type](report_type_volume.png)

**Report Form Closure Rate by Type**

![Report Form Closure Rate by Type](report_type_closure_rate.png)

**Key Findings**

- Site Management has the highest reporting volume, with 2,984 forms, representing 29.10% of all report forms.
- Site Management also has the highest closure rate of 91.25%.
- Quality 02 Architectural has the largest outstanding reporting workload, with 959 open forms and a closure rate of 32.32%.
- Quality 00 General has 589 open forms and a closure rate of 49.44%.
- Quality 02 Architectural and Quality 00 General collectively account for 56.97% of all open report forms.
- Permits and 00 Project Management have closure rates of 0%; however, their combined reporting volume is only six forms.

**Business Recommendations**

- Prioritize the review and resolution of outstanding Architectural and General Quality report forms.
- Investigate potential workflow bottlenecks contributing to low closure rates.
- Evaluate reporting practices within high-performing categories, particularly Site Management.
- Allocate resources based on both outstanding report volume and closure performance.
- Establish regular monitoring of report type performance to support continuous improvement.

**Data Limitations**

Closure rates represent report form status rather than actual construction completion. Report types with small record counts may produce extreme closure percentages that are not representative of overall performance.

**Excel Skills Demonstrated**

Pivot Tables, COUNT aggregation, IFERROR, SORT, CHOOSE, dynamic arrays, percentage calculations, comparative analysis, bar charts, data visualization, and business reporting.

### 4.6 Monthly Reporting Trends

**Objective**

Analyze monthly construction reporting activity to identify historical trends, fluctuations in reporting volume, and variations in report form closure performance.

**Methodology**

- Created an Excel Pivot Table using the Created date field.
- Grouped report forms by year and month.
- Calculated monthly reporting volume and report status distribution.
- Calculated monthly closure rates using the IFERROR function.
- Calculated Month-over-Month (MoM) growth rates to measure changes in reporting volume.
- Used DATEVALUE and text concatenation to combine month and year into valid Excel dates.
- Created time-series line charts to visualize monthly reporting trends.

**Analysis Results**

| Key Performance Indicator | Result |
|---|---|
| Reporting Period | February 2019 – September 2020 |
| Total Reporting Months | 20 |
| Total Report Forms | 10,254 |
| Peak Reporting Month | August 2020 |
| Peak Monthly Reporting Volume | 1,486 |
| Highest Monthly Open Form Count | 507 |
| Overall Closure Rate | 73.48% |
| Largest MoM Growth | 525.00% – April 2019 |
| Largest MoM Decline | -51.49% – April 2020 |

**Monthly Reporting Volume**

![Monthly Reporting Volume](monthly_reporting_volume.png)

**Monthly Reporting Volume by Status**

![Monthly Reporting Volume by Status](monthly_reporting_status.png)

**Key Findings**

- Reporting activity generally increased throughout 2019 and into 2020.
- August 2020 recorded the highest monthly reporting volume, with 1,486 report forms.
- June, July, and August 2020 were the three busiest reporting months.
- August 2020 also recorded the highest outstanding reporting workload, with 507 open forms.
- September 2020 had the lowest closure rate of 45.28%.
- April 2020 experienced a significant reporting volume decline of 51.49% compared with the previous month.
- The largest percentage increase occurred in April 2019 at 525%, influenced by the relatively small reporting volume in March 2019.

**Business Recommendations**

- Use historical reporting trends to anticipate periods of increased reporting activity.
- Allocate appropriate resources during periods of high reporting volume.
- Prioritize unresolved report forms from high-volume reporting months.
- Investigate significant fluctuations in reporting activity to identify potential operational challenges.
- Establish monthly reporting dashboards to support proactive project management.

**Data Limitations**

- Monthly closure rates represent the recorded status of forms grouped by their creation month, rather than the number of forms actually closed during each month.
- More recently created forms may have had less time to reach closure.
- Large percentage changes may be influenced by small reporting volumes in preceding months.
- The completeness of the final reporting month cannot be independently confirmed.
- Changes in reporting volume do not necessarily indicate changes in construction productivity.

**Excel Skills Demonstrated**

Pivot Tables, date grouping, DATEVALUE, text concatenation, IFERROR, Month-over-Month growth calculations, time-series analysis, line charts, trend identification, and business reporting.

## Phase 5: Share – Dashboard Development and Visualization

**Status:** Completed

An interactive Construction Project Management Dashboard
was developed using Microsoft Excel to communicate analytical
findings and support data-driven decision-making.

### 5.1 Dashboard Planning

- Identified key performance indicators and visualization requirements.
- Planned the dashboard layout for project performance monitoring.
- Selected appropriate charts to communicate analytical findings.

### 5.2 Dashboard Worksheet Setup

- Created a dedicated Dashboard worksheet.
- Organized KPI cards, charts, slicers, and timeline controls.
- Established a consistent dashboard layout.

### 5.3 KPI Card Development

Created nine KPI cards to summarize overall project performance.

| KPI | Result |
|---|---:|
| Total Report Forms | 10,254 |
| Total Projects | 8 |
| Form Closure Rate | 73.48% |
| Open Forms | 2,717 |
| Closed Forms | 7,535 |
| Overdue Forms (recorded flag) | 0 |
| Total Actions | 8,865 |
| Open Actions | 545 |
| Action Completion Rate | 93.85% |

### 5.4 Dashboard Chart Development

Created six charts to visualize construction project performance:

- Report Form Status Distribution
- Project Closure Rate
- Outstanding Actions by Project
- Report Form Volume by Type
- Monthly Report Form Volume
- Monthly Report Form Status Trends

### 5.5 Dynamic KPI Development

- Created a Dashboard_KPIs worksheet.
- Developed supporting PivotTables for KPI calculations.
- Used GETPIVOTDATA and IFERROR functions.
- Connected KPI cards to dynamic PivotTable results.
- Calculated closure and action completion percentages.

### 5.6 Interactive Slicers

- Added a Project slicer.
- Added a Report Type slicer.
- Established report connections with supporting PivotTables.
- Enabled interactive filtering of dashboard information.

### 5.7 Date Timeline

- Created a timeline using the Created date field.
- Enabled date-based filtering.
- Connected the timeline to supporting PivotTables.

### 5.8 Interactive Dashboard Charts

Created a Dashboard_Charts worksheet containing supporting
PivotTables for interactive visualizations.

#### 5.8.1 Report Form Status Distribution

Visualized the distribution of Open, Closed, and Unknown
report forms using a pie chart.

#### 5.8.2 Project Closure Rate

Compared report form closure percentages across construction
projects using a bar chart.

#### 5.8.3 Outstanding Actions by Project

Visualized outstanding actions to identify projects requiring
additional follow-up and management attention.

#### 5.8.4 Report Form Volume by Type

Compared report volumes across different construction-related
report categories.

#### 5.8.5 Monthly Report Form Volume

Analyzed monthly reporting activity and identified changes
in reporting volume over time.

#### 5.8.6 Monthly Report Form Status

Visualized monthly Open and Closed report form trends.
Unknown statuses were excluded from this two-status chart.

### 5.9 Dashboard Formatting

- Applied consistent colors and chart formatting.
- Organized and aligned KPI cards and visualizations.
- Added descriptive chart titles and data labels.
- Removed unnecessary gridlines.
- Improved dashboard readability and presentation.

### 5.10 Dashboard Testing and Validation

The dashboard was tested to evaluate data accuracy,
interactive functionality, and usability.

| Validation Activity | Status |
|---|---|
| Unfiltered KPI Validation | Completed |
| Project Slicer Testing | Completed |
| Report Type Slicer Testing | Completed |
| Date Timeline Testing | Completed |
| Combined Filter Testing | Completed |
| Final Dashboard Verification | Completed |

### 5.11 Final Interactive Dashboard

![Construction Project Management Dashboard](Dashboard_Preview.png)

### Excel Tools and Techniques Used

- PivotTables
- PivotCharts
- Excel Data Model
- Slicers
- Date Timeline
- GETPIVOTDATA
- IFERROR
- SORT
- CHOOSE
- Conditional Formatting
- Dynamic KPI Calculations
- Dashboard Visualization

### Dashboard Limitations

- Two report forms contain an Unknown status.
- No records are flagged as overdue in the dataset.
  This does not confirm that all activities were
  completed on time.

### Phase 5 Outcome

The completed interactive dashboard provides a centralized
view of construction project performance, reporting trends,
closure rates, and outstanding actions.

Users can dynamically explore data across projects,
report categories, and date ranges to support operational
monitoring and data-driven decisions.

## Phase 6: Act – Business Insights and Recommendations

**Status:** Completed

### 6.1 Key Findings

- Analyzed 10,254 report forms across 8 construction projects.
- Achieved an overall recorded form closure rate of 73.48%
  and an action completion rate of 93.85%.
- Identified 2,717 open forms and 545 outstanding actions.
- Project 1340 had the highest closure rate at 93.95%,
  while Project 1335 had the lowest at 55.85%.
- Projects 1338, 1328, and 1335 accounted for 79.08%
  of all outstanding actions.
- Architectural and general quality reports showed
  relatively low closure rates.
- August 2020 recorded the highest monthly reporting
  volume, with 1,486 forms.

### 6.2 Business Recommendations

- Prioritize projects with high outstanding action counts.
- Investigate low closure rates in quality-related reports.
- Establish regular project performance reviews.
- Assign action owners and target completion dates.
- Use reporting trends to support resource planning.
- Maintain accurate data and regularly refresh the dashboard.

### 6.3 Data Limitations

- Two report forms contain an Unknown status.
- No overdue records were flagged, but this does not
  confirm timely completion.
- Additional data is needed to determine the root causes
  of outstanding actions and low closure rates.

### 6.4 Future Enhancements

- Automate data cleaning using Power Query.
- Perform advanced analysis using SQL.
- Develop an interactive Power BI dashboard.
- Incorporate aging analysis and overdue tracking.

### 6.5 Project Conclusion

Successfully completed an end-to-end construction data
analysis project using Microsoft Excel, transforming raw
data into an interactive dashboard and actionable business
insights.

This project demonstrates skills in data cleaning,
exploratory data analysis, Excel formulas, PivotTables,
data visualization, dashboard development, and business
recommendations.
