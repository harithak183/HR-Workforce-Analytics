# HR-Workforce-Analytics
## 1. Dataset Selection

### Project Domain
HR Workforce Analytics

### Dataset Description
The project uses an HR Employee Dataset containing employee-related information for workforce analysis. It supports the exploration of employee demographics, departmental distribution, compensation, performance and attrition trends, depending on the available fields.

### Dataset Source
- **GitHub Repository:** [HR Employee Analytics](https://github.com/VijayKumaro7/HR-Employee-Analytics)
- **Dataset:** [HR_Employee_Dataset.xlsx](https://raw.githubusercontent.com/VijayKumaro7/HR-Employee-Analytics/refs/heads/main/HR_Employee_Dataset.xlsx)
- **Format:** Excel (.xlsx)
- **Dataset Type:** Synthetic HR data

### Reason for Selection
The dataset was selected because of its relevance to workforce analytics and its suitability for practising data preprocessing, cleaning, transformation and visualization. The repository documentation reports duplicate records and missing values, providing opportunities to practise data-quality assessment and handling.

### Project Tools
- Microsoft Excel – Data cleaning and preprocessing
- Power BI – Data modelling, DAX calculations and interactive dashboard development

**Prerequisites:**
- Basic understanding of Microsoft Excel.
- Basic familiarity with Power BI is helpful.
- Microsoft Power BI Desktop to open and interact with the .pbix file, if included in the repository.

### Project Learning Objectives

This project is designed to demonstrate the practical application of Microsoft Excel and Power BI in HR analytics. Through this project, beginners and students can learn:

- How to select and understand a dataset for business analysis.
- How to clean and preprocess raw data using Microsoft Excel.
- How to handle duplicate records, missing values and inconsistent data.
- How to create calculated and derived columns for analysis.
- How to prepare and transform data for Power BI reporting.
- How to create DAX measures to calculate key HR metrics.
- How to design interactive dashboards using appropriate visualizations and slicers.
- How to analyze workforce distribution, compensation and employee attrition.
- How to interpret analytical findings and communicate meaningful business insights.

  ## 2. Data Preprocessing Using Microsoft Excel

Data preprocessing is performed on the raw HR dataset to improve data quality, maintain consistency and prepare the data for further analysis in Power BI.

The following activities are carried out using Microsoft Excel.

### 2.1 Duplicate Removal
- Open the raw dataset in Microsoft Excel.
- Select the entire dataset, including the column headers.
- Navigate to the **Data** tab and select **Remove Duplicates** from the Data Tools group.
- Select the columns to be considered when identifying duplicate records.
- Ensure that **My data has headers** is selected.
- Click **OK** to remove duplicate records.
- Review the confirmation message to identify how many duplicate values were removed and how many unique records remain.

### 2.2 Missing Value Handling
- Used **Home → Find & Select → Go To Special → Blanks** and column filters to identify missing values.
- Examined missing values in the **Marital Status** column.
- Identified 457 blank values in the column.
- Calculated the frequency of each non-blank category using COUNTIF():
Single: 20,915
- Married: 24,750
Divorced: 3,878
- Identified Married as the mode because it had the highest frequency.
- Replaced the 457 blank cells in the Marital Status column with Married using the Excel formula =IF(E2="","Married",E2).
- Copied the formula results and used Paste Special → Values to update the cleaned data.
- Rechecked the column using COUNTA() to confirm that all 50,000 records contained values.

### 2.3 Data Standardization
Inspected columns for inconsistent text entries, date formats, and numerical formats.

Standardized the First Name and Last Name columns using Excel's PROPER() and TRIM() functions to ensure consistent capitalization and remove unnecessary leading or trailing spaces.

Applied the following formulas separately:

First Name (Column B):

=PROPER(TRIM(B2))

Last Name (Column C):

=PROPER(TRIM(C2))

Filled both formulas down to apply the standardization across all employee records.

Copied the cleaned results and used Paste Special → Values to replace the original values.

Used Home → Find & Replace to correct other inconsistent text entries, wherever required.

### - **Department Name Standardization using Find & Replace:**
  1. Select the Department column.
  2. Navigate to **Home → Find & Select → Replace** or press `Ctrl + H`.
  3. Enter `HR` in the **Find what** field.
  4. Enter `Human Resources` in the **Replace with** field.
  5. Open **Options** and enable **Match entire cell contents**.
  6. Click **Replace All** to update the matching entries.
  7. Repeat the process to replace `DataScience` with `Data Science`.
  8. Verify the updated Department column to ensure consistent naming.

  ### 2.4. Merging First Name and Last Name

1. Insert a new column next to the **Last Name** column.
2. Name the new column **Full Name**.
3. Select the first data cell under the Full Name column.
4. Enter the `CONCATENATE()` function to combine First Name and Last Name with a space between them.
5. Press **Enter** to generate the full name.
6. Use the fill handle (double-click the small square at the bottom-right corner of the cell) to apply the formula to all remaining rows.
7. Verify the generated full names to ensure that First Name and Last Name are combined correctly.

**Formula:**
```excel
=CONCATENATE(B2," ",C2)
```

###  2.5 Creating Calculated Fields

**a. Age Group Classification**

1. Insert a new column named **Age Group** next to the Age column.
2. Select the first data cell under Age Group.
3. Enter the nested `IF()` formula to classify employees into age groups.
4. Press **Enter** and apply the formula to all remaining records using the fill handle.
5. Verify the age group classifications against the original Age column.

**Formula:**

```excel
=IF(F2<25,"Under 25",IF(F2<35,"25-34",IF(F2<45,"35-44",IF(F2<55,"45-54","55+"))))
```

**b. Identifying Invalid Age Values Using Conditional Formatting**

1. Select the original numeric Age column (`F2:F50002`).
2. Navigate to **Home → Conditional Formatting → Highlight Cells Rules → Less Than**.
3. Enter `18` and select **Red Fill** to highlight ages below 18.
4. Create another Conditional Formatting rule using **Greater Than**.
5. Enter `70` and select **Green Fill** to highlight ages above 70.
6. Open **Conditional Formatting → Manage Rules** and verify that both rules apply to the original Age column.
7. Review the highlighted records to identify potentially invalid age values.

**Note:** Conditional Formatting is used to visually flag ages below 18 and above 70 for review. It does not automatically correct or remove invalid records.

**c. Satisfaction Level Classification**

1. Insert a new column next to the existing **Satisfaction Score** column.
2. Name the new column **Satisfaction**.
3. Select the first data cell under the Satisfaction column.
4. Enter the nested `IF()` formula to classify employee satisfaction scores into different levels.
5. Press **Enter** to generate the satisfaction category.
6. Use the fill handle to apply the formula to all remaining records.
7. Verify the generated satisfaction categories against the original Satisfaction Score column.

**Formula:**

```excel
=IF(AY2>4.5,"Very High",IF(AY2>3.5,"High",IF(AY2>2.5,"Moderate","Low")))
```

**Satisfaction Classification:**

| Satisfaction Score | Satisfaction Level |
|---|---|
| Above 4.5 | Very High |
| Above 3.5 to 4.5 | High |
| Above 2.5 to 3.5 | Moderate |
| 2.5 or below | Low |

### 2.6 Basic Salary Data Cleaning

- Retained the original `Basic Salary` column to preserve the source data.
- Identified 80 records containing non-positive salary values: 44 negative values (-1000) and 36 zero values.
- Analysed the invalid records by Employment Status: 67 Active employees and 13 Exited employees.
- Created a separate `Cleaned Basic Salary` column for data correction.
- Used Department and Job Level median salary values as the imputation approach for invalid records.
- Standardized salary values into a numeric format while retaining comma separators through number formatting.
- Preserved the original salary column for comparison and validation.
- Used `Cleaned Basic Salary` for salary analysis and Power BI visualizations.

**Final Validation Results:**

The cleaned salary column was validated using Excel formulas:

| Validation | Result |
|---|---:|
| Total numeric salary records | 50,000 |
| Blank values | 0 |
| Zero or negative values | 0 |
| Formula errors | 0 |

The validation confirmed that all 50,000 salary records in the `Cleaned Basic Salary` column were numeric and contained no blank, zero, negative, or formula-error values.

### 2.7 Data Filtering and Sorting
- Select the dataset and navigate to **Data → Filter** to enable column filters.
- Use the filter dropdowns to display records based on specific conditions.
- Apply sorting options such as **Sort A to Z**, **Sort Z to A**, **Smallest to Largest** or **Oldest to Newest**, depending on the column type.
- Use filters and sorting to explore employee information and identify relevant patterns.

## End-to-End Project Workflow

The project follows a structured data analytics process, from raw dataset preparation to business insight generation.

1. **Dataset Selection:** Selected an HR Employee Dataset containing employee demographics, employment details, compensation, and attrition-related information.
2. **Data Cleaning:** Identified and handled duplicate records, missing values, inconsistent data formats, and invalid salary values using Microsoft Excel.
3. **Data Transformation:** Standardized data, validated records, and created derived columns to support HR analysis.
4. **Data Preparation:** Imported the cleaned dataset into Power BI and prepared it for reporting and analysis.
5. **DAX Development:** Created DAX measures to calculate workforce metrics, compensation indicators, and employee attrition.
6. **Dashboard Development:** Developed interactive Power BI report pages using appropriate visualizations, slicers, and analytical features.
7. **Business Analysis:** Analyzed workforce trends, compensation patterns, and attrition indicators to identify meaningful business insights.

## Power BI Dashboard – HR Analytics

### 4.1. Project Overview

The HR Analytics Power BI dashboard provides an interactive analysis of workforce data to understand employee distribution, departmental performance, compensation patterns, workforce diversity, and employee attrition.

The dashboard transforms raw employee data into meaningful insights to support HR teams and business stakeholders in understanding workforce trends and identifying areas requiring further investigation.

### 4.2. Dashboard Pages and Analysis

#### Page 1: Workforce Overview

Provides a high-level summary of the organization's workforce.

**Key Performance Indicators (KPIs):**
- Total Employees
- Active Employees
- Employees Exited
- Average Basic Salary

**Visualizations:**
- Employee Distribution by Department – Clustered Bar Chart.
- Gender Distribution – Donut Chart.
- Hiring and Exit Trends – Line Chart.
- Employee Distribution by Age Group – Column Chart.

**Business Purpose:** Provides an overview of workforce strength, employee composition, and hiring and exit patterns.

#### Page 2: Department Analysis

Evaluates employee distribution, attrition, and compensation across departments.

**Key Performance Indicators:**
- Highest Attrition Department
- Lowest Attrition Department
- Average Department Attrition Rate
- Highest Average Compensation Department

**Visualizations:**
- Attrition Rate by Department – Clustered Bar Chart.
- Active vs. Exited Employees by Department – Clustered Column Chart.
- Employee Distribution by Job Level – Treemap.
- Department Attrition – Decomposition Tree.

**Business Purpose:** Helps identify departments requiring further investigation into employee turnover, workforce distribution, and compensation.

#### Page 3: Salary & Compensation Analysis

Examines compensation patterns across salary bands, experience groups, education levels, and job levels.

**Key Performance Indicators:**
- Highest Compensation
- Average Compensation
- Median Compensation

**Visualizations:**
- Employee Distribution by Salary Band – Donut Chart.
- Average Compensation by Experience – Line Chart.
- Average Compensation by Education – Clustered Bar Chart.
- Employee Count by Salary Band and Experience Group – Matrix.
- Average Compensation by Job Level – Clustered Column Chart.

**Business Purpose:** Supports compensation analysis by identifying salary distribution patterns and differences across employee categories.

#### Page 4: Diversity & Workforce Distribution

Explores workforce diversity and employee distribution across gender, education, departments, and geographical locations.

**Visualizations:**
- Employee Distribution by Office Location – Map.
- Employee Distribution by Country – Filled Map.
- Employee Distribution by Gender – Donut Chart.
- Employee Distribution by Education – Clustered Bar Chart.
- Employee Distribution by Department – Treemap.
- Gender Diversity by Department – 100% Stacked Column Chart.

**Business Purpose:** Helps understand workforce composition, geographical distribution, and gender representation across the organization.

#### Page 5: Attrition Analysis

Focuses on employee exits and identifies patterns across demographic, compensation, and organizational dimensions.

**Visualizations:**
- Attrition by Age Group – Line and Clustered Column Chart.
- Attrition Rate by Salary Band – Clustered Column Chart.
- Attrition Rate by Gender – 100% Stacked Bar Chart.
- Employee Exit Reasons – Clustered Bar Chart.
- Attrition Rate by Department – Line Chart.
- Monthly Employee Exit Trend – Area Chart.

**Business Purpose:** Helps HR stakeholders understand employee turnover patterns, identify areas requiring attention, and examine reported reasons for employee exits.

#### Page 6: Attrition Drivers & Key Insights

Provides deeper analytical exploration of employee attrition using Power BI's advanced analytical visuals.

**Advanced Analytics Visualizations:**

Key Influencers: Identifies workforce attributes associated with employees exiting the organization. The analysis considers department, age group, gender, salary band, experience group, education, job level, and office location. The visual is configured to analyse Employment Status = Exited.

Top Segments: Identifies employee segments with different proportions of exited employees, supporting further exploration of workforce groups with higher attrition rates.

Decomposition Tree: Enables interactive drill-down analysis of department attrition across different workforce dimensions to explore variations and identify areas for further investigation.
**Business Purpose:** Supports deeper investigation of employee attrition patterns and helps HR stakeholders identify potential areas for retention-focused analysis.

### 4.3. Data Visualization Using Power BI

Developed an interactive, multi-page HR Analytics report using Microsoft Power BI to present workforce data through meaningful visualizations and analytical insights.

The dashboard development focused on the following requirements:

**A. Multiple Visualizations to Communicate Insights Clearly**

- Created multiple visualizations across six report pages to analyze different aspects of workforce data.
- Used KPI cards to highlight important workforce metrics.
- Presented employee distribution, compensation, hiring trends, and attrition patterns through appropriate visual formats.

**B. Appropriate Selection of Charts**

Selected visualization types based on the analytical purpose of each metric:

- Bar and Column Charts – Compare employee counts, attrition rates, and compensation across categories.
- 100% Stacked Bar Charts – Compare the proportion of Active and Exited employees across categories, such as Gender.
- Line Charts – Examine hiring, exit, and compensation patterns across ordered categories or time periods.
- Donut Charts – Display proportional workforce and employee exit distributions.
- Area Charts – Illustrate monthly employee exit patterns.
- Maps – Visualize employee distribution across office locations and countries.
- Treemap – Represent employee distribution across departments and job levels.
- Matrix – Compare employee counts across salary bands and experience groups.
- KPI Cards – Highlight key workforce performance indicators.
- Key Influencers and Decomposition Tree – Support advanced exploratory analysis.

**C. Clear and Interactive Dashboard Layout**

- Designed a structured, multi-page dashboard with dedicated pages for different HR analytical areas.
- Implemented interactive slicers and filters to explore data by department, office location, gender, country, and exit date, as applicable.
- Enabled cross-filtering between compatible visualizations.
- Used drill-down and decomposition capabilities to explore data at different levels of detail.
- Added tooltips to display supporting metrics and additional information.
- Maintained a consistent layout and colour theme across report pages.

**D. Proper Titles, Labels, and Legends**

- Added descriptive titles to communicate the purpose of each visualization.
- Configured axis titles, data labels, and legends to improve readability.
- Applied consistent number and percentage formatting to KPIs and analytical measures.
- Used a consistent colour palette to distinguish categories and improve visual interpretation.
- Arranged report elements to maintain clarity and avoid unnecessary visual clutter.

### 4.4 Key DAX Measures

Created DAX measures to calculate workforce KPIs and support dashboard visualizations.

| Measure | Purpose |
|---|---|
| Total Employees | Calculates the total employee count. |
| Active Employees | Calculates the number of active employees. |
| Exited Employees | Calculates the number of employees who exited. |
| Attrition Rate | Calculates the percentage of employees who exited. |
| Average Compensation | Calculates average employee compensation. |
| Average Basic Salary | Calculates the average basic salary of employees using the cleaned basic salary column. |
| Highest Compensation | Identifies the highest total compensation among employees. | 
| Median Compensation| | Calculates the middle value of total compensation when employee compensation values are arranged in ascending order. |
| Department Attrition Rate |	Calculates the attrition rate for each department. |
| Average Department Attrition Rate |	Calculates the average attrition rate across departments. |
| Highest Attrition Department | Identifies the department with the highest attrition rate. |
| Lowest Attrition Department | Identifies the department with the lowest attrition rate. |
| Highest Average Compensation | Identifies the highest average compensation across departments. |
| Highest Compensation Department | Identifies the department with the highest average compensation. |

**Example DAX calculations:**

```dax
Total Employees =
COUNTROWS('Data Cleaning')

Active Employees =
CALCULATE(
    COUNTROWS('Data Cleaning'),
    'Data Cleaning'[Employment Status] = "Active"
)

Exited Employees =
CALCULATE(
    COUNTROWS('Data Cleaning'),
    'Data Cleaning'[Employment Status] = "Exited"
)

Attrition Rate =
DIVIDE(
    [Employees Exited],
    [Total Employees],
    0
)

Average Compensation =
AVERAGE('Data Cleaning'[Total Compensation])

Average Basic Salary =
AVERAGE('Data Cleaning'[Cleaned Basic Salary])

Highest Compensation =
MAX('Data Cleaning'[Total Compensation])

Median Compensation =
MEDIAN('Data Cleaning'[Total Compensation])

Department Attrition Rate = DIVIDE([Exited Employees],[Total Employees],0)

Average Department Attrition Rate = AVERAGEX(VALUES('Data Cleaning'[Department]),[Department Attrition Rate])

Highest Attrition Department = VAR DeptTable =TOPN(1,VALUES('Data Cleaning'[Department]),[Department Attrition Rate],DESC)
RETURN
CONCATENATEX(DeptTable,'Data Cleaning'[Department],",")

Lowest Attrition Department = VAR DeptTable =FILTER(VALUES('Data Cleaning'[Department]),NOT ISBLANK('Data Cleaning'[Department])
&& 'Data Cleaning'[Department] <> "")
VAR LowestDept =TOPN(1,DeptTable,[Department Attrition Rate],ASC)
RETURN CONCATENATEX(LowestDept,'Data Cleaning'[Department],", ")

Highest Average Compensation = MAXX(VALUES('Data Cleaning'[Department]),[Average Compensation])

Highest Compensation Department = VAR DeptTable =TOPN( 1,VALUES('Data Cleaning'[Department]),[Average Compensation],DESC)
RETURN
CONCATENATEX(DeptTable,'Data Cleaning'[Department],", ")
```

### 4.5. Key Business Findings

The analysis provides insights into the following areas:

- Total workforce consists of 50,000 employee records.
- 40,638 employees are active, while 9,362 employees have exited.
- Overall attrition rate is approximately 18.7%.
- Customer Support has the highest department-level attrition rate at approximately 20.8%.
- Product has the lowest department-level attrition rate at approximately 17.2%.
- Salary band analysis highlights differences in attrition rates across compensation categories.
- Exit reason analysis identifies frequently reported reasons for employee departures.
- Workforce distribution analysis highlights differences across departments, education levels, genders, and geographical locations.

*Note: These findings describe patterns in the dataset. Key Influencers and Decomposition Tree support exploratory analysis and do not establish causal relationships.*

### 4.6 Advanced Attrition Insights

#### 4.6.1 Key Influencers – Employee Attrition Analysis

The Key Influencers visual was used to identify employee attributes associated with an Exited employment status.

The analysis highlighted the following factors:

Salary Band 1 (<50K): Employees in this salary band were associated with a 2.19x higher likelihood of having an Exited employment status compared with the visual's baseline.

Salary Band 2 (50–80K): Employees in this salary band were associated with a 1.40x higher likelihood of having an Exited employment status.

Customer Support: Employees in this department were associated with a 1.13x higher likelihood of having an Exited employment status.

Operations: Employees in this department were associated with a 1.11x higher likelihood of having an Exited employment status.

Office Location – Mumbai: Employees at this location were associated with a 1.07x higher likelihood of having an Exited employment status.

Education – Master's: Employees with a Master's qualification were associated with a 1.07x higher likelihood of having an Exited employment status.

Gender – Male: Male employees were associated with a 1.05x higher likelihood of having an Exited employment status.

Key Observation: Salary Band 1 emerged as the strongest influencer, followed by Salary Band 2. Salary bands showed stronger associations with employee exits than the other displayed attributes.

Note: These findings represent statistical associations identified by Power BI's Key Influencers visual. They do not establish causal relationships or prove that these factors directly cause employee attrition.

#### 4.6.2 Top Segments – Employee Attrition Analysis

The Top Segments analysis identified two employee segments based on their likelihood of having an Exited employment status.

Segment

Attrition Rate

Population Count

Segment 1

25.7%

2,837

Segment 2

18.7%

3,495

Key Observations:

Segment 1: Recorded an attrition rate of 25.7%, which is 7.0 percentage points higher than the overall workforce attrition rate of 18.7%.

Segment 2: Recorded an attrition rate of 18.7%, approximately matching the overall workforce average.

Segment 1 represents a workforce segment with a higher attrition rate and may require further investigation to understand the employee characteristics associated with this pattern.

Note: Key Influencers and Top Segments identify statistical associations and exploratory patterns, not proven causes of employee attrition. The characteristics defining each segment should be examined further before drawing conclusions.

## 5. How to Explore This Project

To get the most out of this project, readers can explore the repository resources in the following order:

1. **Project Documentation:** Start with the overview to understand the project objectives, dataset and analytical scope.
2. **Excel Workbook:** Review the raw and cleaned data to compare the changes made during preprocessing.
3. **Power BI Dashboard:** Explore the report pages to understand the visual presentation of HR metrics.
4. **DAX Measures:** Refer to the documented formulas to understand the calculations used in the dashboard.
5. **Dashboard Screenshots:** View the report previews to get an overview of the final dashboard without opening Power BI Desktop.

### 6. Tools and Technologies

- **Microsoft Power BI Desktop:** Dashboard development, data visualization, and analytical reporting.
- **Power Query:** Data transformation and preparation.
- **DAX:** KPI calculations and analytical measures.
- **Microsoft Excel:** Initial data cleaning and preprocessing.
- **Data Modeling:** Organizing and preparing employee data for reporting and analysis.

### 7. Project Outcome

Developed a multi-page interactive HR Analytics dashboard that transforms employee data into meaningful business insights. The project demonstrates practical skills in data preparation, data modeling, DAX calculations, KPI development, appropriate chart selection, interactive report design, and exploratory data analysis using Microsoft Power BI.


## 8. Project Limitations

- The analysis is based on the selected synthetic HR dataset and its available fields.
- The findings represent patterns within the dataset and may not reflect actual workforce conditions in an organization.
- Key Influencers and Decomposition Tree visuals help identify associations and patterns but do not establish cause-and-effect relationships.
- The accuracy of the analysis depends on the quality and completeness of the source data.
  
## 9. Conclusion

This HR Analytics project provided an opportunity to transform raw employee data into meaningful business insights using Microsoft Excel and Power BI.

Through data cleaning, preprocessing, data modeling, DAX calculations, and interactive dashboard development, the project explored key aspects of workforce analytics, including employee distribution, departmental performance, compensation, diversity, hiring trends, and attrition.

The six-page Power BI report enables users to interactively explore workforce metrics, identify attrition patterns, compare employee demographics, and investigate factors associated with employee exits using advanced analytical features such as Key Influencers and Decomposition Tree.

Overall, this project strengthened practical skills in data analysis, data visualization, analytical thinking, and business reporting. It also demonstrated how data-driven insights can support HR teams in understanding workforce trends and making informed decisions.

## 10. Dashboard Preview
The following screenshots showcase the interactive HR Analytics Power BI dashboard and its six analytical pages.

1. Workforce Overview
<img width="433" height="242" alt="image" src="https://github.com/user-attachments/assets/57cd300f-130e-4f28-bdeb-e04212845454" />

2. Department Analysis
<img width="432" height="240" alt="department" src="https://github.com/user-attachments/assets/24426698-039b-4c3a-849a-1f01d806240e" />

3. Salary and Compensation Analysis
<img width="431" height="244" alt="salary" src="https://github.com/user-attachments/assets/2336623d-cd0e-4345-8a8c-5203affa98e2" />

4. Diversity & Workforce Distribution
<img width="438" height="245" alt="diversity workforce" src="https://github.com/user-attachments/assets/e3f6c8ab-57bd-4621-8410-8bed123622d8" />

5. Attrition Analysis
<img width="439" height="242" alt="Screenshot 2026-12-16 031409" src="https://github.com/user-attachments/assets/8930e2f6-4f0d-4a8d-ba07-6acc33568df0" />


6. Attrition Drivers & Key Insights
<img width="433" height="247" alt="key insights" src="https://github.com/user-attachments/assets/5a798936-1d98-41ca-931d-80b1e495717a" />


