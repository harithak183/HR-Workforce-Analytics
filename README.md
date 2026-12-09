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
- Calculated the frequency of each category using `COUNTIF()`:
  - Single: 20,929
  - Married: 24,789
  - Divorced: 3,882
- Identified **Married** as the mode because it had the highest frequency.
- Replaced the blank cells in the Marital Status column with **Married** using the Excel formula `=IF(E2="","Married",E2)`.
- Copied the formula results and used **Paste Special → Values** to update the cleaned data.
- Rechecked the column to verify that the missing values were handled appropriately.

### 2.3 Data Standardization
Inspected columns for inconsistent text entries, date formats, and numerical formats.
Standardized First Name and Last Name columns using the Excel PROPER() and TRIM() functions to ensure consistent capitalization and remove unnecessary leading or trailing spaces.
Applied the following formula to the First Name and Last Name columns:
=PROPER(TRIM(B2))
Filled the formula down to apply the standardization across all employee records.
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

### Creating Calculated Fields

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

### **Basic Salary Data Cleaning**

**Issue Identified:**\
During data validation, the Basic Salary column was found to contain non-positive values, including `-1000` and `0`. These values were flagged for further review because they may represent invalid or missing salary entries.

**Validation Performed:**

- Used `COUNTIF` to identify and count non-positive salary values.
- Identified **80 records** containing non-positive values:
  - `-1000`: 44 records
  - `0`: 36 records
- Used `COUNTIFS` to analyse these records by Employment Status:
  - Active employees: 67 records
  - Exited employees: 13 records
- Applied conditional formatting to highlight negative values in red and zero values in yellow.

**Data Cleaning Approach:**

- Retained the original Basic Salary column for reference.
- Flagged non-positive values for review rather than replacing them immediately.
- Planned to create a separate cleaned salary column if imputation is required.
- Considered using the median salary grouped by Department and Job Level, subject to validation of the affected records.

**Note:** Non-positive values were flagged during validation. They should not be treated as missing values or replaced without confirming their meaning.

### 2.5 Data Filtering and Sorting
- Select the dataset and navigate to **Data → Filter** to enable column filters.
- Use the filter dropdowns to display records based on specific conditions.
- Apply sorting options such as **Sort A to Z**, **Sort Z to A**, **Smallest to Largest** or **Oldest to Newest**, depending on the column type.
- Use filters and sorting to explore employee information and identify relevant patterns.


## Dashboard Visuals


 
