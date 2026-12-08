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
### 2.5 Data Filtering and Sorting
- Select the dataset and navigate to **Data → Filter** to enable column filters.
- Use the filter dropdowns to display records based on specific conditions.
- Apply sorting options such as **Sort A to Z**, **Sort Z to A**, **Smallest to Largest** or **Oldest to Newest**, depending on the column type.
- Use filters and sorting to explore employee information and identify relevant patterns.


## Dashboard Visuals


 
