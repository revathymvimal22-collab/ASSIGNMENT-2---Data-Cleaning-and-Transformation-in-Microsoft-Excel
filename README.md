# ASSIGNMENT-2-Data Cleaning and Transformation in Microsoft Excel
Assignment 2 - Data Cleaning and Transformation in Microsoft Excel. Cleaned missing values, corrected inconsistent values, removed duplicates, split and merged columns, applied number formatting and conditional formatting.
## 📋 Overview
This assignment focuses on cleaning and preparing raw data in Microsoft Excel
for analysis. The dataset contained missing values, inconsistent values,
duplicate rows, and unformatted numbers which were cleaned step-by-step.

## 📁 Files in this Repository
- [Excel File - Cleaned Data](Assignment-2-Data-Cleaning-and-Transformation.xlsx)
- [Word Document - Explanation](Assignment-2-Documentation.docx)

## 🛠️ Tool Used
- Microsoft Excel / Excel Web Version

## 📊 Dataset Columns
Product ID | Brand Name | Product Name | Price | Quantity | Category | Manufacturing Date | Country Code | Product Brand

## ✅ Tasks Performed

### 1. Handling Missing Values
- Used `IF` with `ISBLANK` to fill missing values.
- Formula for Price: `=IF(ISBLANK(D2), H3, D2)`
- Formula for Category: `=IF(ISBLANK(F2), "Unknown", F2)`
- Blank Price was replaced with average value.
- Blank Category was replaced with "Unknown".

### 2. Correcting Inconsistent Values
- Used Filter to find inconsistent values like `Laptop`, `laptop`.
- Used Find & Replace `Ctrl + H` to correct them.
- Find What: `laptop` | Replace With: `Laptop` | Replace All
- Same process applied for `Electronics`.

### 3. Removing Duplicates
- Selected a full table.
- Went to **Data Tab > Remove Duplicates**.
- Selected all columns and clicked OK.
- **Result:** 3 duplicate rows were removed.

### 4. Splitting and Merging Columns
- **Splitting:**
    - Use the `LEFT` function to get Manufacturing Date from Product ID.
    - Used the `RIGHT` function to get Country Code from Product ID.
- **Merging:**
    - Used the `CONCATENATE` function to merge Brand Name and Product Name.
    - Created new column: **Product Brand**

### 5. Number Formatting
- Used the `VALUE` function to convert text numbers into proper numbers.
- Applied **Currency** format to Price column.
- Applied **Date** format `DD-MM-YYYY` to Date column.
- Example: Date became `28-01-2026`.

### 6. Conditional Formatting
- **Price Column:**
    - Home > Conditional Formatting > Data Bars > Red Data Bar with Gradient Fill.
    - High price = Long bar, Low price = Short bar.
- **Category Column:**
- Highlight Full Row for Electronics
- Selected full table `A2:I32`.
- Applied rule: Home > Conditional Formatting > New Rule > Use a formula to determine which cells to format.
- Formula used: `=$I2="Electronics"`
- Applied Yellow Fill. The `$I` locks the Category column, so the full row from A to I is highlighted whenever Category is Electronics.

## 🎯 Conclusion
After cleaning, the dataset became consistent, duplicate-free, and ready for analysis.
All missing values were handled, formats were corrected, and data was easy to compare using conditional formatting.

## 👤 Author
Revathy M
