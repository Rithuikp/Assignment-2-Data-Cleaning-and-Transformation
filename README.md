# Assignment-2-Data-Cleaning-and-Transformation

# Excel Assignment 2 – Data Cleaning and Transformation

## Project Overview

This project focuses on **Data Cleaning and Data Transformation using Microsoft Excel**. The primary objective is to identify data-quality issues, handle missing values, correct inconsistent information, remove duplicate records, split and merge columns, and apply appropriate formatting techniques.

The project uses a product dataset containing 31 records with information such as Product ID, Product Name, Brand Name, Price, Quantity, Category, and Manufacturing Date.

Through this assignment, I gained hands-on experience in preparing raw datasets and transforming them into a structured, consistent, and analysis-ready format.

## Project Objectives

The main objectives of this assignment are:

- Identify and handle missing values in the dataset.
- Standardize inconsistent text formats.
- Identify and correct spelling mistakes in categorical data.
- Detect and remove duplicate records.
- Split Product ID into meaningful columns.
- Merge Product Name and Brand Name into a new column.
- Apply appropriate currency and date formatting.
- Use conditional formatting to highlight important information.
- Improve overall data quality and consistency.

## Dataset Description

The dataset contains 31 product records with the following columns:

| Column Name | Description |
|---|---|
| Product ID | Unique product identifier containing date and country information. |
| Product Name | Name of the product. |
| Brand Name | Brand or manufacturer of the product. |
| Price ($) | Price of the product. |
| Quantity | Available product quantity. |
| Category | Product classification. |
| Manufacturing Date | Manufacturing date of the product. |
| Country Code | Extracted country identification code. |
| Product Brand | Combined Product Name and Brand Name. |

## Data Cleaning and Transformation Process

### 1. Handling Missing Values

**Missing Price Values**

- Identified three missing values in the Price column.
- Calculated the average price using the available numerical values.
- Used the calculated mean to replace the missing price values.

Excel formula:

`=AVERAGE(D2:D32)`

Calculated average: **297.86**

The average was calculated using 28 original numerical price values.

**Missing Category Values**

- Identified four products with missing category information.
- Used `Not Available` to identify missing categories.
- Considered Product Name and Brand Name as references for determining the appropriate category.

This approach helps maintain data completeness while clearly identifying information that requires further verification.

### 2. Correcting Inconsistent Data

**Product Name Standardization**

- Reviewed the Product Name column for inconsistent text formats.
- Checked capitalization and text consistency.
- Used Excel text functions and Find and Replace where required.

Excel function:

`=PROPER(B2)`

**Category Standardization**

- Reviewed the Category column for spelling mistakes and inconsistent values.
- Checked category names for consistency.
- Used Find and Replace to correct identified errors.

The final dataset contains standardized category names.

### 3. Removing Duplicate Records

- Checked the dataset for duplicate rows.
- Compared records using all available columns.
- Identified whether any complete records were repeated.
- Verified that no exact duplicate records remained.

Excel feature used:

**Data → Remove Duplicates**

Result: No exact duplicate rows were identified.

### 4. Splitting and Merging Data

**Splitting Product ID**

The Product ID contains manufacturing date and country information in a structured format.

Example:

`28-JAN-US`

Extracted the country code using:

`=RIGHT(A2,2)`

This formula extracts the last two characters from the Product ID.

The Manufacturing Date was maintained in its separate column.

**Merging Product Name and Brand Name**

Combined the Product Name and Brand Name columns into a new column called Product Brand.

Excel formula:

`=CONCATENATE(B2," ",C2)`

Example:

- Product Name: Laptop
- Brand Name: Dell
- Product Brand: Laptop Dell

This transformation creates a combined field that is easier to read and use in reporting.

### 5. Number Formatting

**Price Formatting**

- Applied currency formatting to the Price column.
- Improved the readability of numerical values.

**Manufacturing Date Formatting**

- Applied date formatting to the Manufacturing Date column.
- The required display format is DD-MM-YYYY.

### 6. Conditional Formatting

**Price Column**

- Applied Data Bars to the Price column.
- Used visual indicators to compare product prices.
- Made higher and lower price values easier to identify.

**Category Column**

- Created a custom conditional-formatting rule.
- Highlighted cells where the category is `Electronics`.
- Used visual highlighting to identify products belonging to a specific category.

## Excel Functions and Features Used

| Function / Feature | Purpose |
|---|---|
| AVERAGE() | Calculate the average product price. |
| RIGHT() | Extract the country code from Product ID. |
| CONCATENATE() | Merge Product Name and Brand Name. |
| PROPER() | Standardize text capitalization. |
| ISBLANK() | Identify blank cells. |
| IF() | Apply logical conditions. |
| Find and Replace | Correct inconsistent text and spelling mistakes. |
| Remove Duplicates | Identify and remove duplicate records. |
| Currency Formatting | Format numerical values as currency. |
| Date Formatting | Standardize date presentation. |
| Conditional Formatting | Highlight important values and categories. |

## Key Learning Outcomes

Through this assignment, I gained practical experience in:

- Understanding the importance of data cleaning before analysis.
- Identifying and handling missing values.
- Using mean imputation for missing numerical data.
- Standardizing inconsistent text values.
- Working with Excel text functions and formulas.
- Splitting and merging columns.
- Identifying duplicate records.
- Applying appropriate number and date formats.
- Using conditional formatting for better data visualization.
- Preparing structured datasets for further analysis.

## Tools and Technologies

- Microsoft Excel
- Excel Formulas and Functions
- Find and Replace
- Remove Duplicates
- Conditional Formatting
- Data Formatting

## Conclusion

This assignment provided practical experience in data cleaning and transformation using Microsoft Excel.

By working with this product dataset, I learned how to identify data-quality issues, handle missing information, standardize inconsistent values, remove duplicates, and transform raw data into a structured format.

This project strengthened my foundational Excel skills and helped me understand the importance of data preparation before performing data analysis.

---

**Project Name:** Excel Assignment 2 – Data Cleaning and Transformation

**Project Type:** Data Cleaning and Data Transformation

**Tool Used:** Microsoft Excel

**Dataset Size:** 31 Product Records

**Skill Level:** Beginner

**Author:** Rithuik
