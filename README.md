# Excel-Assignment2
Excel Data Cleaning and Preparation Project
📄 Overview

This project focuses on data cleaning and preparation using Excel. All operations are performed in the ‘Dataset’ sheet.
The goal is to ensure data consistency, accuracy, and readiness for analysis by handling missing values, correcting inconsistencies, removing duplicates, formatting data, and applying conditional formatting.

🧩 1. Handling Missing Values

Objective:
Detect and manage missing or incomplete data for key columns such as Price and Category.

Tasks & Approach:

Check for Missing Values in ‘Price’ Column:
Use Excel’s Filter, ISBLANK, or COUNTBLANK functions to locate missing prices.

=COUNTBLANK(B2:B100)


Handling Missing Prices:

Option 1: Replace missing prices with the average price of similar products (by category).

=IF(ISBLANK(B2), AVERAGEIF(CategoryRange, CategoryCell, PriceRange), B2)


Option 2: Remove rows where the price is missing if imputation is not feasible.

Handling Missing Categories:

Fill missing categories based on product name or brand similarity.

If unknown, label as ‘Uncategorized’ for clarity.

Expected Outcome:
All missing values are either filled appropriately or handled through removal or categorization.

🔠 2. Correcting Inconsistent Data

Objective:
Ensure data uniformity in text-based columns such as Product Name and Category.

Tasks & Steps:

Identify Inconsistencies:

Check for mixed cases (e.g., “laptop” vs “Laptop”).

Identify spelling errors in Category (e.g., “Eletronics” instead of “Electronics”).

Fix Inconsistencies:

Use the PROPER, UPPER, or LOWER functions to standardize text:

=PROPER(A2)


Use Find & Replace (Ctrl + H) to correct typos (e.g., replace “Eletronics” → “Electronics”).

Expected Outcome:
Consistent text formatting across all relevant columns with corrected category labels.

📋 3. Removing Duplicates

Objective:
Ensure unique product entries within the dataset.

Steps:

Select the entire dataset.

Go to Data → Remove Duplicates.

Check all columns to ensure duplicate rows are identified across all fields.

Click OK to remove duplicates.

Expected Outcome:
A clean dataset with only unique records retained.

🔄 4. Splitting and Merging Data

Objective:
Restructure the dataset by dividing and combining key information for better usability.

Tasks:

Split Product ID:

If Product ID contains manufacturing date and country code (e.g., 12JAN24US), use:

Manufacturing Date:

=LEFT(A2,6)


Country Code:

=RIGHT(A2,2)


Clean unnecessary characters using TEXT or VALUE functions.

Merge Brand Name and Product Name into Product Brand:

=CONCATENATE(C2, " ", D2)


or

=C2 & " " & D2


Expected Outcome:
Two new columns — Manufacturing Date and Country Code — and one merged column Product Brand.

💲 5. Number and Date Formatting

Objective:
Ensure data types and formats are consistent and visually readable.

Steps:

Price Column:
Format cells as Currency → $ (or preferred symbol).
(Home → Number → Currency)

Manufacturing Date Column:
Format as date using DD-MM-YYYY format.
(Home → Number → Custom → DD-MM-YYYY)

Expected Outcome:
Numerical and date data formatted for easy interpretation and professional presentation.

🎨 6. Conditional Formatting

Objective:
Visually highlight key patterns and insights in the dataset.

Tasks:

Price Column:

Apply Data Bars or Color Scales to visualize price ranges.
(Home → Conditional Formatting → Data Bars / Color Scales)

Category Column:

Create a custom rule to highlight “Electronics” products.
(Home → Conditional Formatting → New Rule → Format only cells that contain → Text = “Electronics”)

Expected Outcome:
Color-coded data visualization that emphasizes important information at a glance.
