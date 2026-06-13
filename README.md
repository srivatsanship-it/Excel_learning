# 📊 Excel Assignment 1 – Data Exploration

> **Module:** Data Analytics (DA) — Module 1: Excel  
> **Topic:** Basic Data Exploration & Analysis using Microsoft Excel

---

## 📌 Overview

This assignment involves performing foundational data exploration and analysis on a **Product Dataset** using Microsoft Excel. The goal is to build practical skills in data summarization, conditional logic, and text manipulation through hands-on formula application.

---

## 📁 Repository Structure

```
Excel-Assignment-1/
├── Excel_Assignment_1_-_Data_Exploration.xlsx   # Completed Excel workbook
├── Excel_Assignment-1.pdf                        # Assignment brief / problem statement
└── README.md                                     # Project documentation (this file)
```

---

## 🗂️ Dataset Description

**Dataset:** Product Dataset  
**Total Records:** 34 products  
**Attributes:**

| Column | Description |
|--------|-------------|
| `Product ID` | Unique identifier encoding date and country (e.g., `28-JAN-US`) |
| `Product Name` | Name of the product |
| `Brand Name` | Brand/manufacturer |
| `Price ($)` | Price of the product in USD |
| `Quantity` | Stock quantity |
| `Category` | Product category (Electronics, Fashion, Kitchen, Outdoor, Accessories) |

---

## ✅ Tasks Completed

### 1. 🔢 Basic Data Exploration — SUM, COUNT, AVERAGE

| Metric | Formula Used |
|--------|-------------|
| Total Price of all products | `=SUM(D2:D35)` |
| Total number of products | `=COUNT(D2:D35)` |
| Average price of products | `=AVERAGE(D2:D35)` |

---

### 2. 📉 Minimum and Maximum Values

| Metric | Formula Used |
|--------|-------------|
| Minimum price | `=MIN(D2:D35)` |
| Maximum price | `=MAX(D2:D35)` |

---

### 3. 🔀 Logical Function — IF (New Column: `Price Range`)

A new column **Price Range** was created to categorize each product based on its price:

- **High Price** → Price ≥ $500  
- **Standard Price** → Price < $500

**Formula used:**
```excel
=IF(D2>=500, "High Price", "Standard Price")
```

---

### 4. 🔍 Conditional Functions — SUMIF & COUNTIF

| Task | Formula Used |
|------|-------------|
| Total price of **Electronics** products | `=SUMIF(F2:F35, "Electronics", D2:D35)` |
| Number of products with price **< $100** | `=COUNTIF(D2:D35, "<100")` |

---

### 5. 🔤 Text Functions — LEFT, RIGHT, MID (New Columns)

Three new columns were extracted from the `Product ID` column (format: `DD-MMM-CC`, e.g., `28-JAN-US`):

| New Column | Extraction | Formula Used |
|------------|------------|-------------|
| `Day` | First 2 characters | `=LEFT(A2, 2)` |
| `Country Code` | Last 2 characters | `=RIGHT(A2, 2)` |
| `Month` | Characters 4 to 6 (3 chars from position 4) | `=MID(A2, 4, 3)` |

---

## 🛠️ Excel Functions Used

- `SUM` — Total price aggregation
- `COUNT` — Count of numeric entries
- `AVERAGE` — Mean price calculation
- `MIN` / `MAX` — Price range bounds
- `IF` — Conditional classification
- `SUMIF` — Conditional summation by category
- `COUNTIF` — Conditional count by price threshold
- `LEFT` — Extract leading characters
- `RIGHT` — Extract trailing characters
- `MID` — Extract substring from a position

---

## 📊 Skills Demonstrated

| Skill Area | Excel Concepts |
|------------|---------------|
| Data Summarization | SUM, COUNT, AVERAGE |
| Statistical Analysis | MIN, MAX |
| Business Logic | IF conditions |
| Conditional Aggregation | SUMIF, COUNTIF |
| Text Processing | LEFT, RIGHT, MID |
| Spreadsheet Proficiency | Structured formula application |

---

## 🧑‍💻 How to Open

1. Clone or download this repository.
2. Open `Excel_Assignment_1_-_Data_Exploration.xlsx` in **Microsoft Excel** (2016 or later recommended).
3. Navigate to the `Dataset` sheet to view the data and all applied formulas.

---

## 📝 Notes

- All formulas reference the `Dataset` sheet.
- Newly created columns (`Price Range`, `Day`, `Country Code`, `Month`) are appended to the right of the original dataset.
- The `Product ID` format follows `DD-MMM-CC` (Day-Month-CountryCode), enabling clean text extraction.


# 📊 Excel Assignment 2 – Data Cleaning and Transformation

> **Module:**  
> Data Analytics (DA) — Module 1: Excel  
> **Topic:**  
> Data Cleaning, Preparation, Standardization & Transformation using Microsoft Excel

---

## 📌 Overview

This assignment focuses on **real-world data preprocessing** using Microsoft Excel. The raw product dataset contained missing values, inconsistent formatting, typos, duplicates, and poorly structured fields (e.g., combined "Product ID"). 

The cleaned workbook demonstrates practical skills in:
- Handling missing data
- Text standardization & correction
- Duplicate removal
- Column splitting & merging
- Number/Date formatting
- Conditional formatting

---

## 🗂️ Dataset Description

**Dataset:** Product Dataset  
**Records:** 31 (after duplicate removal)  
**Original Issues:** Missing prices/categories, typos ("Electroni"), inconsistent casing, duplicate rows.

**Final Columns (after transformation):**

| Column              | Description                          | Format/Notes                  |
|---------------------|--------------------------------------|-------------------------------|
| Manufacturing Date  | Extracted DD-MMM from Product ID    | Text/Date formatted          |
| Country Code        | Extracted country (US, UK, etc.)    | Standardized                 |
| Product Brand       | Merged Brand + Product Name         | "Brand - Product"            |
| Price ($)           | Product price                        | Currency ($#,##0)            |
| Quantity            | Stock quantity                       | Number                       |
| Category            | Product category                     | Standardized (Electronics, etc.) |

---

## ✅ Tasks Completed

### 1. 🔧 Handling Missing Values
- **Price column:** 3 missing values filled with **median price ($130)** (robust to outliers).
- **Category column:** 4 missing values marked as "Unknown" initially; typos like "Electroni" corrected to "Electronics".

### 2. 📝 Correcting Inconsistent Data
- **Product Name:** Standardized to Title Case using text functions.
- **Category:** Fixed typos (`Electroni` → `Electronics`) via Find & Replace.
- Removed unnecessary spaces and inconsistencies.

### 3. 🗑️ Removing Duplicates
- Identified and removed **3 duplicate rows** based on entire row content.
- Result: Reduced from 34 to 31 unique records.

### 4. 🔄 Splitting and Merging Data
- **Split "Product ID"** (e.g., `28-JAN-US`):
  - `Manufacturing Date` → `28-JAN`
  - `Country Code` → `US`
- **Merged columns:** `Brand Name` + `Product Name` → `Product Brand` (e.g., `Dell - Laptop`).

### 5. 💰 Number & Date Formatting
- **Price:** Applied **Currency** format (`$#,##0`).
- **Manufacturing Date:** Formatted as **DD-MM-YYYY** where applicable (or kept consistent as DD-MMM with date formatting).

### 6. 🎨 Conditional Formatting
- **Price column:** Applied **Data Bars** (color scale) to visualize price distribution.
- **Category column:** Custom rule — highlighted **Electronics** rows in green.

---

## 🛠️ Excel Tools & Techniques Used

- **Data Cleaning:** Find & Replace, Text to Columns, Fill Handle
- **Formulas:** `MEDIAN()`, `IF()`, `CONCAT()` / `&` for merging
- **Data Tools:** Remove Duplicates, Text Functions (`LEFT`, `MID`, `RIGHT`, `TRIM`, `PROPER`)
- **Formatting:** Number Formats, Conditional Formatting Rules
- **Transformation:** Split Columns, Merge Columns

---

## 📊 Skills Demonstrated

| Skill Area              | Excel Features Used                     |
|-------------------------|-----------------------------------------|
| Data Cleaning           | Missing value imputation, typo correction |
| Data Quality            | Duplicate removal                       |
| Data Transformation     | Text splitting/merging                  |
| Formatting              | Currency, Date, Conditional Formatting  |
| Spreadsheet Proficiency | Structured data preparation             |

---

## 🧑‍💻 How to View

1. Clone or download this repository.
2. Open **`Cleaned_Excel_Assignment_2.xlsx`** in **Microsoft Excel** (2016+ recommended).
3. Review the **Dataset** sheet for the fully cleaned data with all formatting applied.
4. Check the PDF for assignment requirements and screenshots of steps.

---

## 📝 Notes

- All changes preserve data integrity while improving usability for downstream analysis.
- The workbook is fully formatted and ready for exploration/visualization.
- Reference file `Assignment 2_ Srivatsan.xlsx` was used as a benchmark for final structure.

---

## About

**Excel Assignment 2** – Part of Data Analytics Module 1.  
Completed as part of hands-on learning in data preprocessing best practices.  

Feel free to explore, modify, or use as a reference for similar Excel cleaning tasks! 🚀
