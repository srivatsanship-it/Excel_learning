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
