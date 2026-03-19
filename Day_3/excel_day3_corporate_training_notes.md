# Corporate Excel Training — Day 3
## Data Cleaning & Text Functions

Day 3 focuses on transforming **raw, unstructured data into clean, structured, and usable format** using data cleaning techniques and **text functions**.

This is one of the most critical skills for a Data Analyst because **real-world data is often messy and unstructured**.

---

# 1. Learning Objectives

By the end of Day 3 participants will be able to:

- Clean and structure messy datasets
- Remove duplicates and inconsistencies
- Split and format text data
- Handle missing or incorrect values
- Use text functions to extract and manipulate data
- Prepare data for analysis and reporting

---

# 2. Data Cleaning Techniques

Data cleaning ensures that the dataset is:

- Accurate  
- Consistent  
- Ready for analysis  

---

## 2.1 Remove Duplicates

Duplicates can distort analysis results.

### Steps

1. Select dataset  
2. Go to **Data Tab → Remove Duplicates**  
3. Select relevant columns  
4. Click OK  

### Corporate Use Case

- Remove duplicate customer records  
- Avoid double counting in reports  

---

## 2.2 Text to Columns

Used to split data into multiple columns.

### Example

Full Name → First Name + Last Name  

### Steps

1. Select column  
2. Go to **Data → Text to Columns**  
3. Choose **Delimiter (Space / Comma)**  
4. Finish  

### Corporate Use Case

- Splitting names, addresses, product codes  

---

## 2.3 Find & Replace

Used to quickly correct data inconsistencies.

### Shortcut

`Ctrl + H`

### Examples

- Replace "Mgr" → "Manager"  
- Replace "Hyd" → "Hyderabad"  

### Corporate Use Case

- Standardizing department names  
- Fixing spelling errors  

---

## 2.4 Handling Missing Data

Missing data can impact analysis.

### Methods

- Replace with **0**
- Replace with **Average**
- Replace with **"Not Available"**
- Remove rows (if necessary)

### Example Formula

`=IF(A2="","Not Available",A2)`

### Corporate Use Case

- Handling missing sales or salary data  
- Maintaining data consistency  

---

# 3. Text Functions in Excel

Text functions help extract, clean, and manipulate text data.

These are extremely useful in **real corporate datasets** like employee data, customer data, and transaction data.

---

## 3.1 LEFT Function

Extracts characters from the **left side** of a text.

### Syntax

`=LEFT(text, num_chars)`

### Example

`=LEFT(A2,4)`

### Use Case

Extract first 4 characters (e.g., Employee Code)

---

## 3.2 RIGHT Function

Extracts characters from the **right side** of a text.

### Syntax

`=RIGHT(text, num_chars)`

### Example

`=RIGHT(A2,3)`

### Use Case

Extract last 3 digits (e.g., ID, PIN code)

---

## 3.3 MID Function

Extracts text from the **middle**.

### Syntax

`=MID(text, start_num, num_chars)`

### Example

`=MID(A2,2,4)`

### Use Case

Extract part of product code or employee ID

---

## 3.4 LEN Function

Counts total number of characters.

### Example

`=LEN(A2)`

### Use Case

Validate data length (e.g., phone numbers)

---

## 3.5 TRIM Function

Removes extra spaces from text.

### Example

`=TRIM(A2)`

### Use Case

Clean messy imported data

---

## 3.6 UPPER, LOWER, PROPER

Convert text format.

| Function | Example | Result |
|----------|--------|--------|
| UPPER | `=UPPER(A2)` | ALL CAPS |
| LOWER | `=LOWER(A2)` | all small |
| PROPER | `=PROPER(A2)` | Proper Case |

### Corporate Use Case

Standardizing names and text formatting

---

## 3.7 FIND Function

Finds position of a character in text.

### Syntax

`=FIND(" ",A2)`

### Example

Find space position in full name

### Use Case

Splitting first and last names dynamically

---

## 3.8 CONCAT / CONCATENATE

Joins text from multiple cells.

### Example

`=CONCAT(A2," ",B2)`

### Use Case

Combine First Name + Last Name

---

# 4. Practical Corporate Exercise

Dataset Example:

| Full Name | Department | Employee Code |
|----------|-----------|---------------|
| Amit Sharma | Sales | EMP001 |
| Neha Verma | Marketing | EMP002 |
| Rahul Mehta | Sales | EMP003 |

---

## Tasks

### Task 1 — Remove Duplicates
- Remove duplicate employee records  

---

### Task 2 — Split Names
- Use **Text to Columns** OR formulas to split names  

---

### Task 3 — Extract Employee Code
- Use LEFT / RIGHT / MID functions  

---

### Task 4 — Clean Text
- Remove extra spaces using `TRIM()`  

---

### Task 5 — Standardize Text
- Convert names into Proper Case  

---

### Task 6 — Find Space Position
- Use `FIND()` to locate separation in names  

---

### Task 7 — Combine Data
- Merge First Name + Last Name using CONCAT  

---

# 5. Skills Learned After Day 3

Participants will be able to:

- Clean and prepare raw datasets  
- Extract meaningful information from text  
- Standardize and format data  
- Handle missing and inconsistent data  
- Prepare structured data for analysis  

---

# 6. Corporate Relevance


- Clean HR, Sales, and Finance datasets  
- Transform raw Excel data into structured format  
- Prepare data for **Pivot Tables and Dashboards**  
- Improve data accuracy and reporting quality  

This forms the **foundation for advanced Excel topics like Pivot Tables, Lookups, and Dashboards**.