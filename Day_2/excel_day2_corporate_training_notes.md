# Corporate Excel Training — Day 2
## Excel Formulas & Logical Functions

Day 2 focuses on using **Excel formulas and logical functions** to perform real-world business calculations and automate decision-making.

Employees will learn how to apply **business logic, conditional calculations, and structured data validation** using a practical employee dataset.

---

# 1. Learning Objectives

By the end of Day 2 participants will be able to:

- Understand **different types of cell references** (relative, absolute, mixed)
- Apply **logical and conditional formulas** (`IF`, `IFERROR`, `AND`, `OR`, `NOT`)
- Perform **conditional calculations** (`SUMIF`, `SUMIFS`, `AVERAGEIF`, `AVERAGEIFS`)
- Use **counting functions for analysis** (`COUNT`, `COUNTA`, `COUNTBLANK`, `COUNTIF`, `COUNTIFS`)
- Prevent **data entry errors using data validation`

---

# 2. Cell Referencing in Excel

Cell references refer to specific cells in formulas.  
Example: `=A1 + B1` adds the values in **A1** and **B1**.

---

## 2.1 Relative Reference

A **relative reference** changes automatically when a formula is copied.  
Example: `=A1 + B1` copied down becomes `=A2 + B2`, `=A3 + B3`, etc.

**Corporate Use Case:** Calculating **row-by-row totals**, bonuses, or profit per transaction.

---

## 2.2 Absolute Reference

An **absolute reference** remains fixed when copied.  
Use `$` symbol: `=A1 * $B$1` — `$B$1` stays constant.

**Corporate Use Case:** Tax percentage, bonus rate, or commission.

---

## 2.3 Mixed Reference

Mixed reference fixes **row or column**: `$A1` fixes column, `A$1` fixes row.

**Corporate Use Case:** Copying formulas across tables, e.g., sales targets for months vs employees.

---

# 3. Counting Functions in Excel

Counting functions analyze **how many values meet specific criteria**.

---

## 3.1 COUNT Functions

| Function | Formula Example | Description |
|----------|----------------|------------|
| COUNT | `=COUNT(Employee_Data!D2:D20)` | Counts numeric values (Salary column) |
| COUNTA | `=COUNTA(Employee_Data!A2:A20)` | Counts all non-empty cells (Employees) |
| COUNTBLANK | `=COUNTBLANK(Employee_Data!G2:G20)` | Counts blank Bonus % cells |
| COUNTIF | `=COUNTIF(Employee_Data!B2:B20,"Sales")` | Counts Sales employees |
| COUNTIFS | `=COUNTIFS(Employee_Data!B2:B20,"Sales",Employee_Data!C2:C20,"West")` | Counts Sales employees in West |

---

# 4. Conditional Calculation Functions

These functions perform calculations **based on conditions**.

| Function | Formula Example | Description |
|----------|----------------|------------|
| SUM | `=SUM(Employee_Data!D2:D20)` | Total salary |
| SUMIF | `=SUMIF(Employee_Data!B2:B20,"Sales",Employee_Data!D2:D20)` | Total salary for Sales department |
| SUMIFS | `=SUMIFS(Employee_Data!D2:D20,Employee_Data!B2:B20,"Sales",Employee_Data!C2:C20,"West")` | Total salary for Sales in West |
| AVERAGE | `=AVERAGE(Employee_Data!D2:D20)` | Average salary |
| AVERAGEIF | `=AVERAGEIF(Employee_Data!B2:B20,"Sales",Employee_Data!D2:D20)` | Average Sales salary |
| AVERAGEIFS | `=AVERAGEIFS(Employee_Data!D2:D20,Employee_Data!B2:B20,"Sales",Employee_Data!C2:C20,"West")` | Average Sales salary in West |

---

# 5. Logical Functions

Logical functions allow **decision-making in Excel**.

| Function | Example Formula | Description |
|----------|----------------|------------|
| IF | `=IF(F2>=E2,"Target Achieved","Not Achieved")` | Check target achievement |
| IFERROR | `=IFERROR(F2/E2,"Error")` | Handle division errors |
| AND | `=IF(AND(F2>=E2,G2>0.1),"High Performer","Normal")` | Multiple conditions |
| OR | `=IF(OR(B2="Sales",B2="Marketing"),"Revenue Team","Support Team")` | Alternative conditions |
| NOT | `=IF(NOT(C2="West"),"Outside West","West Region")` | Reverse logical test |

---

# 6. Data Validation

Data Validation ensures users enter **correct and consistent data**.

### Examples

- **Dropdown List:** Departments (Sales, HR, Finance, Marketing, IT)  
- **Number Restriction:** Salary between 10000–200000  
- **Date Restriction:** Joining date after 01-01-2020  

---

# 7. Practical Corporate Exercise

**Dataset:** Sheet `Employee_Data`

| Employee | Department | Region | Salary | Target | Achieved | Bonus % |
|---------|-----------|--------|-------|-------|-------|-------|
| Amit | Sales | West | 45000 | 100000 | 95000 | 0.08 |
| Neha | Marketing | North | 52000 | 120000 | 130000 | 0.12 |
| Rahul | Sales | South | 48000 | 110000 | 105000 | 0.09 |

---

### Tasks

1. Count total employees → `=COUNTA(A2:A11)`  
2. Count Sales employees → `=COUNTIF(B2:B11,"Sales")`  
3. Count Sales in West → `=COUNTIFS(B2:B11,"Sales",C2:C11,"West")`  
4. Calculate total salary → `=SUM(D2:D11)`  
5. Calculate Sales total salary → `=SUMIF(B2:B11,"Sales",D2:D11)`  
6. Calculate average salary → `=AVERAGE(D2:D11)`  
7. Calculate Sales average → `=AVERAGEIF(B2:B11,"Sales",D2:D11)`  
8. Create Target Status → `=IF(F2>=E2,"Target Achieved","Not Achieved")`  
9. Identify high performers → `=IF(AND(F2>=E2,G2>0.1),"High Performer","Normal")`  
10. Assign Revenue Team → `=IF(OR(B2="Sales",B2="Marketing"),"Revenue Team","Support Team")`  
11. Region check → `=IF(NOT(C2="West"),"Outside West","West Region")`  
12. Apply Department dropdown via Data Validation  

---

# 8. Skills Learned After Day 2

Participants will be able to:

- Apply **COUNT, SUM, AVERAGE** formulas efficiently  
- Use **logical decision-making** (`IF`, `IFERROR`, `AND`, `OR`, `NOT`)  
- Perform **conditional calculations** (`SUMIF`, `SUMIFS`, `AVERAGEIF`, `AVERAGEIFS`)  
- Analyze business data and prevent errors  
- Implement **data validation for accurate data entry**  

These skills are essential for **corporate reporting, dashboards, and business analysis**.