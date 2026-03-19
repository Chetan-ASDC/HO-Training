from openpyxl import Workbook

wb = Workbook()

# Sheet 1 — Employee_Data
ws1 = wb.active
ws1.title = "Employee_Data"

headers = ["Employee","Department","Region","Salary","Target","Achieved","Bonus %","Joining Year"]
ws1.append(headers)

data = [
["Amit","Sales","West",45000,100000,95000,0.08,2021],
["Neha","Marketing","North",52000,120000,130000,0.12,2019],
["Rahul","Sales","South",48000,110000,105000,0.09,2020],
["Priya","HR","West",40000,80000,75000,0.05,2022],
["Karan","Finance","East",60000,150000,160000,0.15,2018],
["Simran","Sales","West",47000,100000,102000,0.10,2021],
["Vikas","Marketing","South",51000,115000,118000,0.11,2020],
["Anita","Finance","North",62000,140000,135000,0.13,2017],
["Rohit","HR","East",39000,70000,72000,0.06,2023],
["Meera","Sales","West",50000,120000,125000,0.14,2019]
]

for r in data:
    ws1.append(r)

# Sheet 2 — COUNT Functions
ws2 = wb.create_sheet("COUNT_Functions")
ws2.append(["Description","Formula"])
ws2.append(["Count Salary Cells",'=COUNT(Employee_Data!D2:D20)'])
ws2.append(["Total Employees",'=COUNTA(Employee_Data!A2:A20)'])
ws2.append(["Blank Bonus Cells",'=COUNTBLANK(Employee_Data!G2:G20)'])
ws2.append(["Employees in Sales",'=COUNTIF(Employee_Data!B2:B20,"Sales")'])
ws2.append(["Sales in West",'=COUNTIFS(Employee_Data!B2:B20,"Sales",Employee_Data!C2:C20,"West")'])

# Sheet 3 — SUM Functions
ws3 = wb.create_sheet("SUM_Functions")
ws3.append(["Description","Formula"])
ws3.append(["Total Salary",'=SUM(Employee_Data!D2:D20)'])
ws3.append(["Sales Salary",'=SUMIF(Employee_Data!B2:B20,"Sales",Employee_Data!D2:D20)'])
ws3.append(["Sales West Salary",'=SUMIFS(Employee_Data!D2:D20,Employee_Data!B2:B20,"Sales",Employee_Data!C2:C20,"West")'])

# Sheet 4 — AVERAGE Functions
ws4 = wb.create_sheet("AVERAGE_Functions")
ws4.append(["Description","Formula"])
ws4.append(["Average Salary",'=AVERAGE(Employee_Data!D2:D20)'])
ws4.append(["Sales Average",'=AVERAGEIF(Employee_Data!B2:B20,"Sales",Employee_Data!D2:D20)'])
ws4.append(["Sales West Average",'=AVERAGEIFS(Employee_Data!D2:D20,Employee_Data!B2:B20,"Sales",Employee_Data!C2:C20,"West")'])

# Sheet 5 — Logical Functions
ws5 = wb.create_sheet("Logical_Functions")
ws5.append(["Description","Example Formula"])
ws5.append(["Target Achieved",'=IF(F2>=E2,"Target Achieved","Not Achieved")'])
ws5.append(["Error Handling",'=IFERROR(F2/E2,"Error")'])
ws5.append(["High Performer",'=IF(AND(F2>=E2,G2>0.1),"High Performer","Normal")'])
ws5.append(["Revenue Team",'=IF(OR(B2="Sales",B2="Marketing"),"Revenue Team","Support Team")'])
ws5.append(["Region Check",'=IF(NOT(C2="West"),"Outside West","West Region")'])

# Sheet 6 — Practice Tasks
ws6 = wb.create_sheet("Practice_Tasks")
tasks = [
"1. Count total employees",
"2. Count employees in Sales",
"3. Count employees in West",
"4. Calculate total salary of Finance",
"5. Calculate average salary of Marketing",
"6. Create IF formula for Target Achieved",
"7. Find employees with Bonus >10%",
"8. Count employees joined after 2020"
]

for t in tasks:
    ws6.append([t])

wb.save("Excel_Practical_Demo.xlsx")

print("Excel file created: Excel_Practical_Demo.xlsx")