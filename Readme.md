Employee Data Analysis – Excel Assignment
Author: Adewale Elijah Adejumo
Tool: Microsoft Excel
Workbook: Adejumo_Adewale_Elijah_Employee_Data_Analysis_Student_Template.xlsx
Project Overview
This project applies Excel formatting, text functions, and aggregate functions to an employee dataset. The exercises demonstrate how spreadsheet formulas can be used to extract and transform text, generate employee email addresses, measure text length, standardise department names, and calculate salary and employee statistics using specified criteria.

The completed work is contained in the Employee Data Analysis worksheet. The original employee records are retained in columns A–H, while the text-function outputs and aggregate calculations are completed in the designated areas of the worksheet.
Dataset
The worksheet contains 100 employee records and the following original fields:
Field	Description
Employee ID	Unique employee reference
Full Name	Employee's full name
Department	Employee's department
Job Title	Employee's role
Gender	Employee gender category in the source data
Salary	Employee salary
Experience (Years)	Years of work experience
City	Employee location
The original dataset is kept in columns A–H, as required by the assignment instructions.
Exercises and Excel Functions
1. Basic Formatting
The workbook instructions require the following presentation improvements:
- Bold the column headers.
- Apply borders to the employee data table.
- Apply a background colour to the header row.
- Format the Salary column as Currency.
2. Text Functions
The text-function exercises use columns I–P to create and transform employee information.
Task	Excel function(s)	Purpose
Extract first name	TEXTSPLIT (or an equivalent text-extraction formula)	Separates the first name from Full Name
Extract last name	Text extraction function	Separates the surname from Full Name
Generate email address	CONCATENATE and LOWER	Creates an address in firstname.lastname@dame.com format
Count full-name characters	LEN	Returns the number of characters in Full Name
Convert department to uppercase	UPPER	Changes department text to uppercase
Convert department to lowercase	LOWER	Changes department text to lowercase
Convert department to proper case	PROPER	Capitalises the first letter of each word
Remove extra spaces	TRIM	Removes unnecessary spaces from Full Name
Example email format: firstname.lastname@dame.com

The formulas and their resulting values are shown in the corresponding exercise columns of the workbook.
3. Aggregate Functions
The aggregate exercises are recorded in columns R–S. They calculate overall employee statistics and conditional salary or employee measures.
Exercise	Function	What it calculates
Total Salary	SUM	Adds the salaries of all employees
Average Salary	AVERAGE	Calculates the mean salary
Employee Count	COUNTA	Counts employee IDs entered in the dataset
Sales Department Salary	SUMIF	Adds salaries for employees in Sales
HR Average Salary	AVERAGEIF	Calculates the average salary for HR employees
Lagos Salary, Experience > 3 Years	SUMIFS	Adds salaries for Lagos employees with more than three years of experience
Female Average Salary in Lagos	AVERAGEIFS	Calculates the average salary for female employees in Lagos
Male Employees in Lagos	COUNTIFS	Counts male employees located in Lagos
Maximum IT Salary	MAXIFS	Returns the highest salary among IT employees
The workbook contains the formulas beside the corresponding task labels. The criteria are referenced from cells in the worksheet, allowing the calculations to respond to the selected criteria values.
Key Formula Examples
The following examples illustrate the functions applied in the assignment. The exact formulas used for each exercise are available in the workbook.

Email address
=LOWER(CONCATENATE(I2,".",J2,"@dame.com"))
Full-name length
=LEN(B2)
Department in uppercase
=UPPER(C2)
Department in lowercase
=LOWER(C2)
Department in proper case
=PROPER(C2)
Remove extra spaces
=TRIM(B2)
Total salary
=SUM(F2:F101)
Average salary
=AVERAGE(F2:F101)
Employee count
=COUNTA(A2:A101)
Salary for Sales employees
=SUMIF(C2:C101,"Sales",F2:F101)
Average salary for HR employees
=AVERAGEIF(C2:C101,"HR",F2:F101)
Salary for Lagos employees with more than three years of experience
=SUMIFS(F2:F101,G2:G101,">3",H2:H101,"Lagos")
Average salary for female employees in Lagos
=AVERAGEIFS(F2:F101,E2:E101,"Female",H2:H101,"Lagos")
Number of male employees in Lagos
=COUNTIFS(E2:E101,"Male",H2:H101,"Lagos")
Maximum salary in IT
=MAXIFS(F2:F101,C2:C101,"IT")
Skills Demonstrated
- Formatting and presenting tabular data in Excel.
- Extracting and manipulating text.
- Combining text values to generate email addresses.
- Applying text-cleaning and text-case functions.
- Performing basic statistical aggregations.
- Applying one-condition and multiple-condition calculations.
- Using cell references as criteria in formulas.
- Organising worksheet outputs for review and submission.
How to Use This Project
1. Download or open the Excel workbook.
2. Read the Instructions worksheet for the assignment requirements.
3. Open Employee Data Analysis to view the employee dataset and exercise outputs.
4. Review the formulas in the relevant cells to understand how each result was calculated.
5. Change a criterion cell, where applicable, to observe how a conditional calculation responds.
6. Save the completed workbook in .xlsx format.
Repository Structure
Employee-Data-Analysis-Excel/
│
├── README.md
└── Adejumo_Adewale_Elijah_Employee_Data_Analysis_Student_Template.xlsx
Project Note
This is an Excel skills assignment focused on formula application and data presentation. It is not an employee-performance evaluation or a human-resources decision tool. Results should be interpreted in the context of the exercise and the supplied dataset.

    To pick up a draggable item, press the space bar.
    While dragging, use the arrow keys to move the item.
    Press space again to drop the item in its new position, or press escape to cancel.
  


  



Think
