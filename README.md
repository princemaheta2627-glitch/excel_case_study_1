# 📊 Excel Case Study 1 | Formulas, Functions & Data Analysis

![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-Data%20Analysis-217346?logo=microsoft-excel&logoColor=white)
![Excel Formulas](https://img.shields.io/badge/Excel-Formulas-success)
![Data Analysis](https://img.shields.io/badge/Data-Analysis-blue)
![Business Case Study](https://img.shields.io/badge/Business-Case%20Study-orange)

---

# 📌 Project Overview

This project consists of **three real-world Microsoft Excel case studies** designed to demonstrate practical spreadsheet development, business calculations, logical decision-making, lookup functions, statistical analysis, and professional workbook formatting.

The exercises simulate real business scenarios in education, sales, and human resources, showcasing how Excel can be used to solve everyday business problems efficiently.

---

# 🎯 Project Objectives

- Build spreadsheets using Excel formulas and functions
- Perform financial calculations and revenue analysis
- Apply logical functions for business rules
- Use lookup functions to retrieve related information
- Calculate statistical summaries
- Design professional and well-formatted worksheets
- Demonstrate real-world Excel problem-solving skills

---

# 📂 Case Studies Included

## 🎨 Case Study 1 – Art Center Enrollment

### Business Scenario

Designed an enrollment tracking workbook for **The Fernwood Art Center** to calculate member discounts, enrollment totals, and total fees collected.

### Excel Skills Used

- Arithmetic Formulas
- Percentage Calculations
- Relative Cell References
- Currency Formatting
- Date Formatting
- Merge & Center
- Professional Table Formatting

### Key Formula

```excel
=D8*(1-C8)
```

Calculates member fee after applying the discount.

---

## 💼 Case Study 2 – Sales Representative Performance

### Business Scenario

Created a sales performance workbook to evaluate annual sales, determine bonus eligibility, assign sales regions, and generate summary statistics.

### Excel Skills Used

- SUM
- IF
- VLOOKUP
- MEDIAN
- AVERAGE
- COUNT
- Absolute Cell References
- Lookup Tables

### Example Formulas

Annual Sales

```excel
=SUM(B10:E10)
```

Bonus Status

```excel
=IF(F10>=250000,"BONUS","NA")
```

Region Lookup

```excel
=VLOOKUP(G10,$E$2:$F$5,2,FALSE)
```

---

## 👨‍💼 Case Study 3 – Employee Performance Evaluation

### Business Scenario

Developed an employee evaluation workbook that calculates average performance scores and automatically assigns rating categories using nested IF statements.

### Excel Skills Used

- AVERAGE
- Nested IF
- Conditional Logic
- Team Performance Analysis
- Multi-sheet Workbook Design

### Example Formula

```excel
=AVERAGE(B4:F4)
```

Nested IF

```excel
=IF(G4>=4.5,"Outstanding",
IF(G4>=3.5,"Exceeds Expectations",
IF(G4>=2.5,"Meets Expectations",
IF(G4>=1.5,"Needs Improvement","Unsatisfactory"))))
```

---

# 🛠️ Tools & Technologies

- Microsoft Excel
- Excel Formulas
- Functions
- Spreadsheet Design
- Business Analysis

---

# 📊 Excel Functions Demonstrated

- SUM
- IF
- Nested IF
- VLOOKUP
- AVERAGE
- MEDIAN
- COUNT

---

# 📈 Skills Demonstrated

- Formula Writing
- Business Calculations
- Lookup Functions
- Statistical Analysis
- Logical Functions
- Relative & Absolute References
- Data Formatting
- Financial Calculations
- Workbook Design
- Spreadsheet Automation

---

# 📁 Repository Structure

```text
Excel-Case-Study-1/
│
├── A-1.xlsx
├── A-2.xlsx
├── A-3.xlsx
├── Excel_Case_Study_1_Report.pdf
├── README.md
│
├── Images/
│   ├── CaseStudy1.png
│   ├── CaseStudy2.png
│   ├── CaseStudy3.png
│   └── Dashboard.png
```

---

# 📊 Project Highlights

### 🎨 Art Center Enrollment

- Member fee calculation
- Discount application
- Revenue calculation
- Enrollment analysis

---

### 💼 Sales Performance

- Quarterly sales calculation
- Annual sales summary
- Bonus eligibility tracking
- Region lookup using VLOOKUP
- Team statistics

---

### 👨‍💼 Employee Evaluation

- Employee scoring
- Performance ratings
- Team averages
- HR evaluation summary

---

# 💡 Key Learning Outcomes

- Writing reusable Excel formulas
- Applying business rules using IF statements
- Using VLOOKUP for data retrieval
- Building nested logical expressions
- Creating summary statistics
- Designing professional spreadsheets
- Formatting financial reports
- Structuring multi-sheet workbooks

---

# 🌍 Real-World Applications

This project demonstrates Excel applications in:

- Education & Training
- Sales & Marketing
- Human Resources
- Financial Analysis
- Business Reporting

---

# 🚀 Future Improvements

- Replace VLOOKUP with XLOOKUP
- Use Excel Tables and Structured References
- Create Pivot Tables & Pivot Charts
- Build Interactive Dashboards
- Automate reports using Power Query
- Add Conditional Formatting and Data Validation
- Develop KPI dashboards

---

# ▶️ Getting Started

Clone the repository:

```bash
git clone https://github.com/your-username/excel-case-study-1.git
```

Open the `.xlsx` files using **Microsoft Excel** and explore each case study.

---

# 📸 Screenshots

Store workbook screenshots inside the `Images` folder.

```text
Images/
│
├── CaseStudy1.png
├── CaseStudy2.png
├── CaseStudy3.png
└── Dashboard.png
```

---

# 📚 Concepts Covered

- Excel Formulas
- Business Calculations
- Conditional Logic
- Lookup Functions
- Statistical Functions
- Spreadsheet Formatting
- Financial Modeling Basics

---

# 👨‍💻 Author

**Prince Maheta**

📊 Aspiring Data Analyst | Microsoft Excel | Power BI | Python

🔗 **GitHub:** https://github.com/princemaheta2627-glitch

🔗 **LinkedIn:** https://linkedin.com/in/your-linkedin-profile

---

# ⭐ Support

If you found this project helpful, consider giving it a ⭐ on GitHub.

---

# 📄 License

This project is created for learning, educational, and portfolio purposes.
