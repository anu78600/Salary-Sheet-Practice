# HR Payroll Management – Monthly Salary Sheet (Excel)

## 📌 Project Overview

This project focuses on preparing and automating a **Monthly Salary Sheet using Microsoft Excel**.

The objective is to understand practical HR payroll operations, calculate employee salaries based on attendance, apply salary components, calculate statutory-style deductions, and determine the final net salary transferred to employees.

The project uses a sample dataset of 20 employees for February 2026.

## 🎯 Project Objectives

- Understand the structure of an employee salary sheet.
- Calculate paid gross salary based on attendance.
- Practise important HR and payroll terminology.
- Calculate salary components and allowances.
- Apply PF and ESI deduction calculations.
- Determine employees' final net salaries.
- Improve practical Excel formula skills.

## 📊 Salary Sheet Structure

The salary sheet is divided into three main sections:

### 1. Employee Information

| Column | Description |
|---|---|
| Sr. No. | Employee serial number |
| Name | Employee name |
| Actual Gross Salary | Monthly gross salary |
| Paid Days | Number of payable days |
| Paid Gross Salary | Salary calculated based on paid days |

### 2. Earnings Components

| Component | Explanation |
|---|---|
| Basic Pay | Core component of an employee's salary |
| HRA | House Rent Allowance |
| Conveyance Allowance | Allowance towards commuting expenses |
| Medical Allowance | Medical-related salary allowance |
| Special Allowance | Additional salary component |
| Gross Salary | Total earnings before deductions |

### 3. Salary Deductions

| Component | Rate used in this project |
|---|---:|
| PF Deduction | 12% (with ₹1,800 calculation cap) |
| ESI Deduction | 0.75% (subject to the project's eligibility condition) |
| Net Salary Transferred | Gross Salary − PF − ESI |

## 🧮 Excel Formulas Used

The following are the main calculations practised in this project.

**1. Paid Gross Salary**

Calculates salary according to the number of paid days, using a 28-day payroll basis.

```excel
=ROUND(C4/28*D4,0)
```

**2. Basic Pay**

```excel
=ROUND(E4*50%,0)
```

**3. HRA**

```excel
=ROUND(F4*40%,0)
```

**4. Conveyance Allowance**

```excel
=ROUND(1600/28*D4,0)
```

**5. PF Deduction**

Uses 12% of Basic Pay, subject to the ₹1,800 cap used in this exercise.

```excel
=MIN(F4*12%,1800)
```

**6. ESI Deduction**

For this practice sheet, ESI is calculated at 0.75% for eligible employees with gross salary up to ₹21,000.

```excel
=IF(K4<=21000,ROUND(K4*0.75%,0),0)
```

**7. Net Salary Transferred**

```excel
=K4-L4-M4
```

*Note: These formulas represent the assumptions used in this practice workbook. Actual payroll calculations, PF wage ceilings, ESI eligibility, and allowance treatment must follow applicable rules and company policies.*

## 🛠️ Tools & Skills

- **Microsoft Excel**
- Excel formulas and calculations
- Salary structure management
- Payroll processing fundamentals
- Attendance-based salary calculations
- PF and ESI deduction calculations
- Data organization and formatting

## 📷 Project Screenshots

Add your screenshots to a folder named `images` in the GitHub repository.

### 1. Initial Salary Sheet

Shows the employee details, attendance, and salary components before completing the calculations.

![Initial Salary Sheet](images/initial-salary-sheet.png)

### 2. Completed Monthly Salary Sheet

Shows the calculated earnings, deductions, and final net salary.

![Completed Salary Sheet](images/completed-salary-sheet.png)

### 3. Excel Formula Implementation

Shows the use of Excel formulas to calculate paid gross salary based on employee attendance.

![Excel Formula Implementation](images/excel-formula.png)

## 📚 Key Learnings

Through this exercise, I practised and revised:

- Understanding the difference between Basic Pay and Gross Salary.
- Understanding HRA, DA, Conveyance and Medical Allowances.
- Calculating salary based on employee attendance.
- Understanding PF and ESI deductions.
- Calculating net salary after deductions.
- Applying Excel formulas to practical HR tasks.
- Understanding the basic workflow of monthly payroll preparation.

## 🚀 Conclusion

This project is part of my practical HR learning journey.

Rather than limiting my learning to HR terminology, I am focusing on understanding how HR processes work through practical Excel exercises.

**Learning by doing, building practical knowledge, and developing stronger HR skills.**

---

**Project Category:** HR Operations | Payroll Management | Excel Practice  
**Period:** February 2026  
**Tool:** Microsoft Excel
