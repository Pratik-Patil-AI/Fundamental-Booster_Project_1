# 📊 Fundamental Booster Project 1 — Excel Skills Practice

## Project Overview

Yeh project Excel ke fundamental formulas aur functions ki practical practice ke liye banaya gaya hai. Isme teen datasets hain — Students, Sales, aur Employees — jinpe real-world scenarios mein commonly use hone wale Excel tools apply kiye gaye hain.

---

## 📁 File Structure

```
Fundamental_Booster_Project_1.xlsx
├── Sheet 1: Project Instructions
├── Sheet 2: Students Grade
├── Sheet 3: Sales Data
└── Sheet 4: Employee Data
```

---

## 📋 Topics Covered

| # | Topic |
|---|-------|
| 1 | Relative & Absolute References, Formatting, Data Input |
| 2 | IF Formulas, Nested IFs, IF with AND / OR |
| 3 | COUNTIFS, SUMIFS, AVERAGEIFS |
| 4 | Lookup Functions — VLOOKUP, XLOOKUP, XMATCH |
| 5 | INDEX / MATCH for dynamic searches |
| 6 | TEXT Functions — LEFT, FIND, UPPER, LOWER |
| 7 | INDIRECT and OFFSET for dynamic references |
| 8 | Date & Time Functions |
| 9 | Math Functions — ROUND, CEILING, FLOOR |
| 10 | FILTER Function for extracting multiple values |

---

## 🗂️ Sheet Details

### Sheet 2 — Students Grade (20 Students, IDs: 7001–7020)

**Columns & Formulas Used:**

| Column | Formula / Function |
|--------|--------------------|
| Average Score | `AVERAGE(Math, Science, English)` |
| Grade (IF) | Nested IF — A (≥90), B (≥75), C (otherwise) |
| Pass/Fail | `IF(Average >= 50, "Pass", "Fail")` |
| Both Math & Sci > 80 | `IF(AND(...))` |
| Discount Eligible | `IF(OR(...))` |
| First Name | `LEFT` + `FIND` |
| Name UPPER | `UPPER()` |
| Enrollment Year | `YEAR()` |

**Summary Stats (COUNTIFS / SUMIFS / AVERAGEIFS):**
- Count of students with Math > 60: **19**
- Count with both subjects > 50: **20**
- Average Math score (Math > 60): **81.21**
- Sum of Math scores where Science > 70: **1243**
- Count of Grade A students: **3**

**FILTER Output — Students with Avg Score > 80:**
Ethan Smith, Ava Garcia, Sophia Davis, Isabella Moore, Mia Anderson, Amelia Harris, Harper Thompson, Ella Lewis

---

### Sheet 3 — Sales Data (20 Records, IDs: 8001–8020)

**Products:** Tablet, Headphones, Camera, Speaker, Printer, Laptop, Monitor

**Columns & Formulas Used:**

| Column | Formula / Function |
|--------|--------------------|
| Discount? | `IF(OR(Amount > 30000, Region = "South"))` |
| Sale Month | `TEXT(Date, "MMM-YYYY")` |
| Sale Year | `YEAR()` |
| Amount Category | Nested IF — High (≥45K), Medium (≥20K), Low |
| Amount Rounded | `ROUND()` |

**Summary Stats:**
- Total Sales (all): **$565,340**
- Total Sales – East Region: **$141,285**
- Avg Sale – North Region: **$20,891**
- Count of Monitor sales: **2**
- Count of Sales > $30,000: **9**
- Max Sale: **$49,870** | Min Sale: **$9,400**

**Lookup Demo (Sales ID: 8007):**
- Product: Speaker | Amount: $30,560 | Salesperson: Jack Thompson

---

### Sheet 4 — Employee Data (20 Employees, IDs: 9001–9020)

**Departments:** IT, HR, Finance, Marketing

**Columns & Formulas Used:**

| Column | Formula / Function |
|--------|--------------------|
| Years of Service | `(TODAY() - Joining Date) / 365` |
| Joining Year | `YEAR()` |
| Salary Band | Nested IF — Senior (≥100K), Mid-Level (≥60K), Junior |
| First Name | `LEFT()` |
| Name UPPER / LOWER | `UPPER()` / `LOWER()` |
| Annual Bonus | `Salary * 10%` |

**Summary Stats:**
- Total Salary (all): **$1,664,850**
- Avg Salary – IT Dept: **$96,910**
- Count – Finance Dept: **5**
- Total Salary – HR: **$341,745**
- Count – Salary > $100,000: **5**
- Max Salary: **$121,450** (Sam Altman) | Min Salary: **$44,980** (Gautam Adani)

**Special Functions Demo:**
- `INDIRECT("D5")` → Returns salary value dynamically from cell reference
- `OFFSET(D2, 4, 0)` → Returns value 4 rows below starting cell
- `ROUND`, `CEILING`, `FLOOR` applied on average salary (~$83,243):
  - ROUND to 1000s → $83,000
  - CEILING to 5000 → $85,000
  - FLOOR to 5000 → $80,000

**Lookup Demo (Employee ID: 9012):**
- Name: Ratan Tata | Department: IT | Salary: $118,640

---

## ✅ Deliverable

Saare worksheets mein required formulas apply karna aur summary sections complete karna.

---

## 🛠️ Tools & Skills Practiced

- **Microsoft Excel** (or compatible — Google Sheets, LibreOffice Calc)
- Intermediate to Advanced Excel Functions
- Data analysis using Lookup, Statistical, and Text functions

---

## 📌 Notes

- Dates internally stored as Excel serial numbers; display format set to `DD-MM-YYYY` or `MMM-YYYY`.
- FILTER function requires Excel 365 or Excel 2021+.
- XLOOKUP and XMATCH also require Excel 365 or Excel 2019+.
