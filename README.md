# 🗂️ Automated Payroll System — Excel + VBA

A fully automated, formula-driven payroll management system built in Microsoft Excel with VBA macro integration. Designed to handle multi-staff payroll processing, dynamic payslip generation, and one-click PDF export, with zero manual calculation required.

---

## 📌 Project Overview

This project was built to solve a real-world payroll challenge: eliminating manual computation errors, reducing processing time, and producing clean, professional payslips on demand. The system covers everything from salary proration for new staff to non-taxable allowance handling and automated PDF export.

| Organisation        | Currency | Staff Count |
| ------------------- | -------- | ----------- |
| DataWorks Solutions | $ USD    | 50 staff    |

---

## ✨ Key Features

- **Dropdown-driven payslip viewer** — select any staff name and all earnings, allowances, and deductions populate instantly
- **Dynamic payslip title** — automatically displays the selected month and year (e.g. JUNE 2026 PAYSLIP)
- **Salary proration** — Monthly Basic Salary auto-calculates based on days worked, making it accurate for new or exiting staff mid-month
- **Percentage-based allowances** — all allowances are formula-driven rates against Monthly Basic, not hardcoded numbers
- **Non-taxable Other Pay** — gifts and bonuses can be added without affecting Income Tax or Pension calculations
- **Progressive tax logic** — tax rates applied on Taxable Gross only (Gross minus non-taxable pay)
- **Pension calculation** — based on basic salary only, at a configurable rate per staff
- **One-click PDF export** — VBA macro exports the active payslip as a professionally named PDF, hides the export button during capture, and opens the file automatically
- **Error handling** — macro validates month, year, and staff selection before export, with a clean error message if anything fails
- **Totals row** — Payroll Master includes a SUM totals row across all financial columns

---

## 🗃️ File Structure

```
automated-payroll-system/
│
├── Dataworks_Solutions_Payroll_Portfolio.xlsx     # Main workbook (save as .xlsm to enable macros)
├── Dataworks_Solutions_ExportPayslip_Macro.bas    # VBA macro for PDF export
├── README.md                           # Project documentation
└── screenshots/
    ├── BEFORE.png                              # Payslip Before Viewer sheet preview
    ├── AFTER.png                               # Payslip After Viewer sheet preview
    ├── Payroll Master Screenshot.jpg           # Master Payslip Viewer sheet preview
    ├── DataWorks Solutions - Payroll.mp4       # Payroll Master sheet preview
    └── PDF Output Screenshot.jpg               # Sample exported PDF
```

---

## 📊 Payroll Master — Column Structure

The Payroll Master contains **33 columns** organised into logical groups:

### Staff Information

| Col | Field             | Type            |
| --- | ----------------- | --------------- |
| A   | S/N               | Auto            |
| B   | Staff Name        | Entered         |
| C   | Staff Number      | Entered         |
| D   | Designation       | Entered         |
| E   | G/L (Grade/Level) | Entered         |
| F   | Annual Gross ($)  | Entered         |
| G   | Days in Month     | Entered         |
| H   | Days Worked       | Entered         |
| I   | Days Absent       | Formula: `=G-H` |

### Earnings

| Col | Field                    | Type                            |
| --- | ------------------------ | ------------------------------- |
| J   | Monthly Basic Salary     | Formula: `=ROUND(F/12*(H/G),2)` |
| K   | Health Insurance Rate %  | Entered                         |
| L   | Transport Rate %         | Entered                         |
| M   | Housing Rate %           | Entered                         |
| N   | Meal Rate %              | Entered                         |
| O   | Phone Rate %             | Entered                         |
| P   | Performance Bonus Rate % | Entered                         |
| Q   | Health Insurance ($)     | Formula: `=ROUND(J*K,2)`        |
| R   | Transport Allowance ($)  | Formula: `=ROUND(J*L,2)`        |
| S   | Housing Allowance ($)    | Formula: `=ROUND(J*M,2)`        |
| T   | Meal Allowance ($)       | Formula: `=ROUND(J*N,2)`        |
| U   | Phone Allowance ($)      | Formula: `=ROUND(J*O,2)`        |
| V   | Performance Bonus ($)    | Formula: `=ROUND(J*P,2)`        |
| W   | Other Pay (Non-Taxable)  | Entered                         |
| X   | Gross Monthly Pay        | Formula: `=SUM(J:W)`            |

### Tax & Deductions

| Col | Field                  | Type                      |
| --- | ---------------------- | ------------------------- |
| Y   | Taxable Gross          | Formula: `=X-W`           |
| Z   | Tax Rate %             | Entered                   |
| AA  | Income Tax             | Formula: `=ROUND(Y*Z,2)`  |
| AB  | Pension Rate %         | Entered                   |
| AC  | Pension                | Formula: `=ROUND(J*AB,2)` |
| AD  | Loans / Salary Advance | Entered                   |
| AE  | Other Deductions       | Entered                   |
| AF  | Total Deduction        | Formula: `=SUM(AA:AE)`    |
| AG  | Net Pay                | Formula: `=X-AF`          |

---

## 🧾 Payslip Viewer — How It Works

The Payslip Viewer is a formatted payslip template that populates automatically using `INDEX/MATCH` lookups against the Payroll Master.

**Cells to fill each month:**

| Cell | Input                                |
| ---- | ------------------------------------ |
| D5   | Payroll Month (dropdown)             |
| F5   | Payroll Year (validated input)       |
| D7   | Staff Name (dropdown — all 50 names) |

Once a staff name is selected, the following populate instantly:

- Staff Number, Name, Designation, Payroll Period
- All 8 earnings lines with dollar amounts
- Gross Monthly Pay
- All 4 deduction lines
- Total Deduction
- Net Pay

---

## 🖨️ PDF Export — VBA Macro

### Setup (one time)

1. Open the `.xlsx` file in Excel
2. Save as **Excel Macro-Enabled Workbook (.xlsm)**
3. Press `Alt + F11` to open the VBA Editor
4. Right-click the workbook name → **Insert → Module**
5. Paste the full contents of `Dataworks_Solutions_ExportPayslip_Macro.bas`
6. Close the VBA Editor (`Alt + F4`)
7. Go to **Developer tab → Insert → Button (Form Control)**
8. Draw the button over row 34 on the Payslip Viewer sheet
9. Assign macro: `ExportPayslipToPDF`
10. Save the file

### Usage

1. Select month, year, and staff name on the Payslip Viewer
2. Click the **Export Payslip to PDF** button
3. Choose save location — file is pre-named automatically:
   ```
   Dataworks_Solutions Payslip - James Adeyemi - June 2026.pdf
   ```
4. PDF opens automatically after export

### What the macro does

- Validates that month, year, and staff name are all selected before proceeding
- Forces Excel to recalculate all formulas before reading values
- Hides the export button row so it does not appear in the PDF
- Exports the payslip as a clean A4 portrait PDF
- Restores the button row immediately after export
- Handles errors gracefully — button row is always restored even if the export fails

---

## 💡 Key Design Decisions

**Why INDEX/MATCH instead of VLOOKUP?**
VLOOKUP only searches left-to-right. INDEX/MATCH is direction-agnostic, more flexible, and does not break when columns are inserted or reordered.

**Why percentage-based allowances?**
Hardcoded allowance amounts break the moment a salary changes. Rate-based formulas mean every allowance self-corrects when Annual Gross or Days Worked is updated.

**Why separate Taxable Gross column?**
Nigerian and international payroll regulations often exempt certain pay types from tax. Isolating Taxable Gross (`= Gross - Other Pay`) makes the tax calculation transparent, auditable, and easy to adjust.

**Why hide the button row during PDF export?**
The Export button is a form control that would otherwise appear in the PDF output. Hiding it during export and restoring it immediately after gives a clean, professional document with no UI artefacts.

**Why prorate Monthly Basic Salary?**
New or exiting staff often do not work a full month. The formula `=ROUND(F/12*(H/G),2)` automatically scales the monthly basic by actual days worked, removing the need for any manual adjustment.

---

## 🛠️ Tools & Technologies

| Tool                                | Usage                                    |
| ----------------------------------- | ---------------------------------------- |
| Microsoft Excel                     | Core platform — data, formulas, UI       |
| VBA (Visual Basic for Applications) | PDF export automation                    |
| INDEX / MATCH                       | Dynamic payslip lookup                   |
| Data Validation                     | Dropdown controls for month, year, staff |
| ExportAsFixedFormat                 | Native Excel PDF rendering               |
| Power Query                         | Data transformation and loading          |

---

## 📐 Formula Logic Summary

```
Monthly Basic     = ROUND(Annual Gross / 12 × (Days Worked / Days in Month), 2)
Allowance ($)     = ROUND(Monthly Basic × Allowance Rate %, 2)
Gross Monthly Pay = SUM(Monthly Basic + All Allowances + Other Pay)
Taxable Gross     = Gross Monthly Pay − Other Pay (Non-Taxable)
Income Tax        = ROUND(Taxable Gross × Tax Rate %, 2)
Pension           = ROUND(Monthly Basic × Pension Rate %, 2)
Total Deduction   = SUM(Income Tax + Pension + Loans + Other Deductions)
Net Pay           = Gross Monthly Pay − Total Deduction
```

---

## 📸 Screenshots

### Payslip Viewer

![Screenshots](./Screenshots/AFTER.png)

### Payslip Viewer

![Screenshots](./Screenshots/AFTER.png)

### Payroll Master

![Screenshots](./Screenshots/Payroll%20Master%20Screenshot.jpg)

### Exported PDF Output

![Screenshots](./Screenshots/PDF%20Output%20Screenshot.jpg)

---

## 🚀 How to Use

1. Clone or download the repository
2. Open `Dataworks_Solutions_Payroll_Portfolio.xlsx` in Microsoft Excel (2016 or later recommended)
3. Go to the **Payroll Master** sheet to view or update staff data
4. Go to the **Payslip Viewer** sheet
5. Select a month, year, and staff name from the dropdowns
6. Review the populated payslip
7. Save the file as `.xlsm` and set up the VBA macro (see PDF Export section above)
8. Click **Export Payslip to PDF** to generate the payslip

---

## ⚠️ Requirements

- Microsoft Excel 2016 or later (Windows)
- Macros must be enabled for PDF export functionality
- Developer tab must be enabled to assign the Form Control button

> **Note:** The macro uses `ExportAsFixedFormat` which is a native Excel method. No third-party PDF software is required.

---

## 👤 Author

**Kehinde Ojo**
Data Analyst | Business Intelligence & Financial Analytics | Process Automation

🌐 [Portfolio](https://kehindeojo.netlify.app)
💼 [LinkedIn](https://www.linkedin.com/in/kehindeojo-analyst)
💻 [GitHub](https://github.com/KehindeOjo)

---

## 📄 License

This project is for portfolio and educational purposes.
The DataWorks Solution version uses entirely fictional company names, staff names, and figures.
No real payroll data is included in this repository.
