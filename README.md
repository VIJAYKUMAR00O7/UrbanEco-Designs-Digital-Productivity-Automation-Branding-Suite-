# Digital Productivity Automation & Branding Suite (UrbanEco Designs)

Showcases **Microsoft Office**, **Adobe branding assets (via SVG you can import)**, and **PowerShell scripting** in a single cohesive project.  
This package implements items **1, 2, 4, 5** of your portfolio plan:
1) Automated Excel dashboard & reports  
2) Branded marketing materials (logo SVG + brand guide)  
4) PowerShell automation scripts  
5) GitHub-ready documentation (this README)

> Note: Video content (item 3) is intentionally skipped as requested.

---

## 📁 Project Structure

```
digital-productivity-suite/
├─ data/
│  └─ sales_data.csv
├─ excel/
│  ├─ UrbanEco_Sales_Dashboard.xlsx
│  └─ macros/
│     └─ GenerateMonthlyReport.bas
├─ invoices/
│  └─ invoice_template.docx
├─ reports/
│  ├─ powerpoint/
│  │  └─ MonthlyBusinessPerformance.pptx
│  └─ exports/            (created by script)
├─ scripts/
│  └─ automation.ps1
├─ branding/
│  └─ logo.svg
└─ README.md
```

---

## 🧭 End-to-End Walkthrough (What I did)

### 1) Generated realistic sample data
- Created `data/sales_data.csv` with orders (Jan–Jul 2025), product mix, regions, channels, and revenue.
- This enables a believable Excel dashboard and PPT deck.

### 2) Built an **Excel Sales Dashboard**
- Workbook: `excel/UrbanEco_Sales_Dashboard.xlsx`
- Sheets:
  - **RawData**: the CSV data is copied here for convenience.
  - **Summary**: KPI boxes and two charts (*Revenue by Month*, *Revenue Share by Category*).
- Formulas:
  - `Total Orders = COUNTA(RawData!A:A)`
  - `Total Units = SUM(RawData!H:H)`
  - `Total Revenue = SUM(RawData!J:J)`
- Helper column on `RawData` extracts month names to drive the monthly revenue chart.
- Charts are created programmatically so the file is **ready-to-present**.

> Optional VBA: I provided `excel/macros/GenerateMonthlyReport.bas` you can import into Excel if you want a macro button to re-run updates and export as PDF. (Steps below.)

### 3) Created a **Word Invoice Template**
- File: `invoices/invoice_template.docx`
- Uses placeholder tokens like `<<ClientName>>`, `<<Item1>>`… for quick manual fill.
- You can convert this to a **Mail Merge** doc pulling from the Excel data if desired.

### 4) Built a **PowerPoint** deck
- File: `reports/powerpoint/MonthlyBusinessPerformance.pptx`
- Includes a title slide and a highlights slide.
- You can paste Excel charts as **links** to keep them up to date.

### 5) Produced **Branding Assets**
- Vector **logo** in `branding/logo.svg` (imports cleanly into **Illustrator**).
- You can create product mockups in Photoshop using the logo and export JPG/PNG for catalog or web.

### 6) Wrote a **PowerShell Automation Script**
- File: `scripts/automation.ps1`
- Does three things on Windows:
  1. **Exports** the Excel `Summary` sheet to PDF via **Excel COM** → `reports/exports/Sales_Dashboard_YYYYMMDD_HHMM.pdf`
  2. **Backs up** key artifacts into a date-stamped folder under `/backups`
  3. *(Optional)* Emails the PDF via Outlook COM (commented out by default)

---

## ▶️ How to Run Locally

### Prereqs
- **Windows** with Microsoft **Excel** (for PDF export) and optionally **Outlook** (for email).
- PowerShell 5+.
- (For Adobe work) **Illustrator/Photoshop** if you want to edit assets further.

### Steps
1. **Unzip this project** somewhere like `C:\Projects\digital-productivity-suite`.
2. Open `excel/UrbanEco_Sales_Dashboard.xlsx` → verify charts on **Summary**.
3. (Optional) **Import the VBA macro**:
   - Open Excel → `Alt+F11` → *File → Import File* → select `excel/macros/GenerateMonthlyReport.bas`.
   - Save as **.xlsm** (macro-enabled).
4. **Run the automation**:
   - Open **PowerShell** → `cd` into `scripts` → run:
     ```powershell
     .utomation.ps1
     ```
   - Check `reports/exports/` for the generated **PDF**.
   - Check `/backups/YYYYMMDD` for backups.

5. **Branding**:
   - Open `branding/logo.svg` in **Illustrator** → tweak colors/typography.
   - Export `PNG` for web and `PDF` for print assets.

6. **(Optional) Mail Merge for Invoices**:
   - In Word, create a new Mail Merge document and connect to the **Excel** data source (`excel/UrbanEco_Sales_Dashboard.xlsx` → use `RawData`).
   - Map fields for client info and totals.

7. **(Optional) Link Excel charts into PowerPoint**:
   - Copy a chart from Excel → *Paste Special* in PowerPoint → **Paste Link** to keep it synced.

---

## 🧰 Macro Module: `GenerateMonthlyReport.bas`

**What it would do (after you import and save as .xlsm):**
- Refresh data connections (if any)
- Update pivot tables/charts
- Export the `Summary` sheet to a time-stamped PDF in `reports/exports/`

```vb
Attribute VB_Name = "GenerateMonthlyReport"
Option Explicit

Sub ExportSummaryToPDF()
    Dim ws As Worksheet
    Dim pdfPath As String
    Dim ts As String
    ts = Format(Now, "yyyymmdd_hhnn")
    
    On Error GoTo ErrHandler
    
    ' Ensure directory exists
    Dim root As String
    root = ThisWorkbook.Path
    If Dir(root & "\..
eports\exports", vbDirectory) = "" Then
        MkDir root & "\..
eports\exports"
    End If
    
    Set ws = ThisWorkbook.Sheets("Summary")
    pdfPath = root & "\..
eports\exports\Sales_Dashboard_" & ts & ".pdf"
    
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    
    MsgBox "Exported PDF to: " & pdfPath, vbInformation
    Exit Sub
    
ErrHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub
```

> Save your workbook as **.xlsm** to use macros.

---

## 📦 What to Commit to GitHub

- Everything in this folder except:
  - `reports/exports/` and `backups/` (add to `.gitignore`)
- Add screenshots (Excel Summary, PDF export, PowerShell run output) under `README_assets/` and embed them here.

---

## ✅ Notes for ATS Alignment

- **Microsoft Office**: Advanced Excel charts, formulas, (optional) VBA; Word template; PowerPoint deck.
- **Scripting**: PowerShell automation for export/backup/email.
- **Adobe Suite**: SVG logo provided (Illustrator-ready). Extend with Photoshop mockups & InDesign catalog if desired.
- **Version Control**: Put this in a public GitHub repo with a clear README (this file).

---

## 📄 License

MIT — do whatever you want; attribution appreciated.

---
## 📸 Visual Previews

**Branding Logo**  
![Logo](README_assets/logo_preview.png)  

**Excel Dashboard Mockup**  
![Excel Dashboard](README_assets/excel_dashboard_mockup.png)  

**Excel Revenue by Month Chart**  
![Revenue by Month](README_assets/excel_chart_preview.png)  

**PowerPoint Preview**  
![PPT](README_assets/ppt_preview.png)  

**Word Invoice Template**  
![Invoice](README_assets/invoice_preview.png)  

**Sales Data Sample**  
![Sales Data](README_assets/sales_data_preview.png)  

**PowerShell Automation Script Snippet**  
![PowerShell](README_assets/ps1_preview.png)  

**Combined Portfolio Showcase Board**  
![Portfolio Board](README_assets/portfolio_board.png)  

