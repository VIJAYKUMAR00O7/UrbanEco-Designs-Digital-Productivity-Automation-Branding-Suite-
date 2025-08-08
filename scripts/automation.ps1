
<#
  UrbanEco Automation Script
  Tasks:
  1) Export Excel dashboard as PDF (via Excel COM)
  2) Copy artifacts to /reports and timestamp
  3) Optional: Email via Outlook COM (if Outlook is installed)
#>

$ErrorActionPreference = "Stop"

# Paths (update these as needed)
$projectRoot = "$PSScriptRoot\.."
$excelPath = Join-Path $projectRoot "excel\UrbanEco_Sales_Dashboard.xlsx"
$reportsDir = Join-Path $projectRoot "reports"
$pptxPath = Join-Path $reportsDir "powerpoint\MonthlyBusinessPerformance.pptx"
$pdfOutDir = Join-Path $reportsDir "exports"
New-Item -ItemType Directory -Force -Path $pdfOutDir | Out-Null

$timestamp = Get-Date -Format "yyyyMMdd_HHmm"
$pdfDashboard = Join-Path $pdfOutDir "Sales_Dashboard_$timestamp.pdf"

Write-Host "Exporting Excel to PDF..."

# --- Export PDF using Excel COM ---
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$wb = $excel.Workbooks.Open($excelPath)
$ws = $wb.Worksheets.Item("Summary")
$ws.ExportAsFixedFormat(0, $pdfDashboard)  # 0 = xlTypePDF
$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ws) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Host "PDF exported to $pdfDashboard"

# --- Backup key files ---
$backupDir = Join-Path $projectRoot ("backups\" + (Get-Date -Format "yyyyMMdd"))
New-Item -ItemType Directory -Force -Path $backupDir | Out-Null

Copy-Item $excelPath $backupDir -Force
Copy-Item $pptxPath $backupDir -Force
Copy-Item (Join-Path $projectRoot "invoices\invoice_template.docx") $backupDir -Force

Write-Host "Backups stored in $backupDir"

# --- Optional: Email via Outlook ---
# Requires Outlook configured on the machine.
# $outlook = New-Object -ComObject Outlook.Application
# $mail = $outlook.CreateItem(0)
# $mail.To = "stakeholder@example.com"
# $mail.Subject = "Monthly Reports - UrbanEco"
# $mail.Body = "Hi team, attaching the latest dashboard PDF."
# $mail.Attachments.Add($pdfDashboard) | Out-Null
# $mail.Send()
# Write-Host "Email sent."
