
# PC Health Monitoring Automation

$ErrorActionPreference = "Stop"

# Define portable file paths
$projectRoot = Split-Path -Parent $PSScriptRoot
$outputDir = Join-Path $projectRoot "output"

$logPath = Join-Path $outputDir "daily_status.txt"
$csvPath = Join-Path $outputDir "daily_status.csv"
$excelPath = Join-Path $outputDir "daily_status_graph.xlsx"

# Create the output directory
New-Item -ItemType Directory -Path $outputDir -Force | Out-Null

# Collect system health data
$timestamp = Get-Date
$processes = Get-Process |
    Where-Object { $null -ne $_.CPU } |
    Sort-Object CPU -Descending |
    Select-Object -First 5 Name, CPU

$storage = Get-Volume |
    Select-Object DriveLetter, SizeRemaining

# Save system health information to a text log
"======================================" | Out-File $logPath -Append -Encoding UTF8
$timestamp | Out-File $logPath -Append -Encoding UTF8
$processes | Out-File $logPath -Append -Encoding UTF8
$storage | Out-File $logPath -Append -Encoding UTF8

# Export process data to CSV
$processes | Select-Object Name, CPU, @{
    Name = "Timestamp"
    Expression = { $timestamp.ToString("yyyy-MM-dd HH:mm:ss") }
} | Export-Csv $csvPath -Append -NoTypeInformation -Encoding UTF8

# Refresh the Excel dashboard
if (Test-Path $excelPath) {
    $excel = $null
    $workbook = $null

    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false

        $workbook = $excel.Workbooks.Open($excelPath)

        $workbook.RefreshAll()
        $excel.CalculateUntilAsyncQueriesDone()
        $excel.CalculateFullRebuild()

        $workbook.Save()

        Write-Host "Excel dashboard updated successfully."
    }
    catch {
        Write-Warning "Excel update failed: $($_.Exception.Message)"
    }
    finally {
        if ($workbook) {
            $workbook.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        }

        if ($excel) {
            $excel.Quit()
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
    }
}
else {
    Write-Host "Excel dashboard not configured yet."
}

Write-Host "PC health data collected successfully."
