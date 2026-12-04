
# PC Health Monitoring Automation

## Overview

A Windows automation project designed to collect system
health metrics, maintain historical logs and visualise
process CPU time using Microsoft Excel.

## Technologies

- Windows
- PowerShell
- Windows Task Scheduler
- Microsoft Excel
- Power Query
- Excel COM Automation
- CSV

## Features

- Automatic collection of the top five processes by CPU time
- Storage capacity monitoring
- Timestamped TXT and CSV logging
- Excel dashboard integration
- Scheduled daily execution

## Workflow

Task Scheduler → PowerShell → TXT / CSV → Excel Dashboard

## Troubleshooting

- Replaced hard-coded file paths with portable paths.
- Consolidated duplicate Excel refresh operations.
- Added structured CSV export.
- Improved error handling and COM object cleanup.
- Separated historical sample data from generated output.

## Results

- 59 historical system health log entries.
- 275 process records across 55 collection sessions.
- Historical monitoring data from October 2025 to March 2026.
- Successfully retested PowerShell data collection and file
  generation in December 2026.

The original project included automated Excel dashboard
refresh. Retesting this feature was limited by an inactive
Microsoft Office licence.
### Excel Dashboard

![Historical Excel Dashboard](sample-output/dashboard.png)

## Usage

Run the following command in PowerShell from the
repository root:

    .\scripts\status.ps1

The output directory and log files are generated automatically.

Excel dashboard refresh requires a licensed desktop version
of Microsoft Excel and a configured workbook connected to
the generated CSV file.

## Skills Demonstrated

- Windows Administration
- PowerShell Scripting
- System Monitoring
- Automation
- Troubleshooting
- Error Handling
- Technical Documentation

## Project History

- Original implementation: October 2025
- Code refinement and retesting: December 2026
- Project type: Personal hands-on IT project
