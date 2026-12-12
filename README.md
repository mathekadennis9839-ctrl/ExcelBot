# ExcelBot
# ExcelBot

A Python automation utility designed to process structured Excel task workbooks (`bot_tasks.xlsx`), execute automated spreadsheet workflows, and record detailed execution results in `audit_log.xlsx`.

## Project Files
- **`excel_bot.py`**: Core automation engine that reads workbook tasks, runs automated processing, and writes audit log entries.
- **`make_bot.py`**: Helper script for generating or configuring bot task templates and setup structures.
- **`bot_tasks.xlsx`**: Input workbook containing queued tasks and parameters.
- **`audit_log.xlsx`**: Output log tracking processed entries, timestamps, and verification statuses.

## How to Run
1. Install required dependencies (if needed, e.g., `openpyxl` or `pandas`):
   ```bash
   pip install openpyxl pandas
