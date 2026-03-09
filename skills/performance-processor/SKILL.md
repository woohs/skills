---
name: performance-data-processor
description: Automates the processing of monthly performance data from "Test Group" Excel files. Extracts task and bug details, cleans data types, and formats columns for "Frontend Group" reporting.
compatibility: python, pandas, openpyxl
---

# Performance Data Processor

This skill automates the workflow for processing monthly performance data derived from "Test Group" reports. It extracts key metrics, cleans data, and formats it for import into the "Frontend Group" performance template.

## When to use

Use this skill when the user:
*   Asks to "process monthly performance data" or "extract bug/task details".
*   Mentions "Test Group" (测试组) and "Frontend Group" (前端组) Excel files.
*   Needs to convert "Estimated Hours" (预估工时) or "Bug Resolution Time" (Bug解决时效) to numeric values.
*   Wants to prepare data for the "Frontend Group Performance Review" (前端组绩效复盘).

## Usage

1.  **Identify Input File**: Locate the Excel file containing the source data (usually named like `测试组-X月绩效复盘.xlsx`).
2.  **Determine Output Path**: Decide on a name for the processed file (e.g., `processed_performance_data.xlsx` or `前端组绩效数据_已清洗.xlsx`).
3.  **Run Processing Script**: Execute the bundled Python script to process the data.

```bash
python {skill_path}/scripts/process_data.py "path/to/source_file.xlsx" "path/to/output_file.xlsx"
```

4.  **Verify & Report**:
    *   Confirm the script executed successfully.
    *   Inform the user of the output file location.
    *   Instruct the user to copy the data from the '任务明细' and 'BUG明细' sheets of the output file into their target template (preserving the target template's formulas).

## Technical Details

The script performs the following operations:
*   **Task Details**: Extracts data from sheet matching `开发任务明细`. Columns aligned: `ID`, `标题`, `需求`... `产品`. Converts `预估工时` to numeric.
*   **Bug Details**: Extracts data from sheet matching `Bug明细`. Columns aligned: `标题`, `发现版本`... `产品`. Converts `Bug解决时效` and `重新打开次数` to numeric.
*   **Output**: Generates a new Excel file with clean data, ready for copy-pasting.
