import pandas as pd
import argparse
import os
import sys

def process_data(source_path, output_path):
    print(f"Loading Test Group Data from {source_path}...")
    
    if not os.path.exists(source_path):
        print(f"Error: Source file {source_path} does not exist.")
        sys.exit(1)

    xls = pd.ExcelFile(source_path, engine='openpyxl')
    all_sheets = xls.sheet_names
    print(f"Found sheets: {all_sheets}")

    # 1. Process Task Details
    # Fuzzy match sheet name for 'Task Details' (contains '开发任务明细')
    task_sheet_name = next((s for s in all_sheets if '开发任务明细' in s), None)
    if not task_sheet_name:
        print("Warning: Could not find a sheet containing '开发任务明细' for Task Details.")
        df_task_processed = pd.DataFrame() # Create empty DF if not found
    else:
        print(f"Processing Task Details from '{task_sheet_name}'...")
        task_columns = [
            'ID', '标题', '需求', '迭代', '状态', '预估工时', '处理人', 
            '预计开始', '项目名称', '需求ID', '完成时间', '预计结束', 
            '创建人', '创建时间', '测试人员', '产品'
        ]
        
        try:
            df_task = pd.read_excel(source_path, sheet_name=task_sheet_name, engine='openpyxl')
            
            # Select and reorder columns, adding missing ones as empty
            for col in task_columns:
                if col not in df_task.columns:
                    print(f"Warning: Column '{col}' not found in Source Task Sheet. Adding as empty.")
                    df_task[col] = pd.NA
            
            df_task_processed = df_task[task_columns].copy()
            
            # Convert '预估工时' to numeric
            df_task_processed['预估工时'] = pd.to_numeric(df_task_processed['预估工时'], errors='coerce')
            
            print(f"Task Data Processed. Rows: {len(df_task_processed)}")
        except Exception as e:
            print(f"Error processing Task Data: {e}")
            df_task_processed = pd.DataFrame()

    # 2. Process Bug Details
    # Fuzzy match sheet name for 'Bug Details' (contains 'Bug明细去无效')
    bug_sheet_name = next((s for s in all_sheets if 'Bug明细去无效' in s or 'Bug明细' in s), None)
    if not bug_sheet_name:
        print("Warning: Could not find a sheet containing 'Bug明细' for Bug Details.")
        df_bug_processed = pd.DataFrame()
    else: 
        print(f"Processing Bug Details from '{bug_sheet_name}'...")
        bug_columns = [
            '标题', '发现版本', '严重程度', '优先级', '状态', '处理人', 
            '创建人', '创建时间', 'Bug原因', 'Bug解决时效', '环境', 
            '重新打开次数', 'ID', '缺陷类型', '责任人', '开发人员', 
            '争议问题', '影响开发人天', '产品'
        ]

        try:
            df_bug = pd.read_excel(source_path, sheet_name=bug_sheet_name, engine='openpyxl')
            
            # Select and reorder columns
            for col in bug_columns:
                if col not in df_bug.columns:
                    print(f"Warning: Column '{col}' not found in Source Bug Sheet. Adding as empty.")
                    df_bug[col] = pd.NA
                    
            df_bug_processed = df_bug[bug_columns].copy()
            
            # Convert columns to numeric
            df_bug_processed['Bug解决时效'] = pd.to_numeric(df_bug_processed['Bug解决时效'], errors='coerce')
            df_bug_processed['重新打开次数'] = pd.to_numeric(df_bug_processed['重新打开次数'], errors='coerce')
            
            print(f"Bug Data Processed. Rows: {len(df_bug_processed)}")
        except Exception as e:
            print(f"Error processing Bug Data: {e}")
            df_bug_processed = pd.DataFrame()

    # 3. Write to Output File
    print(f"Writing to {output_path}...")
    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            if not df_task_processed.empty:
                df_task_processed.to_excel(writer, sheet_name='任务明细', index=False)
            if not df_bug_processed.empty:
                df_bug_processed.to_excel(writer, sheet_name='BUG明细', index=False)
        print("Success! Data extraction and formatting complete.")
    except Exception as e:
        print(f"Error writing output file: {e}")
        sys.exit(1)

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Process Monthly Performance Excel Data')
    parser.add_argument('source', help='Path to the source Excel file (Test Group Report)')
    parser.add_argument('output', help='Path to the output Excel file')
    args = parser.parse_args()

    process_data(args.source, args.output)