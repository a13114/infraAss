import pandas as pd
import numpy as np
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
import re

def extract_memory_number(mem_str):
    """Extract numeric value from memory string (e.g., '8 GiB' -> 8)"""
    if pd.isna(mem_str) or mem_str == '':
        return 0
    
    # Convert to string and extract numbers
    mem_str = str(mem_str).strip()
    
    # Find first number in the string
    match = re.search(r'(\d+(?:\.\d+)?)', mem_str)
    if match:
        return float(match.group(1))
    
    return 0

def main():
    """Main function to create compareResource sheet"""
    
    # File paths
    excel_file = "chkResult.xlsx"
    used_resource_sheet = "usedResource"
    aws_price_max_sheet = "awsPrice(max)"
    compare_resource_sheet = "compareResource"
    backup_file = "chkResult_compareResource_backup.xlsx"
    
    try:
        print(f"Reading Excel file: {excel_file}")
        
        # Read usedResource sheet
        print(f"Reading {used_resource_sheet} sheet...")
        used_df = pd.read_excel(excel_file, sheet_name=used_resource_sheet)
        print(f"Loaded {len(used_df)} rows from {used_resource_sheet} sheet")
        
        # Read awsPrice(max) sheet
        print(f"Reading {aws_price_max_sheet} sheet...")
        aws_df = pd.read_excel(excel_file, sheet_name=aws_price_max_sheet)
        print(f"Loaded {len(aws_df)} rows from {aws_price_max_sheet} sheet")
        
        # Create compareResource data
        compare_data = []
        
        # Header row
        header = [
            "No", "Hostname", "asisOS", "awsOS", 
            "specCpu", "maxCpu", "awsEC2Cpu", "awsConCpu",
            "specMem", "maxMem", "awsEC2Mem", "awsConMem"
        ]
        compare_data.append(header)
        
        # Process each row from usedResource
        for index, used_row in used_df.iterrows():
            current_row = index + 2  # Excel row number (header is row 1, data starts from row 2)
            
            no = used_row.get('No', index + 1)  # No 값 추가
            hostname = used_row.get('Hostname', '')
            asis_os = used_row.get('asisOS', '')
            aws_os = used_row.get('awsOS', '')
            
            # Find corresponding row in awsPrice(max) by hostname
            aws_row = aws_df[aws_df['Hostname'] == hostname]
            aws_row_index = None
            
            if not aws_row.empty:
                # Get the index of the first matching row in awsPrice(max) sheet
                aws_row_index = aws_row.index[0] + 2  # Excel row number
            else:
                print(f"Warning: No AWS pricing data found for hostname: {hostname}")
            
            # Create output row with Excel formulas
            output_row = [
                # No, Hostname, asisOS, awsOS - direct references to usedResource sheet
                f"=usedResource!A{current_row}",  # No
                f"=usedResource!B{current_row}",  # Hostname
                f"=usedResource!C{current_row}",  # asisOS  
                f"=usedResource!D{current_row}",  # awsOS
                
                # CPU values - references to usedResource sheet
                f"=usedResource!E{current_row}",  # specCpu
                f"=usedResource!G{current_row}",  # maxCpu
                
                # awsEC2Cpu - reference to awsPrice(max) sheet vcpu column (I column)
                f"='awsPrice(max)'!I{aws_row_index}" if aws_row_index else 0,  # awsEC2Cpu
                
                # awsConCpu - reference to usedResource sheet conCpu
                f"=usedResource!K{current_row}",  # awsConCpu (conCpu)
                
                # Memory values - references to usedResource sheet  
                f"=usedResource!F{current_row}",  # specMem
                f"=usedResource!H{current_row}",  # maxMem
                
                # awsEC2Mem - extract number from awsPrice(max) sheet mem column (J column)
                f"=VALUE(LEFT('awsPrice(max)'!J{aws_row_index},FIND(\" \",'awsPrice(max)'!J{aws_row_index})-1))" if aws_row_index else 0,  # awsEC2Mem
                
                # awsConMem - reference to usedResource sheet conMem
                f"=usedResource!L{current_row}"   # awsConMem (conMem)
            ]
            
            compare_data.append(output_row)
            
            print(f"Processed: {hostname} - Row {current_row}, AWS Row: {aws_row_index}")
        
        # Sort by No in ascending order (오름차순)
        # Skip header row for sorting
        data_rows = compare_data[1:]
        # For Excel formulas, we need to sort by the No values, not the formulas
        # We'll extract No from usedResource for sorting
        no_values = []
        for i, row in enumerate(data_rows):
            no_values.append((used_df.iloc[i]['No'], row))
        
        # Sort by No in ascending order
        no_values.sort(key=lambda x: int(x[0]) if pd.notna(x[0]) else 999999, reverse=False)
        
        # Extract sorted rows
        sorted_data_rows = [item[1] for item in no_values]
        
        # Combine header with sorted data
        sorted_compare_data = [compare_data[0]] + sorted_data_rows
        
        print(f"\nWriting {compare_resource_sheet} to Excel file: {excel_file}")
        
        # Create completely clean data
        clean_data = []
        for row in sorted_compare_data:
            clean_row = []
            for cell in row:
                if cell is None:
                    clean_row.append("")
                elif isinstance(cell, (int, float)):
                    if pd.isna(cell) or not np.isfinite(cell):
                        clean_row.append(0.0)
                    else:
                        clean_row.append(float(cell))
                else:
                    # Convert to string
                    cell_str = str(cell).strip()
                    clean_row.append(cell_str)
            clean_data.append(clean_row)
        
        # Save to Excel
        try:
            # Use openpyxl directly
            try:
                wb = load_workbook(excel_file)
            except FileNotFoundError:
                wb = Workbook()
                # Remove default sheet
                if 'Sheet' in wb.sheetnames:
                    wb.remove(wb['Sheet'])
            
            # Remove existing sheet if it exists
            if compare_resource_sheet in wb.sheetnames:
                wb.remove(wb[compare_resource_sheet])
            
            # Create new sheet
            ws = wb.create_sheet(compare_resource_sheet)
            
            # Write data with Excel formula support
            for row_idx, data_row in enumerate(clean_data, start=1):
                for col_idx, value in enumerate(data_row, start=1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    
                    # Handle Excel formulas properly
                    if isinstance(value, str) and value.startswith('='):
                        cell.value = value  # Excel formula - keep as string
                    elif isinstance(value, (int, float)):
                        cell.value = float(value)
                    elif isinstance(value, str):
                        if value.strip() == "":
                            cell.value = ""
                        else:
                            cell.value = str(value)
                    else:
                        cell.value = value
            
            wb.save(excel_file)
            print(f"Successfully saved {compare_resource_sheet} with {len(clean_data)-1} data rows")
            
        except PermissionError:
            # If file is locked, save to backup file
            print(f"Original file is locked. Saving to backup file: {backup_file}")
            
            wb = Workbook()
            ws = wb.active
            ws.title = compare_resource_sheet
            
            # Write data with Excel formula support
            for row_idx, data_row in enumerate(clean_data, start=1):
                for col_idx, value in enumerate(data_row, start=1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    
                    # Handle Excel formulas properly
                    if isinstance(value, str) and value.startswith('='):
                        cell.value = value  # Excel formula - keep as string
                    elif isinstance(value, (int, float)):
                        cell.value = float(value)
                    elif isinstance(value, str):
                        if value.strip() == "":
                            cell.value = ""
                        else:
                            cell.value = str(value)
                    else:
                        cell.value = value
            
            wb.save(backup_file)
            print(f"Successfully saved {compare_resource_sheet} to backup file with {len(clean_data)-1} data rows")
        
        print(f"\nProcessing completed.")
        print(f"Total servers processed: {len(used_df)}")
        print(f"compareResource sheet created with No ascending sort")
                
    except Exception as e:
        print(f"Error occurred: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()