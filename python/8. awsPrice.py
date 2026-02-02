import csv
import oracledb
import os
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from dataclasses import dataclass
from typing import Optional
import json

@dataclass
class PriceInfoVO:
    """Data class to hold EC2 pricing information"""
    INSTANCETYPE: str = ""
    OPERATINGSYSTEM: str = ""
    VCPU: str = ""
    MEMORY: str = ""
    STORAGE: str = ""
    PRICEPERUNIT_ONDemand: str = "0"
    PRICEPERUNIT_1year: str = "0"
    PRICEPERUNIT_3year: str = "0"

class SqlAwsPrice:
    """SQL queries for AWS pricing"""
    
    @staticmethod
    def get_sql_ec2_cpu_mem():
        return """
        SELECT 	SKU
            , TERMTYPE
            , UNIT 
            , PRICEPERUNIT 
            , CURRENCY 
            , LEASECONTRACTLENGTH 
            , INSTANCETYPE 
            , VCPU 
            , MEMORY 
            , STORAGE 
            , NETWORKPERFORMANCE 
            , TENANCY 
            , OPERATINGSYSTEM 
            , LICENSEMODEL		
        FROM jsonec2
        WHERE 1=1
            AND SKU = (
                SELECT SKU 
                from(
                    SELECT SKU
                    FROM jsonec2
                    WHERE 1=1
                    AND TO_NUMBER(nvl(VCPU, '0')) >= :1 
                    AND TO_NUMBER(nvl(substr(memory, 0, instr(MEMORY, ' ')), '0')) >= :2 
                    AND PREINSTALLED_S_W ='NA'
                    -- AND PREINSTALLED_S_W = 'SQL Std'   --windows의 경우 SQL 라이센스 포함 (SQL Ent, SQL Web, NA, null, SQL Std)
                    AND ProductFamily ='Compute Instance'
                    AND TENANCY= 'Shared'  --(Shared : 일반적으로 사용하는 EC2, Dedicated : Dedicated instance, Host : Dedicated Host)
                    -- AND OPERATINGSYSTEM = 'Linux' --(Windows, Linux, Red Hat Enterprise Linux with HA, SUSE, RHEL, NA, null)
                    AND OPERATINGSYSTEM = :3 --(Windows, Linux, Red Hat Enterprise Linux with HA, SUSE, RHEL, Ubuntu Pro, NA, null)
                    AND LICENSEMODEL = 'No License required'  --AND LICENSEMODEL = 'Bring your own license'
                    AND TERMTYPE = 'OnDemand'
                    AND CAPACITYSTATUS  = 'Used' 
                    AND MARKETOPTION  = 'OnDemand'  --기계 학습 워크로드를 위한 GPU 용량 예약 기능을 위해서 사용되는 값을 제외(CapacityBlock)
                    AND INSTANCETYPE NOT LIKE 't2%'   -- t2타입 제외하는 이유는 clockspeed값이 다른 것과 차이가 있어서
                    AND INSTANCETYPE NOT LIKE 't%'   -- t타입 제외
                    -- AND INSTANCETYPE NOT LIKE '%-flex%'   -- flex타입 제외
                    AND CURRENTGENERATION = 'Yes'    -- 현세대 인스턴스만 표시
                    AND PHYSICALPROCESSOR  NOT LIKE 'AWS%' -- AWS 제작 cpu는 제외
                    AND PHYSICALPROCESSOR  NOT LIKE 'AMD%'  -- AMD 제작 cpu는 제외
                    -- AND  PHYSICALPROCESSOR NOT LIKE 'Intel%' -- Intel 제작 cpu는 제외
                    ORDER BY
                    TO_NUMBER(PRICEPERUNIT) ASC --비용이 작게 소요되는 순으로 정렬
                    -- , TO_NUMBER(nvl(VCPU, '0')) ASC
                    -- ,  TO_NUMBER(nvl(substr(memory, 0, instr(MEMORY, ' ')), '0')) ASC
                    , TO_NUMBER(nvl(VCPU, '0')) DESC
                    ,  TO_NUMBER(nvl(substr(memory, 0, instr(MEMORY, ' ')), '0')) DESC
                    ,  TO_NUMBER(nvl(substr(clockspeed, 0, instr(clockspeed, ' ')), '0')) desc --clockspeed가 빠른 순(속도가 빠른 순)
                    ) WHERE rownum = 1
                )
            AND UNIT = 'Hrs'
            AND (PURCHASEOPTION = 'No Upfront' OR PURCHASEOPTION IS NULL)
            AND (OFFERINGCLASS = 'standard' OR OFFERINGCLASS IS NULL) --standard는 standard RI, convertible RI
        """

def load_db_config(config_file="db_config.json"):
    """Load database configuration from JSON file"""
    try:
        with open(config_file, 'r', encoding='utf-8') as f:
            config = json.load(f)
        return config['database']
    except FileNotFoundError:
        print(f"❌ 설정 파일을 찾을 수 없습니다: {config_file}")
        print("기본 설정 파일을 생성합니다...")
        
        # Create default config file
        default_config = {
            "database": {
                "url": "localhost:1521/sample_db",
                "username": "sample_user", 
                "password": "sample_password"
            }
        }
        
        with open(config_file, 'w', encoding='utf-8') as f:
            json.dump(default_config, f, indent=4, ensure_ascii=False)
        
        print(f"✅ 기본 설정 파일이 생성되었습니다: {config_file}")
        print("설정 파일을 수정한 후 다시 실행해주세요.")
        return None
    except Exception as e:
        print(f"❌ 설정 파일 읽기 오류: {e}")
        return None

def process_pricing_scenario(cursor, sql_query, df, scenario_name, cpu_col, mem_col):
    """Process pricing for a specific scenario (spec/max/avg) - all scenarios include basic info"""
    scenario_data = []
    
    # Sort input dataframe by No in ascending order first
    df_sorted = df.sort_values('No', ascending=True).reset_index(drop=True)
    
    # All scenarios now include basic info (No, Hostname, asisOS, awsOS)
    header = [
        "No", "Hostname", "asisOS", "awsOS", f"{scenario_name}Cpu", f"{scenario_name}Mem", "", "ec2Type", "vcpu", "mem",
        "H_ondemand", "H_1yRI", "H_3yRI", "M_ondemand", "M_1yRI", "M_3yRI", 
        "Y_ondemand", "Y_1yRI", "Y_3yRI"
    ]
    scenario_data.append(header)
    
    # Process each row from Excel (now sorted)
    for index, row in df_sorted.iterrows():
        # Extract data from Excel row
        no = row.get('No', index + 1)  # No 값 추가
        hostname = row['Hostname']
        asis_os = row.get('asisOS', '')
        aws_os = row.get('awsOS', '')  # usedResource 탭의 awsOS 값을 그대로 사용
        
        # awsOS가 비어있는 경우에만 매핑 (일반적으로는 이미 채워져 있어야 함)
        if pd.isna(aws_os) or aws_os == '':
            print(f"Warning: {hostname}의 awsOS가 비어있습니다. 기본값 'Linux' 사용")
            aws_os = 'Linux'
        
        # Skip rows with missing required data
        if pd.isna(row[cpu_col]) or pd.isna(row[mem_col]):
            print(f"Skipping row {index}: Missing {scenario_name} CPU/Memory data (Hostname: {hostname})")
            continue
        
        try:
            cpu_value = float(row[cpu_col])
            mem_value = float(row[mem_col])
            
            # Validate values are finite and positive
            if not np.isfinite(cpu_value) or not np.isfinite(mem_value) or cpu_value < 0 or mem_value < 0:
                print(f"Skipping row {index}: Invalid {scenario_name} CPU/Memory values (Hostname: {hostname})")
                continue
                
        except (ValueError, TypeError):
            print(f"Skipping row {index}: Cannot convert {scenario_name} CPU/Memory to numbers (Hostname: {hostname})")
            continue
        
        print(f"Processing {scenario_name}: {hostname} - CPU: {cpu_value}, MEM: {mem_value}, OS: {asis_os} -> {aws_os}")
        
        price_info = PriceInfoVO()
        
        # Execute query with parameters
        cursor.execute(sql_query, [cpu_value, mem_value, aws_os])
        
        # Process query results (ondemand, 1yri, 3yri)
        for db_row in cursor:
            price_info.INSTANCETYPE = db_row[6] or ""
            price_info.OPERATINGSYSTEM = db_row[12] or ""
            price_info.VCPU = db_row[7] or ""
            price_info.MEMORY = db_row[8] or ""
            price_info.STORAGE = db_row[9] or ""
            
            term_type = db_row[1]
            lease_length = db_row[5]
            price_per_unit = db_row[3] or "0"
            
            if term_type == "OnDemand":
                price_info.PRICEPERUNIT_ONDemand = price_per_unit
            else:
                if lease_length == "1yr":
                    price_info.PRICEPERUNIT_1year = price_per_unit
                elif lease_length == "3yr":
                    price_info.PRICEPERUNIT_3year = price_per_unit
        
        # Build output row - all scenarios now include basic info
        output_row = [
            int(no) if pd.notna(no) else index + 1,  # No
            str(hostname) if hostname else "",
            str(asis_os) if pd.notna(asis_os) else "",
            str(aws_os) if aws_os else "",
            float(cpu_value),
            float(mem_value),
            "",  # Empty column
            str(price_info.INSTANCETYPE) if price_info.INSTANCETYPE else "",
            str(price_info.VCPU) if price_info.VCPU else "",
            str(price_info.MEMORY) if price_info.MEMORY else ""
        ]
        
        # Add formatted pricing (hourly) - 시간당 가격은 직접 값 입력
        try:
            ondemand_price = float(price_info.PRICEPERUNIT_ONDemand) if price_info.PRICEPERUNIT_ONDemand else 0.0
            year1_price = float(price_info.PRICEPERUNIT_1year) if price_info.PRICEPERUNIT_1year else 0.0
            year3_price = float(price_info.PRICEPERUNIT_3year) if price_info.PRICEPERUNIT_3year else 0.0
        except (ValueError, TypeError):
            ondemand_price = 0.0
            year1_price = 0.0
            year3_price = 0.0
        
        # Ensure finite values
        ondemand_price = ondemand_price if np.isfinite(ondemand_price) else 0.0
        year1_price = year1_price if np.isfinite(year1_price) else 0.0
        year3_price = year3_price if np.isfinite(year3_price) else 0.0
        
        output_row.extend([
            float(round(ondemand_price, 5)),
            float(round(year1_price, 5)),
            float(round(year3_price, 5))
        ])
        
        # Add monthly and yearly pricing using Excel formulas
        current_row = len(scenario_data) + 1  # 현재 행 번호 (헤더 포함)
        
        # Monthly formulas (730 hours)
        monthly_formulas = [
            f"=K{current_row}*730",  # M_ondemand = H_ondemand * 730
            f"=L{current_row}*730",  # M_1yRI = H_1yRI * 730
            f"=M{current_row}*730"   # M_3yRI = H_3yRI * 730
        ]
        output_row.extend(monthly_formulas)
        
        # Yearly formulas (monthly * 12)
        yearly_formulas = [
            f"=N{current_row}*12",   # Y_ondemand = M_ondemand * 12
            f"=O{current_row}*12",   # Y_1yRI = M_1yRI * 12
            f"=P{current_row}*12"    # Y_3yRI = M_3yRI * 12
        ]
        output_row.extend(yearly_formulas)
        
        # Add row to result data
        scenario_data.append(output_row)
    
    return scenario_data

def main():
    """Main function to process EC2 pricing with Excel data for three scenarios"""
    
    # Load database configuration from file
    db_config = load_db_config()
    if db_config is None:
        return  # Exit if config loading failed
    
    url = db_config['url']
    username = db_config['username']
    password = db_config['password']
    
    print(f"📊 데이터베이스 연결 정보:")
    print(f"  - URL: {url}")
    print(f"  - Username: {username}")
    print(f"  - Password: {'*' * len(password)}")
    
    # File paths
    excel_file = "chkResult.xlsx"
    input_sheet_name = "usedResource"
    backup_file = "chkResult_awsPrice_backup.xlsx"
    
    connection = None
    cursor = None
    
    try:
        # Read Excel file
        print(f"Reading Excel file: {excel_file}, Sheet: {input_sheet_name}")
        df = pd.read_excel(excel_file, sheet_name=input_sheet_name)
        print(f"Loaded {len(df)} rows from Excel file")
        
        # Establish database connection
        # Try thick mode first for better compatibility
        try:
            oracledb.init_oracle_client()
            print("Using thick mode")
        except:
            print("Using thin mode (thick mode not available)")
        
        connection = oracledb.connect(user=username, password=password, dsn=url)
        cursor = connection.cursor()
        
        # Prepare SQL statement
        sql_query = SqlAwsPrice.get_sql_ec2_cpu_mem()
        
        # Process three scenarios and save to separate sheets
        print("\n=== Processing SPEC scenario (specCpu, specMem) ===")
        spec_data = process_pricing_scenario(cursor, sql_query, df, "spec", "specCpu", "specMem")
        
        print("\n=== Processing MAX scenario (maxCpu, maxMem) ===")
        max_data = process_pricing_scenario(cursor, sql_query, df, "max", "maxCpu", "maxMem")
        
        print("\n=== Processing AVG scenario (avgCpu, avgMem) ===")
        avg_data = process_pricing_scenario(cursor, sql_query, df, "avg", "avgCpu", "avgMem")
        
        # Save each scenario to separate Excel sheets
        scenarios = [
            ("awsPrice(spec)", spec_data),
            ("awsPrice(max)", max_data),
            ("awsPrice(avg)", avg_data)
        ]
        
        for sheet_name, scenario_data in scenarios:
            print(f"\nWriting {sheet_name} to Excel file: {excel_file}")
            
            # Create completely clean data
            clean_data = []
            for row in scenario_data:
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
                        # Convert to string - keep Excel formulas as is
                        cell_str = str(cell).strip()
                        clean_row.append(cell_str)
                clean_data.append(clean_row)
            
            # Create DataFrame with explicit column names
            max_cols = max(len(row) for row in clean_data) if clean_data else 0
            column_names = [f"Col_{i+1}" for i in range(max_cols)]
            
            # Pad rows to have same length
            for row in clean_data:
                while len(row) < max_cols:
                    row.append("")
            
            result_df = pd.DataFrame(clean_data, columns=column_names)
            
            # Save to Excel with proper formula handling
            try:
                # Use openpyxl directly for better formula support
                from openpyxl import load_workbook, Workbook
                
                # Try to load existing workbook or create new one
                try:
                    wb = load_workbook(excel_file)
                except FileNotFoundError:
                    wb = Workbook()
                    # Remove default sheet
                    if 'Sheet' in wb.sheetnames:
                        wb.remove(wb['Sheet'])
                
                # Remove existing sheet if it exists
                if sheet_name in wb.sheetnames:
                    wb.remove(wb[sheet_name])
                
                # Create new sheet
                ws = wb.create_sheet(sheet_name)
                
                # Write data with proper Excel formula support
                for row_idx, data_row in enumerate(clean_data, start=1):
                    for col_idx, value in enumerate(data_row, start=1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        
                        # Handle Excel formulas properly
                        if isinstance(value, str) and value.startswith('='):
                            cell.value = value  # Excel formula - keep as string
                        elif isinstance(value, (int, float)):
                            cell.value = float(value)  # Numeric value
                        elif isinstance(value, str):
                            if value.strip() == "":
                                cell.value = ""
                            else:
                                cell.value = str(value)
                        else:
                            cell.value = value
                
                wb.save(excel_file)
                print(f"Successfully saved {sheet_name} with {len(scenario_data)-1} data rows")
                
            except PermissionError:
                # If file is locked, save to backup file
                backup_name = f"chkResult_{sheet_name.replace('(', '_').replace(')', '')}_backup.xlsx"
                print(f"Original file is locked. Saving to backup file: {backup_name}")
                
                wb = Workbook()
                ws = wb.active
                ws.title = sheet_name
                
                # Write data with Excel formula support
                for row_idx, data_row in enumerate(clean_data, start=1):
                    for col_idx, value in enumerate(data_row, start=1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        
                        # Handle Excel formulas properly
                        if isinstance(value, str) and value.startswith('='):
                            cell.value = value  # Excel formula
                        elif isinstance(value, (int, float)):
                            cell.value = float(value)
                        elif isinstance(value, str):
                            if value.strip() == "":
                                cell.value = ""
                            else:
                                cell.value = str(value)
                        else:
                            cell.value = value
                
                wb.save(backup_name)
                print(f"Successfully saved {sheet_name} to backup file with {len(scenario_data)-1} data rows")
        
        print(f"\nProcessing completed. All scenarios saved to separate sheets.")
        print(f"Total scenarios processed: SPEC, MAX, AVG")
        print(f"Total servers processed: {len(df)}")
                
    except Exception as e:
        print(f"Error occurred: {e}")
        import traceback
        traceback.print_exc()
        
    finally:
        # Clean up resources
        if cursor:
            cursor.close()
        if connection:
            connection.close()

if __name__ == "__main__":
    main()