#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
전체 자원 사용량 분석 및 Excel 보고서 생성
파일: 7. usedResource.py
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import os
import sys

def used_resource_analysis():
    """
    전체 자원 사용량을 분석하여 Excel에 결과를 정리합니다.
    """
    try:
        # Excel 파일 읽기
        excel_file = "chkResult.xlsx"
        if not os.path.exists(excel_file):
            print(f"❌ 오류: {excel_file} 파일을 찾을 수 없습니다.")
            return False
        
        print(f"📂 {excel_file} 파일을 읽는 중...")
        
        # checkInfra 시트에서 데이터 읽기
        df = pd.read_excel(excel_file, sheet_name='checkInfra')
        
        print(f"🔍 전체 자원 사용량 분석 시작...")
        print(f"📋 총 {len(df)}개 서버 분석 중...")
        
        # 전체 자원 사용량 분석 데이터 생성
        resource_data = []
        
        for idx, row in df.iterrows():
            no = row.get('No', idx + 1)  # No 값 추가
            hostname = row.get('Hostname', '')
            asis_os = row.get('OS 종류', '')
            process_count = row.get('사용가능 프로세스수', 0)
            memory_gb = row.get('Memory(GB)', 0)
            cpu_max = row.get('CPU MAX(%)', '0%')
            cpu_avg = row.get('CPU AVG(%)', '0%')
            mem_max = row.get('Mem MAX(%)', '0%')
            mem_avg = row.get('Mem AVG(%)', '0%')
            local_storage = row.get('디스크 /실 사용량(GB)', 0)
            ext_storage = row.get('외장 스토리지 /실 사용량(GB)', 0)
            
            # AWS OS 매핑 함수
            def map_aws_os(asis_os):
                if pd.isna(asis_os):
                    return 'Linux'
                asis_os_str = str(asis_os).strip()
                if 'RHEL' in asis_os_str:
                    return 'RHEL'
                elif 'Windows' in asis_os_str:
                    return 'Windows'
                elif 'SUSE' in asis_os_str:
                    return 'SUSE'
                elif 'Ubuntu Pro' in asis_os_str:
                    return 'Ubuntu Pro'
                elif 'Red Hat Enterprise Linux with HA' in asis_os_str:
                    return 'Red Hat Enterprise Linux with HA'
                else:
                    return 'Linux'
            
            aws_os = map_aws_os(asis_os)
            
            # 퍼센트 문자열을 숫자로 변환  
            # 퍼센트 문자열을 숫자로 변환
            def parse_percentage(value):
                if pd.isna(value):
                    return 0.0
                if isinstance(value, str):
                    return float(value.replace('%', '')) / 100.0
                return float(value) / 100.0 if value > 1 else float(value)
            
            # 숫자로 변환
            def parse_number(value):
                if pd.isna(value):
                    return 0.0
                if isinstance(value, str):
                    try:
                        return float(value)
                    except:
                        return 0.0
                return float(value)
            
            spec_cpu = parse_number(process_count)
            spec_mem = parse_number(memory_gb)
            cpu_max_ratio = parse_percentage(cpu_max)
            cpu_avg_ratio = parse_percentage(cpu_avg)
            mem_max_ratio = parse_percentage(mem_max)
            mem_avg_ratio = parse_percentage(mem_avg)
            loc_storage = parse_number(local_storage)
            ext_storage_val = parse_number(ext_storage)
            
            # 계산
            max_cpu = spec_cpu * cpu_max_ratio
            max_mem = spec_mem * mem_max_ratio
            avg_cpu = spec_cpu * cpu_avg_ratio
            avg_mem = spec_mem * mem_avg_ratio
            
            resource_data.append({
                'No': no,
                'Hostname': hostname,
                'asisOS': asis_os,
                'awsOS': aws_os,
                'specCpu': spec_cpu,
                'specMem': spec_mem,
                'maxCpu': max_cpu,
                'maxMem': max_mem,
                'avgCpu': avg_cpu,
                'avgMem': avg_mem,
                'locStorage': loc_storage,
                'extStorage': ext_storage_val
            })
        
        # DataFrame 생성 및 No 오름차순 정렬
        resource_df = pd.DataFrame(resource_data)
        resource_df = resource_df.sort_values('No', ascending=True).reset_index(drop=True)
        
        print(f"📊 전체 자원 사용량 분석 완료. No 오름차순 정렬됨")
        
        # Excel 파일에 새 시트 추가
        wb = load_workbook(excel_file)
        
        # usedResource 시트가 이미 있으면 삭제
        if 'usedResource' in wb.sheetnames:
            wb.remove(wb['usedResource'])
        
        # 새 usedResource 시트 생성
        ws = wb.create_sheet('usedResource')
        
        # 헤더 추가
        headers = ['No', 'Hostname', 'asisOS', 'awsOS', 'specCpu', 'specMem', 
                  'maxCpu', 'maxMem', 'avgCpu', 'avgMem', 'conCpu', 'conMem', 'locStorage', 'extStorage']
        
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')
        
        # 데이터 추가 (Python에서 직접 계산한 값 사용)
        for row_idx, (_, row_data) in enumerate(resource_df.iterrows(), 2):
            # No
            ws.cell(row=row_idx, column=1, value=row_data['No'])
            
            # Hostname
            ws.cell(row=row_idx, column=2, value=row_data['Hostname'])
            
            # asisOS
            ws.cell(row=row_idx, column=3, value=row_data['asisOS'])
            
            # awsOS (Python에서 직접 계산한 값 사용)
            ws.cell(row=row_idx, column=4, value=row_data['awsOS'])
            
            # specCpu (사용가능 프로세스수)
            ws.cell(row=row_idx, column=5, value=row_data['specCpu'])
            
            # specMem (Memory(GB))
            ws.cell(row=row_idx, column=6, value=row_data['specMem'])
            
            # 직접 계산된 값들 사용
            ws.cell(row=row_idx, column=7, value=row_data['maxCpu'])
            ws.cell(row=row_idx, column=8, value=row_data['maxMem'])
            ws.cell(row=row_idx, column=9, value=row_data['avgCpu'])
            ws.cell(row=row_idx, column=10, value=row_data['avgMem'])
            
            # conCpu: CEILING 함수로 maxCpu를 0.25의 배수로 올림
            ws.cell(row=row_idx, column=11, value=f"=CEILING(G{row_idx},0.25)")
            
            # conMem: CEILING 함수로 maxMem을 0.25의 배수로 올림
            ws.cell(row=row_idx, column=12, value=f"=CEILING(H{row_idx},0.25)")
            
            ws.cell(row=row_idx, column=13, value=row_data['locStorage'])
            ws.cell(row=row_idx, column=14, value=row_data['extStorage'])
        
        # 컬럼 너비 자동 조정
        for col_idx in range(1, len(headers) + 1):
            column_letter = get_column_letter(col_idx)
            ws.column_dimensions[column_letter].width = 12
        
        # Excel 파일 저장
        wb.save(excel_file)
        print(f"✅ 전체 자원 사용량 분석 결과가 '{excel_file}'의 'usedResource' 시트에 저장되었습니다.")
        
        # 분석 결과 요약 출력
        print(f"\n📊 전체 자원 사용량 분석 결과 요약:")
        print(f"  - 분석 대상 서버: {len(resource_df)}대")
        
        # OS별 서버 수 통계
        print(f"\n🖥️  OS별 서버 현황:")
        os_counts = resource_df['awsOS'].value_counts()
        for os_type, count in os_counts.items():
            print(f"  - {os_type}: {count}대")
        
        # 전체 자원 통계
        total_spec_cpu = resource_df['specCpu'].sum()
        total_spec_mem = resource_df['specMem'].sum()
        total_max_cpu = resource_df['maxCpu'].sum()
        total_max_mem = resource_df['maxMem'].sum()
        total_avg_cpu = resource_df['avgCpu'].sum()
        total_avg_mem = resource_df['avgMem'].sum()
        total_loc_storage = resource_df['locStorage'].sum()
        total_ext_storage = resource_df['extStorage'].sum()
        
        print(f"\n📈 전체 자원 통계:")
        print(f"  CPU:")
        print(f"    - 총 할당 프로세스: {total_spec_cpu:.1f}")
        print(f"    - 최대 사용 프로세스: {total_max_cpu:.1f}")
        print(f"    - 평균 사용 프로세스: {total_avg_cpu:.1f}")
        print(f"    - CPU 최대 사용률: {(total_max_cpu/total_spec_cpu)*100:.1f}%")
        print(f"    - CPU 평균 사용률: {(total_avg_cpu/total_spec_cpu)*100:.1f}%")
        
        print(f"  메모리:")
        print(f"    - 총 할당 메모리: {total_spec_mem:.1f}GB")
        print(f"    - 최대 사용 메모리: {total_max_mem:.1f}GB")
        print(f"    - 평균 사용 메모리: {total_avg_mem:.1f}GB")
        print(f"    - 메모리 최대 사용률: {(total_max_mem/total_spec_mem)*100:.1f}%")
        print(f"    - 메모리 평균 사용률: {(total_avg_mem/total_spec_mem)*100:.1f}%")
        
        print(f"  스토리지:")
        print(f"    - 로컬 스토리지 사용량: {total_loc_storage:.1f}GB")
        print(f"    - 외장 스토리지 사용량: {total_ext_storage:.1f}GB")
        print(f"    - 총 스토리지 사용량: {total_loc_storage + total_ext_storage:.1f}GB")
        
        # 상위 자원 사용 서버
        print(f"\n🔝 최대 CPU 사용량 상위 5개 서버:")
        top_cpu = resource_df.nlargest(5, 'maxCpu')
        for idx, row in top_cpu.iterrows():
            print(f"  - {row['Hostname']:<20} | 최대 CPU: {row['maxCpu']:.2f} | 할당: {row['specCpu']:.1f}")
        
        print(f"\n🔝 최대 메모리 사용량 상위 5개 서버:")
        top_mem = resource_df.nlargest(5, 'maxMem')
        for idx, row in top_mem.iterrows():
            print(f"  - {row['Hostname']:<20} | 최대 메모리: {row['maxMem']:.1f}GB | 할당: {row['specMem']:.1f}GB")
        
        return True
        
    except Exception as e:
        print(f"❌ 오류 발생: {str(e)}")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("📊 전체 자원 사용량 분석 시작")
    print("=" * 60)
    
    success = used_resource_analysis()
    
    print("\n" + "=" * 60)
    if success:
        print("✅ 7단계 완료: 전체 자원 사용량 분석 성공")
    else:
        print("❌ 7단계 실패: 전체 자원 사용량 분석 실패")
    print("=" * 60)