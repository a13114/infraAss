#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CPU 사용량 분석 및 Excel 보고서 생성
파일: 4. cpuAnaly.py
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import os
import sys

def cpu_analysis():
    """
    CPU 사용량을 분석하여 Excel에 결과를 정리합니다.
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
        
        print(f"🔍 CPU 분석 시작...")
        print(f"📋 총 {len(df)}개 서버 분석 중...")
        
        # CPU 분석 데이터 생성
        cpu_data = []
        
        for idx, row in df.iterrows():
            hostname = row.get('Hostname', '')
            process_count = row.get('사용가능 프로세스수', 0)
            cpu_max = row.get('CPU MAX(%)', '0%')
            cpu_avg = row.get('CPU AVG(%)', '0%')
            
            # 퍼센트 문자열을 숫자로 변환
            def parse_percentage(value):
                if pd.isna(value):
                    return 0.0
                if isinstance(value, str):
                    return float(value.replace('%', '')) / 100.0
                return float(value) / 100.0 if value > 1 else float(value)
            
            # 프로세스수를 숫자로 변환
            def parse_number(value):
                if pd.isna(value):
                    return 0.0
                if isinstance(value, str):
                    try:
                        return float(value)
                    except:
                        return 0.0
                return float(value)
            
            cpu_max_ratio = parse_percentage(cpu_max)
            cpu_avg_ratio = parse_percentage(cpu_avg)
            allocation = parse_number(process_count)
            
            # 계산
            max_process = allocation * cpu_max_ratio
            avg_process = allocation * cpu_avg_ratio
            idle_resource = allocation - max_process
            
            cpu_data.append({
                'Hostname': hostname,
                '프로세스수': allocation,
                'CPU MAX(%)': cpu_max,
                'CPU AVG(%)': cpu_avg,
                '할당량': allocation,
                'max프로세스수': max_process,
                'avg프로세스수': avg_process,
                '유휴자원': idle_resource
            })
        
        # DataFrame 생성 및 유휴자원 기준 내림차순 정렬
        cpu_df = pd.DataFrame(cpu_data)
        cpu_df = cpu_df.sort_values('유휴자원', ascending=False).reset_index(drop=True)
        
        print(f"📊 CPU 분석 완료. 유휴자원 기준 정렬됨")
        
        # Excel 파일에 새 시트 추가
        wb = load_workbook(excel_file)
        
        # cpu 시트가 이미 있으면 삭제
        if 'cpu' in wb.sheetnames:
            wb.remove(wb['cpu'])
        
        # 새 cpu 시트 생성
        ws = wb.create_sheet('cpu')
        
        # 헤더 추가
        headers = ['Hostname', '프로세스수', 'CPU MAX(%)', 'CPU AVG(%)', 
                  '할당량', 'max프로세스수', 'avg프로세스수', '유휴자원']
        
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')
        
        # 데이터 추가 (Excel 수식 사용)
        for row_idx, (_, row_data) in enumerate(cpu_df.iterrows(), 2):
            # Hostname
            ws.cell(row=row_idx, column=1, value=row_data['Hostname'])
            
            # 프로세스수
            ws.cell(row=row_idx, column=2, value=row_data['프로세스수'])
            
            # CPU MAX(%)
            ws.cell(row=row_idx, column=3, value=row_data['CPU MAX(%)'])
            
            # CPU AVG(%)
            ws.cell(row=row_idx, column=4, value=row_data['CPU AVG(%)'])
            
            # 할당량 (=프로세스수)
            ws.cell(row=row_idx, column=5, value=f"=B{row_idx}")
            
            # max프로세스수 (=프로세스수 * CPU MAX(%))
            # CPU MAX(%)가 퍼센트 형태인 경우를 고려
            ws.cell(row=row_idx, column=6, value=f"=B{row_idx}*IF(ISNUMBER(C{row_idx}),C{row_idx},VALUE(SUBSTITUTE(C{row_idx},\"%\",\"\"))/100)")
            
            # avg프로세스수 (=프로세스수 * CPU AVG(%))
            ws.cell(row=row_idx, column=7, value=f"=B{row_idx}*IF(ISNUMBER(D{row_idx}),D{row_idx},VALUE(SUBSTITUTE(D{row_idx},\"%\",\"\"))/100)")
            
            # 유휴자원 (=할당량 - max프로세스수)
            ws.cell(row=row_idx, column=8, value=f"=E{row_idx}-F{row_idx}")
        
        # 컬럼 너비 자동 조정
        for col_idx in range(1, len(headers) + 1):
            column_letter = get_column_letter(col_idx)
            ws.column_dimensions[column_letter].width = 15
        
        # 필터 적용
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(cpu_df) + 1}"
        
        # Excel 파일 저장
        wb.save(excel_file)
        print(f"✅ CPU 분석 결과가 '{excel_file}'의 'cpu' 시트에 저장되었습니다.")
        
        # 분석 결과 요약 출력
        print(f"\n📊 CPU 분석 결과 요약:")
        print(f"  - 분석 대상 서버: {len(cpu_df)}대")
        
        # 상위 5개 유휴자원 서버
        print(f"\n🔝 유휴자원 상위 5개 서버:")
        top_5 = cpu_df.head(5)
        for idx, row in top_5.iterrows():
            print(f"  {idx+1}. {row['Hostname']:<20} | 유휴자원: {row['유휴자원']:.2f} | 할당량: {row['할당량']}")
        
        # 유휴자원이 음수인 서버 (과부하 서버)
        overloaded = cpu_df[cpu_df['유휴자원'] < 0]
        if len(overloaded) > 0:
            print(f"\n⚠️  과부하 서버 ({len(overloaded)}대):")
            for idx, row in overloaded.iterrows():
                print(f"  - {row['Hostname']:<20} | 유휴자원: {row['유휴자원']:.2f} | CPU MAX: {row['CPU MAX(%)']}")
        else:
            print(f"\n✅ 과부하 서버 없음")
        
        return True
        
    except Exception as e:
        print(f"❌ 오류 발생: {str(e)}")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("🖥️  CPU 사용량 분석 시작")
    print("=" * 60)
    
    success = cpu_analysis()
    
    print("\n" + "=" * 60)
    if success:
        print("✅ 4단계 완료: CPU 분석 성공")
    else:
        print("❌ 4단계 실패: CPU 분석 실패")
    print("=" * 60)