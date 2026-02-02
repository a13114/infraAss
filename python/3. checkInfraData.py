#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CSV 데이터 검증 및 Excel 보고서 생성
파일: 3. checkInfraData.py
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import sys

def check_infra_data():
    """
    인프라 CSV 데이터를 검증하고 Excel 보고서를 생성합니다.
    """
    try:
        # CSV 파일 읽기
        csv_file = "0. infra.csv"
        if not os.path.exists(csv_file):
            print(f"❌ 오류: {csv_file} 파일을 찾을 수 없습니다.")
            return False
        
        print(f"📂 {csv_file} 파일을 읽는 중...")
        df = pd.read_csv(csv_file, encoding='utf-8')
        
        # 필수 컬럼 정의
        required_columns = [
            'No', 'Hostname', 'Physical / VM', '도입시기', '운영환경/(Prod/Stg/Dev)',
            '서버모델명', 'CPU 모델명', 'OS 종류', 'OS Version', 'CPU 개수',
            'CPU당 Core수', 'Hyper Thread 여부', '사용가능 프로세스수',
            'CPU MAX(%)', 'CPU AVG(%)', 'Memory(GB)', 'Mem MAX(%)', 'Mem AVG(%)',
            '디스크 용량/(GB)', '디스크 /실 사용량(GB)', '외장 스토리지 /실 사용량(GB)', '전체 사이즈'
        ]
        
        # 검증 결과 저장
        validation_results = []
        
        print(f"\n🔍 데이터 검증 시작...")
        print(f"📋 총 {len(df)}개 행 검증 중...")
        
        # 각 행별로 검증
        for idx, row in df.iterrows():
            row_issues = []
            
            # 필수 컬럼 검증
            for col in required_columns:
                if col in df.columns:
                    value = row[col]
                    # NaN, None, 빈 문자열, 공백만 있는 문자열 체크
                    if pd.isna(value) or (isinstance(value, str) and value.strip() == ''):
                        row_issues.append(f"필수값 누락: {col}")
            
            # CPU/Memory 사용률 특별 처리
            cpu_mem_cols = ['CPU MAX(%)', 'CPU AVG(%)', 'Mem MAX(%)', 'Mem AVG(%)']
            for col in cpu_mem_cols:
                if col in df.columns:
                    value = row[col]
                    if pd.isna(value) or (isinstance(value, str) and value.strip() == ''):
                        row_issues.append(f"사용률 누락(100%로 설정): {col}")
            
            validation_results.append({
                'row_num': idx + 2,  # Excel 행 번호 (헤더 포함)
                'hostname': row.get('Hostname', 'Unknown'),
                'issues': row_issues
            })
        
        # Excel 파일 생성
        print(f"\n📊 Excel 보고서 생성 중...")
        wb = Workbook()
        ws = wb.active
        ws.title = "checkInfra"
        
        # 스타일 정의
        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")  # 노란색
        red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")     # 빨간색
        blue_fill = PatternFill(start_color="0000FF", end_color="0000FF", fill_type="solid")    # 파란색
        white_font = Font(color="FFFFFF")  # 흰색 글자
        
        # 데이터프레임을 Excel에 복사
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        
        # CPU/Memory 사용률 null 값을 100%로 변경하고 파란색으로 표시
        cpu_mem_cols = ['CPU MAX(%)', 'CPU AVG(%)', 'Mem MAX(%)', 'Mem AVG(%)']
        cpu_mem_col_indices = {}
        
        # 컬럼 인덱스 찾기
        for col_idx, col_name in enumerate(df.columns, 1):
            if col_name in cpu_mem_cols:
                cpu_mem_col_indices[col_name] = col_idx
        
        # 데이터 행 처리 (헤더 제외)
        for row_idx in range(2, len(df) + 2):
            df_row_idx = row_idx - 2
            
            # CPU/Memory 사용률 처리
            for col_name, col_idx in cpu_mem_col_indices.items():
                cell = ws.cell(row=row_idx, column=col_idx)
                original_value = df.iloc[df_row_idx][col_name]
                
                if pd.isna(original_value) or (isinstance(original_value, str) and original_value.strip() == ''):
                    cell.value = "100%"
                    cell.fill = blue_fill
                    cell.font = white_font
            
            # 필수 컬럼 누락 체크 및 노란색 표시
            for col_idx, col_name in enumerate(df.columns, 1):
                if col_name in required_columns:
                    cell = ws.cell(row=row_idx, column=col_idx)
                    original_value = df.iloc[df_row_idx][col_name]
                    
                    if pd.isna(original_value) or (isinstance(original_value, str) and original_value.strip() == ''):
                        # CPU/Memory 사용률이 아닌 경우만 노란색 (이미 파란색으로 처리된 것 제외)
                        if col_name not in cpu_mem_cols:
                            cell.fill = yellow_fill
        
        # Excel 파일 저장
        excel_file = "chkResult.xlsx"
        wb.save(excel_file)
        print(f"✅ Excel 파일 생성 완료: {excel_file}")
        
        # 검증 결과 텍스트 파일 생성
        txt_file = "chkResult.txt"
        with open(txt_file, 'w', encoding='utf-8') as f:
            f.write("=" * 80 + "\n")
            f.write("인프라 데이터 검증 결과 보고서\n")
            f.write("=" * 80 + "\n\n")
            
            # 전체 통계
            total_rows = len(df)
            rows_with_issues = len([r for r in validation_results if r['issues']])
            
            f.write(f"📊 검증 통계:\n")
            f.write(f"  - 총 서버 수: {total_rows}대\n")
            f.write(f"  - 문제가 있는 서버: {rows_with_issues}대\n")
            f.write(f"  - 정상 서버: {total_rows - rows_with_issues}대\n\n")
            
            # 문제별 통계
            issue_counts = {}
            for result in validation_results:
                for issue in result['issues']:
                    if '필수값 누락:' in issue:
                        col_name = issue.replace('필수값 누락: ', '')
                        issue_counts[f"필수값 누락 - {col_name}"] = issue_counts.get(f"필수값 누락 - {col_name}", 0) + 1
                    elif '사용률 누락' in issue:
                        col_name = issue.replace('사용률 누락(100%로 설정): ', '')
                        issue_counts[f"사용률 누락 - {col_name}"] = issue_counts.get(f"사용률 누락 - {col_name}", 0) + 1
            
            if issue_counts:
                f.write(f"🔍 문제 유형별 통계:\n")
                for issue_type, count in sorted(issue_counts.items()):
                    f.write(f"  - {issue_type}: {count}건\n")
                f.write("\n")
            
            # 상세 문제 목록
            f.write(f"📋 상세 검증 결과:\n")
            f.write("-" * 80 + "\n")
            
            for result in validation_results:
                if result['issues']:
                    f.write(f"행 {result['row_num']:3d} | {result['hostname']:<20} | 문제: {len(result['issues'])}건\n")
                    for issue in result['issues']:
                        f.write(f"      └─ {issue}\n")
                    f.write("\n")
            
            if not any(r['issues'] for r in validation_results):
                f.write("✅ 모든 데이터가 정상입니다!\n")
        
        print(f"✅ 검증 결과 파일 생성 완료: {txt_file}")
        
        # 요약 출력
        print(f"\n📊 검증 결과 요약:")
        print(f"  - 총 서버 수: {total_rows}대")
        print(f"  - 문제가 있는 서버: {rows_with_issues}대")
        print(f"  - 정상 서버: {total_rows - rows_with_issues}대")
        
        if issue_counts:
            print(f"\n🔍 주요 문제 유형:")
            for issue_type, count in sorted(issue_counts.items(), key=lambda x: x[1], reverse=True)[:5]:
                print(f"  - {issue_type}: {count}건")
        
        return True
        
    except Exception as e:
        print(f"❌ 오류 발생: {str(e)}")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("🔍 인프라 데이터 검증 시작")
    print("=" * 60)
    
    success = check_infra_data()
    
    print("\n" + "=" * 60)
    if success:
        print("✅ 3단계 완료: 데이터 검증 및 보고서 생성 성공")
        print("📁 생성된 파일:")
        print("  - chkResult.xlsx (Excel 보고서)")
        print("  - chkResult.txt (검증 결과 텍스트)")
    else:
        print("❌ 3단계 실패: 데이터 검증 실패")
    print("=" * 60)