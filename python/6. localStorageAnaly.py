#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
로컬 스토리지 사용량 분석 및 Excel 보고서 생성
파일: 6. localStorageAnaly.py
"""

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import os
import sys

def local_storage_analysis():
    """
    로컬 스토리지 사용량을 분석하여 Excel에 결과를 정리합니다.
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
        
        print(f"🔍 로컬 스토리지 분석 시작...")
        print(f"📋 총 {len(df)}개 서버 분석 중...")
        
        # 로컬 스토리지 분석 데이터 생성
        storage_data = []
        
        for idx, row in df.iterrows():
            hostname = row.get('Hostname', '')
            disk_capacity = row.get('디스크 용량/(GB)', 0)
            disk_used = row.get('디스크 /실 사용량(GB)', 0)
            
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
            
            allocation = parse_number(disk_capacity)
            usage = parse_number(disk_used)
            idle_resource = allocation - usage
            
            storage_data.append({
                'Hostname': hostname,
                '할당량': allocation,
                '사용량': usage,
                '유휴자원': idle_resource
            })
        
        # DataFrame 생성 및 유휴자원 기준 내림차순 정렬
        storage_df = pd.DataFrame(storage_data)
        storage_df = storage_df.sort_values('유휴자원', ascending=False).reset_index(drop=True)
        
        print(f"📊 로컬 스토리지 분석 완료. 유휴자원 기준 정렬됨")
        
        # Excel 파일에 새 시트 추가
        wb = load_workbook(excel_file)
        
        # localStorage 시트가 이미 있으면 삭제
        if 'localStorage' in wb.sheetnames:
            wb.remove(wb['localStorage'])
        
        # 새 localStorage 시트 생성
        ws = wb.create_sheet('localStorage')
        
        # 헤더 추가
        headers = ['Hostname', '할당량', '사용량', '유휴자원']
        
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')
        
        # 데이터 추가 (Excel 수식 사용)
        for row_idx, (_, row_data) in enumerate(storage_df.iterrows(), 2):
            # Hostname
            ws.cell(row=row_idx, column=1, value=row_data['Hostname'])
            
            # 할당량 (checkInfra 시트에서 참조)
            ws.cell(row=row_idx, column=2, value=row_data['할당량'])
            
            # 사용량 (checkInfra 시트에서 참조)
            ws.cell(row=row_idx, column=3, value=row_data['사용량'])
            
            # 유휴자원 (=할당량 - 사용량)
            ws.cell(row=row_idx, column=4, value=f"=B{row_idx}-C{row_idx}")
        
        # 컬럼 너비 자동 조정
        for col_idx in range(1, len(headers) + 1):
            column_letter = get_column_letter(col_idx)
            ws.column_dimensions[column_letter].width = 15
        
        # 필터 적용
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(storage_df) + 1}"
        
        # Excel 파일 저장
        wb.save(excel_file)
        print(f"✅ 로컬 스토리지 분석 결과가 '{excel_file}'의 'localStorage' 시트에 저장되었습니다.")
        
        # 분석 결과 요약 출력
        print(f"\n📊 로컬 스토리지 분석 결과 요약:")
        print(f"  - 분석 대상 서버: {len(storage_df)}대")
        
        # 상위 5개 유휴자원 서버
        print(f"\n🔝 유휴자원 상위 5개 서버:")
        top_5 = storage_df.head(5)
        for idx, row in top_5.iterrows():
            print(f"  {idx+1}. {row['Hostname']:<20} | 유휴자원: {row['유휴자원']:.1f}GB | 할당량: {row['할당량']:.1f}GB")
        
        # 유휴자원이 음수인 서버 (과부하 서버)
        overloaded = storage_df[storage_df['유휴자원'] < 0]
        if len(overloaded) > 0:
            print(f"\n⚠️  스토리지 과부하 서버 ({len(overloaded)}대):")
            for idx, row in overloaded.iterrows():
                print(f"  - {row['Hostname']:<20} | 유휴자원: {row['유휴자원']:.1f}GB | 사용률: {(row['사용량']/row['할당량']*100):.1f}%")
        else:
            print(f"\n✅ 스토리지 과부하 서버 없음")
        
        # 총 스토리지 통계
        total_allocated = storage_df['할당량'].sum()
        total_used = storage_df['사용량'].sum()
        total_idle = storage_df['유휴자원'].sum()
        
        print(f"\n📈 전체 로컬 스토리지 통계:")
        print(f"  - 총 할당 용량: {total_allocated:.1f}GB")
        print(f"  - 총 사용 용량: {total_used:.1f}GB")
        print(f"  - 총 유휴 용량: {total_idle:.1f}GB")
        print(f"  - 전체 사용률: {(total_used/total_allocated)*100:.1f}%")
        
        # 사용률 구간별 서버 수
        usage_ranges = {
            '0-25%': 0,
            '26-50%': 0,
            '51-75%': 0,
            '76-100%': 0
        }
        
        for _, row in storage_df.iterrows():
            if row['할당량'] > 0:
                usage_rate = (row['사용량'] / row['할당량']) * 100
                if usage_rate <= 25:
                    usage_ranges['0-25%'] += 1
                elif usage_rate <= 50:
                    usage_ranges['26-50%'] += 1
                elif usage_rate <= 75:
                    usage_ranges['51-75%'] += 1
                else:
                    usage_ranges['76-100%'] += 1
        
        print(f"\n📊 사용률 구간별 서버 분포:")
        for range_name, count in usage_ranges.items():
            print(f"  - {range_name}: {count}대")
        
        return True
        
    except Exception as e:
        print(f"❌ 오류 발생: {str(e)}")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("💽 로컬 스토리지 사용량 분석 시작")
    print("=" * 60)
    
    success = local_storage_analysis()
    
    print("\n" + "=" * 60)
    if success:
        print("✅ 6단계 완료: 로컬 스토리지 분석 성공")
    else:
        print("❌ 6단계 실패: 로컬 스토리지 분석 실패")
    print("=" * 60)