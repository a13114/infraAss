#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CSV 파일 읽기 및 기본 정보 출력
파일: 2. readInfra.py
"""

import pandas as pd
import os
import sys

def read_infra_csv():
    """
    0. infra.csv 파일을 읽어서 기본 정보를 출력합니다.
    """
    try:
        # CSV 파일 경로
        csv_file = "0. infra.csv"
        
        # 파일 존재 확인
        if not os.path.exists(csv_file):
            print(f"❌ 오류: {csv_file} 파일을 찾을 수 없습니다.")
            return False
        
        # CSV 파일 읽기
        print(f"📂 {csv_file} 파일을 읽는 중...")
        df = pd.read_csv(csv_file, encoding='utf-8')
        
        # 기본 정보 출력
        print(f"\n✅ CSV 파일 읽기 완료!")
        print(f"📊 총 서버 수: {len(df)}대")
        print(f"📋 컬럼 수: {len(df.columns)}개")
        
        # 컬럼 목록 출력
        print(f"\n📝 컬럼 목록:")
        for i, col in enumerate(df.columns, 1):
            print(f"  {i:2d}. {col}")
        
        # 계열사별 서버 수
        print(f"\n🏢 계열사별 서버 현황:")
        company_counts = df['계열사'].value_counts()
        for company, count in company_counts.items():
            print(f"  - {company}: {count}대")
        
        # 운영환경별 서버 수
        print(f"\n🖥️ 운영환경별 서버 현황:")
        env_counts = df['운영환경/(Prod/Stg/Dev)'].value_counts()
        for env, count in env_counts.items():
            print(f"  - {env}: {count}대")
        
        # Physical/VM 구분
        print(f"\n💻 서버 형태별 현황:")
        type_counts = df['Physical / VM'].value_counts()
        for server_type, count in type_counts.items():
            print(f"  - {server_type}: {count}대")
        
        # 데이터 샘플 출력 (첫 3행)
        print(f"\n📋 데이터 샘플 (첫 3행):")
        print(df.head(3).to_string(index=False))
        
        return True
        
    except Exception as e:
        print(f"❌ 오류 발생: {str(e)}")
        return False

if __name__ == "__main__":
    print("=" * 60)
    print("🚀 인프라 CSV 파일 읽기 시작")
    print("=" * 60)
    
    success = read_infra_csv()
    
    print("\n" + "=" * 60)
    if success:
        print("✅ 2단계 완료: CSV 파일 읽기 성공")
    else:
        print("❌ 2단계 실패: CSV 파일 읽기 실패")
    print("=" * 60)