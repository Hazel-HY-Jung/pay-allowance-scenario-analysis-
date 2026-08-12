import pandas as pd
import numpy as np
import os
import glob

# 1. 폴더 경로 설정
FOLDER_PATH = r"C:\Users\douto\Downloads\새 폴더"

# 폴더 내 모든 엑셀 파일 검색
excel_files = glob.glob(os.path.join(FOLDER_PATH, "*.xlsx")) + glob.glob(os.path.join(FOLDER_PATH, "*.xls"))

if not excel_files:
    raise FileNotFoundError(f"'{FOLDER_PATH}' 경로에 엑셀 파일이 없습니다.")

# 제외할 기본 정보 및 공제/합계 관련 표준 컬럼 키워드
EXCLUDE_KEYWORDS = [
    '파일명', '시트명', '지급월', '부서', '사원번호', '성명', '직위', '직급', '사번', '이름',
    '총액', '합계', '공제', '세금', '소득세', '지방소득세', '건강보험', '국민연금', 
    '고용보험', '장기요양', '대출', '실지급액', '대상액', '차감'
]

# 2. 폴더 내의 모든 엑셀 파일 순회 처리
for file_path in excel_files:
    file_name = os.path.basename(file_path)
    
    # 이미 분석 완료된 결과 파일은 스킵
    if file_name.startswith("시나리오_분석_결과"):
        continue
        
    print(f"\n==========================================")
    print(f"분석 진행 중: {file_name}")
    print(f"==========================================")
    
    df = pd.read_excel(file_path)
    
    # 사원 식별 컬럼 자동 탐지 (사원번호 우선, 없으면 성명)
    id_col = None
    for candidate in ['사원번호', '사번', '성명', '이름']:
        if candidate in df.columns:
            id_col = candidate
            break
            
    if not id_col:
        print(f"[경고] '{file_name}' 파일에서 사원 식별 컬럼을 찾지 못해 건너뜁니다.")
        continue

    # 수당 컬럼 자동 추출 (제외 키워드가 포함되지 않은 모든 컬럼)
    allowance_cols = [
        col for col in df.columns 
        if not any(keyword in str(col) for keyword in EXCLUDE_KEYWORDS)
    ]
    
    print(f"감지된 수당 항목 ({len(allowance_cols)}개): {allowance_cols}")
    
    if not allowance_cols:
        print(f"[경고] 수당 항목을 찾지 못했습니다.")
        continue

    # 3. Data Reshaping (Wide -> Long Format)
    melted_df = df.melt(
        id_vars=[id_col], 
        value_vars=allowance_cols, 
        var_name='수당명', 
        value_name='지급금액'
    )
    
    # 금액 데이터 숫자 변환 및 유효값(0원 초과) 추출
    melted_df['지급금액'] = pd.to_numeric(melted_df['지급금액'], errors='coerce')
    valid_df = melted_df[melted_df['지급금액'].notnull() & (melted_df['지급금액'] > 0)]
    
    # 4. 고정 인원 비율(fixed_ratio) 계산
    user_nunique = valid_df.groupby(['수당명', id_col])['지급금액'].nunique().reset_index()
    
    stats = user_nunique.groupby('수당명')['지급금액'].agg(
        total_people='count',
        fixed_people=lambda x: (x <= 1).sum()
    ).reset_index()
    
    stats['fixed_ratio'] = stats['fixed_people'] / stats['total_people']
    
    # 5. 10% ~ 100% 임계값 시나리오 매트릭스 생성
    thresholds = [i / 10 for i in range(1, 11)]
    
    scenario_matrix = pd.DataFrame({
        '수당명': stats['수당명'],
        '전체지급인원': stats['total_people'],
        '고정인원': stats['fixed_people'],
        '고정비율(%)': (stats['fixed_ratio'] * 100).round(1)
    })
    
    # 임계값 초과(>) 기준 판정 (O: 고정성 있음, X: 변동 있음)
    for t in thresholds:
        scenario_matrix[f'기준_{int(t*100)}%'] = np.where(stats['fixed_ratio'] > t, 'O', 'X')
        
    # 6. 엑셀 파일별 분석 결과 저장
    output_name = f"시나리오_분석_결과_{os.path.splitext(file_name)[0]}.xlsx"
    output_path = os.path.join(FOLDER_PATH, output_name)
    scenario_matrix.to_excel(output_path, index=False)
    
    print(f"-> 저장 완료: {output_name}")

print("\n모든 엑셀 파일의 시나리오 분석이 완료되었습니다!")