import streamlit as st
import pandas as pd
import re
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill
from collections import Counter

# 1. 웹 페이지 기본 레이아웃 및 테마 설정
st.set_page_config(
    page_title="예약관리 데이터 추출기",
    page_icon="📊",
    layout="centered"
)

# 커스텀 CSS 디자인 스타일링
st.markdown("""
    <style>
    .main {
        background-color: #fcfcfc;
    }
    .stAlert {
        border-radius: 8px;
    }
    div.stButton > button:first-child {
        background-color: #2563eb;
        color: white;
        border-radius: 6px;
        font-weight: bold;
        width: 100%;
        padding: 10px;
    }
    div.stButton > button:first-child:hover {
        background-color: #1d4ed8;
        border-color: #1d4ed8;
    }
    </style>
""", unsafe_allow_html=True)

st.title("📊 예약관리 데이터 추출 프로그램")
st.caption("영업무비고 컬럼에서 10자리, 15자리, 16자리, 17자리 숫자를 정밀하게 필터링하여 매핑합니다.")
st.markdown("---")

# 2. 파일 업로더 제공
uploaded_file = st.file_uploader(
    "여기에 분석할 예약관리 엑셀(.xlsx) 파일을 올려주세요.", 
    type=["xlsx", "xls"]
)

# 엑셀 변환 함수 (openpyxl 스타일 및 메모리 적재용)
def convert_df_to_excel_bytes(results):
    output = BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "추출결과"

    # 헤더 스타일 설정
    header_font = Font(name='맑은 고딕', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F2937', end_color='1F2937', fill_type='solid')

    ws.append(["예약코드", "추출번호"])
    for col_idx in range(1, 3):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')

    # 중복 예약코드 카운팅
    code_counter = Counter([item[0] for item in results])

    # 노란색 채우기 스타일 (중복용)
    yellow_fill = PatternFill(start_color='FFFF96', end_color='FFFF96', fill_type='solid')
    data_font = Font(name='맑은 고딕', size=10)

    for idx, (code, num) in enumerate(results, start=2):
        ws.append([code, num])
        is_duplicate = code_counter[code] > 1

        for col_idx in range(1, 3):
            cell = ws.cell(row=idx, column=col_idx)
            cell.font = data_font
            cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
            if is_duplicate:
                cell.fill = yellow_fill

    # 열 너비 자동 설정
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 24

    wb.save(output)
    return output.getvalue()


# 3. 비즈니스 로직 실행
if uploaded_file is not None:
    try:
        # 업로드된 파일 읽기
        df = pd.read_excel(uploaded_file)
        
        # 열 이름 공백 제거
        df.columns = [str(col).strip() for col in df.columns]

        # 필수 컬럼 확인
        code_col = '예약코드'
        remarks_col = '영업무비고'

        if remarks_col not in df.columns and '영업부비고' in df.columns:
            remarks_col = '영업부비고'

        if code_col not in df.columns or remarks_col not in df.columns:
            st.error(f"❌ 엑셀에 필수 열인 '{code_col}' 또는 '{remarks_col}' 컬럼이 존재하지 않습니다. 확인 후 다시 업로드해 주세요.")
        else:
            results = []
            for idx, row in df.iterrows():
                code = row[code_col]
                remarks = row[remarks_col]

                if pd.isna(code) or pd.isna(remarks):
                    continue

                code_str = str(code).strip()
                remarks_str = str(remarks).strip()

                # ★ 정규식 필터: 10, 15, 16, 17자리 연속된 숫자 탐지
                nums = re.findall(r'\b\d{10}\b|\b\d{15}\b|\b\d{16}\b|\b\d{17}\b', remarks_str)

                for num in nums:
                    results.append((code_str, str(num)))

            if not results:
                st.warning("⚠️ 영업무비고에서 추출 조건에 맞는 숫자(10, 15, 16, 17자리)를 찾지 못했습니다.")
            else:
                st.success(f"🎉 데이터 분석 완료! 총 {len(results)}건의 데이터를 추출했습니다.")

                # 웹 화면에 결과를 미리보기로 제공
                res_df = pd.DataFrame(results, columns=["예약코드", "추출번호"])
                
                # 중복 예약코드 수 카운트 및 시각적 안내
                code_counts = res_df["예약코드"].value_counts()
                dup_codes = code_counts[code_counts > 1].index.tolist()
                
                if dup_codes:
                    st.info(f"💡 현재 분석된 자료 중 {len(dup_codes)}개의 예약코드가 중복되어 존재합니다. 다운로드하는 엑셀 파일 내에 해당 행들이 노란색 음영으로 하이라이트됩니다.")

                # 미리보기 표
                st.subheader("📋 추출 데이터 미리보기 (상위 100건)")
                st.dataframe(res_df.head(100), use_container_width=True)

                # 4. 메모리 상에서 완성된 엑셀 바이너리 데이터 빌드
                excel_bytes = convert_df_to_excel_bytes(results)

                # 결과 엑셀 명 생성
                original_name = uploaded_file.name.rsplit('.', 1)[0]
                output_filename = f"{original_name}_결과물.xlsx"

                # 5. 다운로드 버튼 제공
                st.markdown("### 📥 결과 파일 내려받기")
                st.download_button(
                    label="추출된 결과 엑셀 다운로드 📥",
                    data=excel_bytes,
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

    except Exception as e:
        st.error(f"⚠️ 파일 처리 과정에서 에러가 발생했습니다: {e}")
else:
    st.info("💡 위의 입력창에 엑셀 파일을 드래그 앤 드롭 하거나 파일 찾기 버튼을 누르면 즉시 분석이 실행됩니다.")
