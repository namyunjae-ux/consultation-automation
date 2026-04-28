import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill
import io
from datetime import datetime

# 페이지 설정
st.set_page_config(
    page_title="상담 일정표 자동화 시스템",
    page_icon="📅",
    layout="centered"
)

# 커스텀 CSS (디자인 개선)
st.markdown("""
    <style>
    .main {
        background-color: #f8f9fa;
    }
    .stButton>button {
        width: 100%;
        border-radius: 10px;
        height: 3em;
        background-color: #4CAF50;
        color: white;
        font-weight: bold;
    }
    .stDownloadButton>button {
        width: 100%;
        border-radius: 10px;
        height: 3em;
        background-color: #007bff;
        color: white;
        font-weight: bold;
    }
    </style>
    """, unsafe_allow_html=True)

def update_logic(source_file, target_file):
    """Core logic to update the Excel file in memory."""
    # Read source data
    df = pd.read_excel(source_file)
    
    # Load target workbook
    wb = openpyxl.load_workbook(target_file)
    sheet = wb.active
    
    # Find consultant column
    consultant_col = None
    for col in df.columns:
        if '컨설턴트' in col:
            consultant_col = col
            break
    
    if not consultant_col:
        raise ValueError("상담신청내역 파일에서 '컨설턴트' 열을 찾을 수 없습니다.")

    # Mapping configuration
    consultant_map = {
        '인사캠1': {
            'name': '김영희',
            'time_col': 2,
            'data_cols': [3, 4, 5, 6],
            'rows': range(6, 17)
        },
        '인사캠2': {
            'name': '안서지',
            'time_col': 8,
            'data_cols': [9, 10, 11, 12],
            'rows': range(6, 17)
        },
        '추천채용상담(인사)': {
            'name': '김진아',
            'time_col': 2,
            'data_cols': [3, 4, 5, 6],
            'rows': range(20, 31)
        }
    }

    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    gray_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")

    # Step 1: Clear and set Gray
    for config in consultant_map.values():
        for r in config['rows']:
            time_val = sheet.cell(row=r, column=config['time_col']).value
            if time_val and '12:00~13:00' in str(time_val):
                continue
            for c in config['data_cols']:
                sheet.cell(row=r, column=c).value = None
                sheet.cell(row=r, column=c).fill = gray_fill

    # Step 2: Populate and set White
    for _, row in df.iterrows():
        source_consultant = str(row[consultant_col]).strip()
        source_time = str(row['상담시간']).strip()
        
        if source_consultant in consultant_map:
            config = consultant_map[source_consultant]
            target_row = None
            for r in config['rows']:
                time_val = sheet.cell(row=r, column=config['time_col']).value
                if time_val and str(time_val).strip() == source_time:
                    target_row = r
                    break
            
            if target_row:
                sheet.cell(row=target_row, column=config['data_cols'][0]).value = row['성명']
                sheet.cell(row=target_row, column=config['data_cols'][1]).value = row['상담방법']
                sheet.cell(row=target_row, column=config['data_cols'][2]).value = row['상담구분']
                
                attachment = str(row['첨부파일']).strip().upper()
                clean_attachment = 'O' if attachment.startswith('O') else ('X' if attachment.startswith('X') else attachment)
                sheet.cell(row=target_row, column=config['data_cols'][3]).value = clean_attachment
                
                for c in config['data_cols']:
                    sheet.cell(row=target_row, column=c).fill = white_fill

    # Save to memory stream
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# Web UI Header
st.title("📅 상담 일정표 자동 업데이트")
st.markdown("---")
st.markdown("### 1. 파일 업로드")

col1, col2 = st.columns(2)

with col1:
    source_file = st.file_uploader("상담신청내역조회 파일 (.xlsx)", type=["xlsx"])
    if source_file:
        st.success(f"'{source_file.name}' 업로드 완료")

with col2:
    template_file = st.file_uploader("상담일정표 양식 파일 (.xlsx)", type=["xlsx"])
    if template_file:
        st.success(f"'{template_file.name}' 업로드 완료")

st.markdown("---")

# Process Logic
if source_file and template_file:
    st.markdown("### 2. 실행 및 결과")
    if st.button("🚀 일정표 업데이트 시작"):
        try:
            with st.spinner('데이터를 처리하는 중입니다...'):
                result_bytes = update_logic(source_file, template_file)
                st.success("✅ 업데이트 완료! 아래 버튼을 눌러 결과물을 다운로드하세요.")
                
                today_str = datetime.now().strftime("%m%d")
                st.download_button(
                    label="📥 업데이트된 일정표 다운로드",
                    data=result_bytes,
                    file_name=f"{today_str}_상담일정표_완료.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
        except Exception as e:
            st.error(f"❌ 오류 발생: {str(e)}")
else:
    st.info("💡 위 섹션에 두 개의 엑셀 파일을 모두 업로드해 주세요.")

# Footer
st.markdown("---")
st.caption("Powered by Antigravity Automation System")
