import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Border, Alignment
import io
from datetime import datetime

# 페이지 설정
st.set_page_config(
    page_title="상담 업무 자동화 시스템",
    page_icon="🤖",
    layout="centered"
)

# 커스텀 CSS (디자인 개선)
st.markdown("""
    <style>
    .main { background-color: #f8f9fa; }
    .stButton>button { width: 100%; border-radius: 10px; height: 3em; background-color: #4CAF50; color: white; font-weight: bold; }
    .stDownloadButton>button { width: 100%; border-radius: 10px; height: 3em; background-color: #007bff; color: white; font-weight: bold; }
    .tab-content { padding: 20px; border-radius: 10px; background-color: white; box-shadow: 0 2px 4px rgba(0,0,0,0.05); }
    </style>
    """, unsafe_allow_html=True)

# --- 유틸리티 함수 ---
def format_date(date_val):
    try:
        if isinstance(date_val, datetime):
            return date_val.strftime("%Y.%m.%d")
        date_str = str(date_val).strip()
        for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d"):
            try: return datetime.strptime(date_str, fmt).strftime("%Y.%m.%d")
            except: continue
        return date_str
    except: return str(date_val)

def copy_style(source_cell, target_cell):
    if source_cell.font: target_cell.font = Font(name=source_cell.font.name, size=source_cell.font.size, bold=source_cell.font.bold, italic=source_cell.font.italic, color=source_cell.font.color)
    if source_cell.border: target_cell.border = Border(left=source_cell.border.left, right=source_cell.border.right, top=source_cell.border.top, bottom=source_cell.border.bottom)
    if source_cell.alignment: target_cell.alignment = Alignment(horizontal=source_cell.alignment.horizontal, vertical=source_cell.alignment.vertical, wrap_text=source_cell.alignment.wrap_text)

# --- 핵심 로직 1: 일정표 업데이트 ---
def update_schedule_logic(source_file, target_file):
    df = pd.read_excel(source_file)
    
    # [수정] 상담일 열에 '정확한 날짜'가 입력된 행만 추출 (표 하단 텍스트 등 제외)
    if '상담일' in df.columns:
        df = df[pd.to_datetime(df['상담일'], errors='coerce').notna()]
    
    wb = openpyxl.load_workbook(target_file)
    sheet = wb.active
    
    consultant_col = next((col for col in df.columns if '컨설턴트' in col), None)
    if not consultant_col: raise ValueError("'컨설턴트' 열을 찾을 수 없습니다.")

    consultant_map = {
        '인사캠1': {'time_col': 2, 'data_cols': [3, 4, 5, 6], 'rows': range(6, 17)},
        '인사캠2': {'time_col': 8, 'data_cols': [9, 10, 11, 12], 'rows': range(6, 17)},
        '추천채용상담(인사)': {'time_col': 2, 'data_cols': [3, 4, 5, 6], 'rows': range(20, 31)}
    }

    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    gray_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")

    for config in consultant_map.values():
        for r in config['rows']:
            if sheet.cell(row=r, column=config['time_col']).value == '12:00~13:00': continue
            for c in config['data_cols']:
                sheet.cell(row=r, column=c).value = None
                sheet.cell(row=r, column=c).fill = gray_fill

    for _, row in df.iterrows():
        source_consultant = str(row[consultant_col]).strip()
        if source_consultant in consultant_map:
            config = consultant_map[source_consultant]
            source_time = str(row['상담시간']).strip()
            target_row = next((r for r in config['rows'] if str(sheet.cell(row=r, column=config['time_col']).value).strip() == source_time), None)
            if target_row:
                sheet.cell(row=target_row, column=config['data_cols'][0]).value = row['성명']
                sheet.cell(row=target_row, column=config['data_cols'][1]).value = row['상담방법']
                sheet.cell(row=target_row, column=config['data_cols'][2]).value = row['상담구분']
                att = str(row['첨부파일']).strip().upper()
                sheet.cell(row=target_row, column=config['data_cols'][3]).value = 'O' if att.startswith('O') else ('X' if att.startswith('X') else att)
                for c in config['data_cols']: sheet.cell(row=target_row, column=c).fill = white_fill

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# --- 핵심 로직 2: 관리대장 누적 ---
def append_records_logic(source_file, target_file):
    df_source = pd.read_excel(source_file)
    
    # [수정] 상담일 열에 '정확한 날짜'가 입력된 행만 추출 (표 하단 텍스트 등 제외)
    if '상담일' in df_source.columns:
        df_source = df_source[pd.to_datetime(df_source['상담일'], errors='coerce').notna()]
    
    wb = openpyxl.load_workbook(target_file)
    sheet = wb.active
    
    consultant_col = next((col for col in df_source.columns if '컨설턴트' in col), None)
    if not consultant_col: raise ValueError("'컨설턴트' 열을 찾을 수 없습니다.")

    mapping = {'인사캠1': '김영희', '인사캠2': '안서지', '추천채용상담(인사)': '김진아'}
    order = ['김영희', '안서지', '김진아']
    
    new_rows = []
    for _, row in df_source.iterrows():
        c_mapped = mapping.get(str(row[consultant_col]).strip(), str(row[consultant_col]).strip())
        new_rows.append({
            '날짜': format_date(row['상담일']),
            '시간': str(row['상담시간']).strip(),
            '컨설턴트': c_mapped,
            '이름': str(row['성명']).strip(),
            '학번': '' if pd.isna(row.get('학번', '')) else row.get('학번', ''),
            '전공': '' if pd.isna(row.get('학과전공', '')) else row.get('학과전공', ''),
            '상담방법': str(row['상담방법']).strip(),
            'sort_key': order.index(c_mapped) if c_mapped in order else 99
        })
    new_rows.sort(key=lambda x: x['sort_key'])

    # [수정] 실제 데이터가 있는 진짜 마지막 행 찾기 (1열 날짜 기준)
    last_row = 1
    for r in range(sheet.max_row, 0, -1):
        if sheet.cell(row=r, column=1).value is not None:
            last_row = r
            break
    
    for i, data in enumerate(new_rows):
        curr_row = last_row + 1 + i
        sheet.cell(row=curr_row, column=1).value = data['날짜']
        sheet.cell(row=curr_row, column=2).value = data['시간']
        sheet.cell(row=curr_row, column=3).value = data['컨설턴트']
        sheet.cell(row=curr_row, column=4).value = data['이름']
        sheet.cell(row=curr_row, column=5).value = data['학번']
        sheet.cell(row=curr_row, column=6).value = data['전공']
        sheet.cell(row=curr_row, column=8).value = data['상담방법']
        # 서식 복사 (직전 행 기준)
        if last_row > 1:
            for c in range(1, 10): copy_style(sheet.cell(row=last_row, column=c), sheet.cell(row=curr_row, column=c))

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# --- 화면 구성 ---
st.title("🚀 상담 업무 자동화 통합 포털")
tab1, tab2 = st.tabs(["📅 일정표 업데이트", "📊 관리대장 누적"])

with tab1:
    st.header("상담 일정표 업데이트")
    st.write("상담신청내역을 바탕으로 일일 일정표를 생성합니다.")
    c1, c2 = st.columns(2)
    with c1: s_file = st.file_uploader("1. 상담신청내역조회", type=["xlsx"], key="s1")
    with c2: t_file = st.file_uploader("2. 상담일정표 양식", type=["xlsx"], key="t1")
    if s_file and t_file:
        if st.button("일정표 생성", key="b1"):
            try:
                res = update_schedule_logic(s_file, t_file)
                st.success("✅ 일정표 생성 완료!")
                st.download_button("📥 결과 다운로드", res, f"{datetime.now().strftime('%m%d')}_일정표_완료.xlsx", key="d1")
            except Exception as e: st.error(f"오류: {e}")

with tab2:
    st.header("상담관리대장 데이터 누적")
    st.warning("⚠️ 연속으로 여러 파일을 누적할 경우: **방금 다운로드한 파일**을 '기존 상담관리대장' 칸에 다시 업로드해 주세요.")
    st.write("새로운 상담 내역을 기존 관리대장 맨 아래에 추가합니다.")
    c1, c2 = st.columns(2)
    with c1: s_file_2 = st.file_uploader("1. 상담신청내역조회", type=["xlsx"], key="s2")
    with c2: t_file_2 = st.file_uploader("2. 기존 상담관리대장 (누적 대상)", type=["xlsx"], key="t2")
    if s_file_2 and t_file_2:
        if st.button("관리대장 업데이트", key="b2"):
            try:
                res = append_records_logic(s_file_2, t_file_2)
                st.success("✅ 관리대장 누적 완료!")
                st.download_button("📥 결과 다운로드", res, f"상담관리대장_업데이트_{datetime.now().strftime('%m%d')}.xlsx", key="d2")
            except Exception as e: st.error(f"오류: {e}")

st.markdown("---")
st.caption("© 2026 Advanced Agentic Coding Team - One-Q System")
