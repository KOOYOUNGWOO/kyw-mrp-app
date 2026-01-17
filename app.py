import streamlit as st
import pandas as pd
import io
import xlsxwriter
import re

# ==============================================================================
# [1. 시스템 기본 설정 & 모던 디자인 CSS]
# ==============================================================================
# [수정] 브라우저 탭 이름 변경 (상호 제거)
st.set_page_config(layout="wide", page_title="Smart MRP Solution", page_icon="🏭")

# 커스텀 CSS (카드형 UI, 깔끔한 폰트)
st.markdown("""
    <style>
    @import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard/dist/web/static/pretendard.css');
    * { font-family: 'Pretendard', sans-serif; }
    .main { background-color: #FFFFFF; color: #1F2937; }
    
    .header-container {
        padding-bottom: 1.5rem;
        border-bottom: 2px solid #F3F4F6;
        margin-bottom: 2rem;
    }
    .main-title {
        font-size: 2.2rem; font-weight: 800; color: #111827; letter-spacing: -0.02em;
    }
    .sub-title {
        font-size: 1.1rem; color: #6B7280; font-weight: 500; margin-top: 5px;
    }
    .badge {
        background-color: #DEF7EC; color: #03543F; padding: 4px 8px;
        border-radius: 6px; font-size: 0.8rem; font-weight: 700; margin-left: 8px; vertical-align: middle;
    }
    .info-box {
        background-color: #F9FAFB; border: 1px solid #E5E7EB; border-radius: 12px;
        padding: 1.5rem; margin-bottom: 2rem;
    }
    .info-highlight { color: #059669; font-weight: 700; }
    
    /* 사이드바 스타일 */
    [data-testid="stSidebar"] {
        background-color: #F8FAFC;
        border-right: 1px solid #E2E8F0;
    }
    
    /* 푸터(면책조항) 스타일 */
    .footer {
        margin-top: 50px;
        padding-top: 20px;
        border-top: 1px solid #E5E7EB;
        text-align: center;
        color: #9CA3AF;
        font-size: 0.85rem;
    }
    </style>
""", unsafe_allow_html=True)

# ==============================================================================
# [2. 사이드바 (문의 및 정보)]
# ==============================================================================
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/2920/2920349.png", width=60)
    # [수정] 가장 깔끔하고 전문적인 이름으로 변경
    st.markdown("### 🏭 Smart MRP Solution") 
    st.markdown("---")
    
    st.markdown("#### 📞 고객 센터")
    st.info("""
    **오류 제보 및 기능 요청**은 아래 메일로 연락주세요.
    빠르게 답변 드리겠습니다.
    
    📧 **topgyw12@gmail.com**
    (평일 09:00 ~ 18:00)
    """)
    
    st.markdown("#### 📢 업데이트 소식")
    st.caption("✅ Ver 1.2 - 자재코드 인식 엔진 개선")
    st.caption("✅ Ver 1.1 - 엑셀 호환성 패치 (Mac/Win)")
    
    st.markdown("---")
    st.caption("Copyright © 2024. All rights reserved.") 

# ==============================================================================
# [3. 로직 엔진 (변경 없음 - 검증됨)]
# ==============================================================================
def get_template():
    output = io.BytesIO()
    writer = pd.ExcelWriter(output, engine='xlsxwriter')
    wb = writer.book
    header_fmt = wb.add_format({'bold': True, 'bg_color': '#ECEFF1', 'border': 1, 'align': 'center', 'valign': 'vcenter'})
    note_fmt = wb.add_format({'font_color': 'red', 'bold': True, 'align': 'left'})

    ws1 = wb.add_worksheet('1.P7_입력')
    ws1.write(0, 0, "◀ 이곳에 생산계획(P7) 원본 데이터(헤더 포함)를 붙여넣으세요.", note_fmt)
    ws2 = wb.add_worksheet('2.ALC_Master')
    ws2.write(0, 0, 'ALC', header_fmt); ws2.write(0, 1, '모품목_품번', header_fmt); ws2.set_column(0, 1, 15)
    ws3 = wb.add_worksheet('3.BOM_Data')
    ws3.write(0, 0, '모품목_품번', header_fmt); ws3.write(0, 1, '자재코드', header_fmt); ws3.write(0, 2, '소요량(EA)', header_fmt); ws3.set_column(0, 1, 15)
    ws4 = wb.add_worksheet('4.자재_재고')
    ws4.write(0, 0, '자재코드', header_fmt); ws4.write(0, 1, '현재고', header_fmt); ws4.write(0, 2, '안전재고', header_fmt); ws4.set_column(0, 0, 15)
    writer.close()
    return output.getvalue()

def clean_header(header):
    if not isinstance(header, str): return str(header)
    return re.sub(r'\s+', '', header).upper()

def standardize_columns(df, required_cols):
    df.columns = [clean_header(c) for c in df.columns]
    col_map = {'ALC': ['ALC'], '모품목_품번': ['모품목_품번', '모품목품번'], '자재코드': ['자재코드'], 
               '소요량': ['소요량', '소요량(EA)', 'QTY'], '현재고': ['현재고', '현재고(EA)', '재고'], '안전재고': ['안전재고', '안전재고(EA)']}
    new_cols = list(df.columns)
    for standard, synonyms in col_map.items():
        if standard not in required_cols: continue
        for i, col in enumerate(df.columns):
            if col in [clean_header(s) for s in synonyms]: new_cols[i] = standard; break
    df.columns = new_cols
    return df

def load_sheet_strict(xls, sheet_name_keyword, required_cols):
    target_sheet = None
    for s in xls.sheet_names:
        if sheet_name_keyword in s: target_sheet = s; break
    if target_sheet is None: return None, f"❌ '{sheet_name_keyword}' 관련 시트가 없습니다."
    try:
        df_raw = pd.read_excel(xls, sheet_name=target_sheet, header=None, nrows=20)
        header_row, found = 0, False
        check_col = required_cols[0] if required_cols else 'ALC'
        for i, row in df_raw.iterrows():
            row_str = "".join([str(x).upper() for x in row.values]).replace(" ", "")
            core_keyword = check_col.replace('_', '').replace('품번', '') 
            if core_keyword in row_str: header_row = i; found = True; break
        if not found and sheet_name_keyword != 'P7': return None, f"❌ '{target_sheet}' 시트에서 헤더를 찾을 수 없습니다."
        df = pd.read_excel(xls, sheet_name=target_sheet, header=header_row)
        df = standardize_columns(df, required_cols)
        missing = [col for col in required_cols if col not in df.columns]
        if missing: return None, f"❌ '{target_sheet}' 시트에 필수 항목 {missing}이(가) 없습니다."
        for col in df.columns:
            if col in ['ALC', '모품목_품번', '자재코드']:
                df[col] = df[col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True).replace({'nan': None, 'NAN': None, 'None': None})
        return df, None
    except Exception as e: return None, f"❌ 로드 중 오류: {str(e)}"

def run_mrp(file):
    xls = pd.ExcelFile(file)
    df_p7, err = load_sheet_strict(xls, 'P7', ['ALC']); 
    if err: return None, err
    df_alc, err = load_sheet_strict(xls, 'ALC', ['ALC', '모품목_품번']); 
    if err: return None, err
    df_bom, err = load_sheet_strict(xls, 'BOM', ['모품목_품번', '자재코드', '소요량']); 
    if err: return None, err
    df_stock, err = load_sheet_strict(xls, '재고', ['자재코드', '현재고', '안전재고']); 
    if err: return None, err

    date_cols = [c for c in df_p7.columns if c.startswith('D')]
    if not date_cols: return None, "❌ P7 시트에서 날짜(D...)를 찾을 수 없습니다."
    df_melted = df_p7.melt(id_vars=['ALC'], value_vars=date_cols, var_name='날짜', value_name='생산수량')
    df_melted['생산수량'] = pd.to_numeric(df_melted['생산수량'], errors='coerce').fillna(0)
    df_melted = df_melted[df_melted['생산수량'] > 0]

    m1 = pd.merge(df_melted, df_alc[['ALC', '모품목_품번']], on='ALC', how='left')
    m1['모품목_품번'] = m1['모품목_품번'].fillna(m1['ALC'])
    m2 = pd.merge(m1, df_bom[['모품목_품번', '자재코드', '소요량']], on='모품목_품번', how='left')
    m2 = m2.dropna(subset=['자재코드']) 
    m2['소요량'] = pd.to_numeric(m2['소요량'], errors='coerce').fillna(0)
    m2['총소요량'] = m2['생산수량'] * m2['소요량']
    
    final = m2.pivot_table(index='자재코드', columns='날짜', values='총소요량', aggfunc='sum', fill_value=0).reset_index()
    mrp = pd.merge(final, df_stock[['자재코드', '현재고', '안전재고']], on='자재코드', how='left')
    mrp['현재고'] = pd.to_numeric(mrp['현재고'], errors='coerce').fillna(0)
    mrp['안전재고'] = pd.to_numeric(mrp['안전재고'], errors='coerce').fillna(0)

    valid_dates = [d for d in date_cols if d in mrp.columns]
    gross_df = mrp[['자재코드', '현재고', '안전재고'] + valid_dates].copy()
    net_df = gross_df.copy()
    current_stock = net_df['현재고'] - net_df['안전재고']
    for d in valid_dates:
        req = net_df[d]
        shortage = req - current_stock
        shortage = shortage.apply(lambda x: x if x > 0 else 0)
        current_stock = current_stock - req
        current_stock = current_stock.apply(lambda x: x if x > 0 else 0)
        net_df[d] = shortage

    numeric_cols = ['현재고', '안전재고'] + valid_dates
    gross_df[numeric_cols] = gross_df[numeric_cols].round(0)
    net_df[numeric_cols] = net_df[numeric_cols].round(0)
    return gross_df, net_df, valid_dates

def to_excel(gross, net, dates):
    output = io.BytesIO()
    writer = pd.ExcelWriter(output, engine='xlsxwriter')
    wb = writer.book
    fmt_h = wb.add_format({'bold':True, 'bg_color':'#1F2937', 'font_color':'white', 'border':1, 'align':'center'})
    fmt_n = wb.add_format({'num_format':'#,##0', 'border':1})
    def write(df, name):
        df.to_excel(writer, sheet_name=name, index=False)
        ws = writer.sheets[name]; [ws.write(0, i, c, fmt_h) for i, c in enumerate(df.columns)]
        ws.set_column(0, len(df.columns)-1, 12, fmt_n)
    write(gross, '1.총소요량(Gross)'); write(net, '2.발주필요량(Net)'); writer.close()
    return output.getvalue()

# ==============================================================================
# [4. 메인 UI 화면 구성 - 타이틀 및 문구 수정]
# ==============================================================================
st.markdown("""
    <div class="header-container">
        <div class="main-title">🏭 Smart MRP Solution</div>
        <div class="sub-title">통합 양식(Fixed Template) 전용 분석기 <span class="badge">PRO</span></div>
    </div>
""", unsafe_allow_html=True)

col_info, col_btn = st.columns([0.75, 0.25])
with col_info:
    st.markdown("""
    <div class="info-box">
        <div class="info-text">
            1️⃣ 우측 버튼을 눌러 <span class="info-highlight">통합 양식</span>을 다운로드하세요.<br>
            2️⃣ 작성된 파일을 아래에 업로드하면 <span class="info-highlight">MRP 분석 결과</span>가 즉시 산출됩니다.
        </div>
    </div>
    """, unsafe_allow_html=True)
with col_btn:
    st.write(""); st.write("")
    # [수정] 파일명도 안전하게 변경
    st.download_button("📥 통합 양식 다운로드", get_template(), "MRP_Template.xlsx", use_container_width=True)

file = st.file_uploader("작성된 엑셀 파일을 업로드하세요", type=['xlsx'])

if file:
    with st.spinner('🔍 데이터 구조 해석 및 자재 소요량 계산 중...'):
        result = run_mrp(file)
        if result is None: st.error("알 수 없는 오류가 발생했습니다.")
        elif isinstance(result, tuple) and len(result) == 2 and result[0] is None: st.error(result[1])
        else:
            gross, net, dates = result
            st.success("✅ **분석 성공!** 모든 데이터가 정상적으로 연결되었습니다.")
            if 'D+14' in dates:
                total = net['D+14'].sum()
                st.metric("🚨 D+14일 기준 발주 필요 총량", f"{total:,.0f} EA")
                
            t1, t2 = st.tabs(["📋 총 소요량 (정보용)", "🛒 발주 필요량 (구매용)"])
            cols_to_fmt = ['현재고', '안전재고'] + dates
            with t1: st.dataframe(gross.style.format("{:,.0f}", subset=cols_to_fmt), use_container_width=True, height=500)
            with t2: st.dataframe(net.style.format("{:,.0f}", subset=cols_to_fmt).applymap(lambda x: 'color: #EF4444; font-weight: bold;' if isinstance(x, (int, float)) and x > 0 else 'color: #D1D5DB', subset=dates), use_container_width=True, height=500)
            
            st.markdown("---")
            st.download_button("📥 최종 분석 결과 엑셀 다운로드", to_excel(gross, net, dates), "MRP_Result.xlsx", use_container_width=True)

# [5. 보안 면책 조항]
st.markdown("""
    <div class="footer">
        🔒 <b>데이터 보안 안내:</b> 본 시스템은 업로드된 파일을 서버에 저장하지 않으며, 분석 후 즉시 메모리에서 삭제됩니다.<br>
        (This service processes data in-memory and does not store any files on the server.)
    </div>
""", unsafe_allow_html=True)