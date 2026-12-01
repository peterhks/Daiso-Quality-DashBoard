import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from supabase import create_client, Client

# 1. 페이지 기본 설정
st.set_page_config(
    page_title="FITI 품질 데이터 인사이트 대시보드",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# 2. Supabase 연결 설정
@st.cache_resource
def init_supabase():
    try:
        url = st.secrets["SUPABASE_URL"]
        key = st.secrets["SUPABASE_KEY"]
        return create_client(url, key)
    except Exception:
        return None

supabase = init_supabase()

# 시험항목 헤더 2줄 줄바꿈 헬퍼 함수
def wrap_header_2lines(text):
    t = str(text).strip()
    if t in ['신청업체명', '순위', '총 불합격 건수', '총 접수 건수', '불합격률(%)']:
        return t.replace(' ', '<br>')
    if ' ' in t:
        parts = t.split(' ', 1)
        return f"{parts[0]}<br>{parts[1]}"
    if len(t) >= 5:
        mid = (len(t) + 1) // 2
        return f"{t[:mid]}<br>{t[mid:]}"
    return t

# 컬럼 자동 탐색 헬퍼 함수
def find_col(df, keywords):
    for c in df.columns:
        if any(k in str(c).lower() for k in keywords):
            return c
    return None

# 시험항목별 전문 품질 개선 솔루션 매칭 함수
def get_improvement_guide(item_name):
    guides = {
        "치수변화율": {
            "cause": "편직·제직 및 텐터(Tenter) 가공 시 과도한 장력(Over-feeding 부족)으로 인한 잔류 응력 발생",
            "action": "① 텐터 가공 시 오버피드(Over-feed) 비율 상향 ② 방축가공(Sanforizing) 또는 텀블 건조 공정 추가 ③ 재단 전 최소 24시간 이상 원단 자연 방치(Relaxation) 실시"
        },
        "필링": {
            "cause": "단섬유(리오셀/울, 면 혼방 등) 방적사의 연수 부족, 조직 밀도 저하 및 표면 마찰 저항성 미흡",
            "action": "① 원사 연수(Twist) 상향 및 코마사(Combed Yarn) 비율 확대 ② 편직·제직 밀도(Gauge) 상향 설계 ③ 항필링(Anti-Pilling) 특수 유연제 후가공 및 모소·효소 감량 처리 병행"
        },
        "흡습속건": {
            "cause": "기능성 이형단면사 원사 비율 부족, 친수성 후가공제 도포 불균일 또는 발수/유연제 오사용",
            "action": "① 흡습속건 전용 친수성 폴리우레탄·실리콘 가공제 패딩 농도 상향 ② 실리콘계 일반 유연제 사용 금지 ③ 원단 두께·조직 공극률 최적화"
        },
        "실미끄럼": {
            "cause": "경사·위사 밀도 부족, 매끄러운 필라멘트 원사 사용 및 봉제 시접 여유분·땀수 부적합",
            "action": "① 제직 밀도 상향 및 미끄럼 방지(Anti-Slip) 수지 후가공 처리 ② 봉제 땀수(SPI) 조정 및 시접 폭 확대, 오버록·파이핑 보강 봉제 적용"
        },
        "땀견뢰도": {
            "cause": "염색 후 수세(Soaping) 불충분으로 인한 미고착 잔류 염료 존재 및 고착제(Fixing Agent) 처리 미흡",
            "action": "① 염색 완료 후 열탕 수세(Soaping) 공정 강화 ② 소재별 전용 고착제(Fixing Agent) 후처리 적용 ③ 농색 원단의 경우 승화 견뢰도가 우수한 염료로 교체"
        },
        "pH": {
            "cause": "정련·표백·염색 공정에서 사용된 강산 또는 강알칼리 약품의 중화 및 수세 부족",
            "action": "① 최종 수세 단계에서 유기산(초산·구연산 등) 중화 공정 실시 ② 건조 전 습윤 상태 원단의 간이 pH 체크리스트 의무화(pH 4.0~7.5 유지)"
        },
        "세탁견뢰도": {
            "cause": "원단 섬유 조성과 맞지 않는 염료 선정, 열고정 온도 미달 및 이염 방지 처리 부족",
            "action": "① 염료 고착 온도·시간 표준 준수 ② 배색 원단 조합 시 사전 이염 테스트 및 고착제 농도 상향 ③ 나일론·폴리 혼방 소재는 환원세정 필수 진행"
        },
        "마찰견뢰도": {
            "cause": "원단 표면에 과도하게 잔류한 미고착 염료 및 나염(프린트) 바인더 경화 불량",
            "action": "① 습·건마찰 개선용 특수 마찰견뢰도 증진제 패딩 처리 ② 안료 나염 시 바인더 배합 비율 상향 및 큐어링(열경화) 온도·시간 엄수"
        },
        "접촉냉감": {
            "cause": "열전도율이 낮은 일반 원사 사용, 표면 평활성 부족 및 냉감 가공제 고착 미흡",
            "action": "① 고열전도성 원사(나일론, 소로나, 아스킨 등) 혼용률 상향 ② 실켓·캘린더 가공으로 원단 표면 평활성 극대화 및 냉감 바인더 처리"
        },
        "자외선": {
            "cause": "저밀도·얇은 조직(메쉬·시어 원단)으로 인한 빛 투과율 증가 및 UV 차단제 처리 부족",
            "action": "① 원단 조직 밀도 상향 또는 이산화티타늄(TiO2) 함유 풀덜 원사 적용 ② 염색 후처리 단계에서 자외선 흡수제(UV Absorber) 동시 처리"
        },
        "폼알데하이드": {
            "cause": "수지 가공제, 나염 바인더, 접착 심지 및 포장재에서 유래한 잔류 유리 폼알데하이드",
            "action": "① 논포르말린(Non-Formalin) 인증 수지·바인더·접착제 사용 ② 가공 후 열풍 건조 및 충분한 수세·환기 공정 거친 후 밀폐 포장"
        },
        "납": {
            "cause": "금속 부자재(단추·지퍼·리벳), PVC 코팅 원단 및 도료 내 중금속 기준치 초과",
            "action": "① 무연(Lead-Free) 인증 부자재 원료로 즉시 교체 ② 원재료 단계에서 XRF(형광X선분석기) 사전 스크리닝 검사 의무화"
        }
    }
    for key, val in guides.items():
        if key in item_name or item_name in key:
            return val
    return {
        "cause": "원부자재 물성 기준 미달, 가공 공정 조건 편차 또는 완제품 출고 전 사전 품질 검증 누락",
        "action": "① 불합격 로트(Lot) 즉시 격리 및 전수 선별 작업 실시 ② 원부자재 입고 단계 시험성적서(COA) 검증 강화 및 생산 공정 표준(SOP) 재정비"
    }

# 인사이트 해석 박스 렌더링 헬퍼
def render_insight_box(title, text, border_color="#3B82F6"):
    html = (
        f'<div style="background: #161B26; border: 1px solid #2D3748; border-left: 5px solid {border_color}; '
        f'border-radius: 8px; padding: 14px 18px; margin-top: 12px; margin-bottom: 24px;">'
        f'<div style="font-size: 13px; font-weight: 800; color: {border_color}; letter-spacing: 0.5px; margin-bottom: 4px;">'
        f'💡 INTERPRETATION · {title}</div>'
        f'<div style="font-size: 14px; color: #E2E8F0; line-height: 1.6;">{text}</div>'
        f'</div>'
    )
    st.markdown(html, unsafe_allow_html=True)

# 3. 사이드바
with st.sidebar:
    st.title("⚙️ 데이터 업로드")
    uploaded_file = st.file_uploader("품질 시험 데이터 엑셀 (.xlsx, .xls)", type=["xlsx", "xls"])
    st.divider()
    if supabase is None:
        st.warning("⚠️ Supabase 미연결 (로컬 분석 모드)")
    else:
        st.success("🟢 Supabase 연동 완료")

# 4. 메인 헤더
st.markdown("""
<div style="display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #374151; padding-bottom: 14px; margin-bottom: 24px;">
    <div>
        <div style="font-size: 13px; font-weight: 700; color: #60A5FA; letter-spacing: 1.5px;">QUALITY ANALYTICS · TESTING INSIGHT REPORT</div>
        <div style="font-size: 30px; font-weight: 900; color: #F9FAFB; margin-top: 4px;">📊 품질 시험 데이터 심층 통계 분석 리포트</div>
    </div>
    <div style="text-align: right; color: #9CA3AF; font-size: 13px;">
        <strong>FITI Testing & Research Institute</strong><br>
        BETTER STANDARDS, A BRIGHTER TOMORROW
    </div>
</div>
""", unsafe_allow_html=True)

if uploaded_file is not None:
    try:
        file_name = uploaded_file.name.lower()
        engine = 'xlrd' if file_name.endswith('.xls') else 'openpyxl'
        df = pd.read_excel(uploaded_file, engine=engine)
        
        # 컬럼 자동 탐색
        status_col = find_col(df, ['판정', 'result', 'status', '합격', '결과']) or df.columns[0]
        reason_col = find_col(df, ['시험항목', '사유', '불합격', '항목', 'reason', 'fail', 'item']) or (df.columns[1] if len(df.columns) > 1 else df.columns[0])
        company_col = find_col(df, ['업체', '신청인', '협력사', '벤더', 'client', 'company', 'vendor']) or (df.columns[2] if len(df.columns) > 2 else df.columns[0])
        
        receipt_col = find_col(df, ['접수번호', '성적서번호', 'report', 'receipt', 'no'])
        date_col = find_col(df, ['접수일', '의뢰일', '일자', 'date'])
        category_col = find_col(df, ['품목', '아이템', '복종', '소분류', 'category', 'product'])
        type_col = find_col(df, ['유형', '구분', '시험종류', '세부유형', 'type'])
        standard_col = find_col(df, ['표준', '규격', '제품표준', 'standard', 'gb', 'fz'])
        blend_col = find_col(df, ['혼용', '소재', '원단', '재질', 'blend', 'material'])
        gender_col = find_col(df, ['성별', '라인', 'gender', 'line'])

        df_valid = df.copy()
        df_valid[status_col] = df_valid[status_col].astype(str).str.strip()
        
        fail_keywords = ['불합격', 'fail', '不合格', '부적합', 'x']
        pass_keywords = ['합격', 'pass', '合格', '적합', 'o']
        
        is_fail = df_valid[status_col].str.lower().apply(lambda x: any(kw in x for kw in fail_keywords) and '미' not in x)
        is_pass = df_valid[status_col].str.lower().apply(lambda x: any(kw in x for kw in pass_keywords) and not any(f in x for f in fail_keywords))
        
        if (is_fail | is_pass).sum() > 0:
            df_valid = df_valid[is_fail | is_pass].copy()
            is_fail = is_fail.loc[df_valid.index]
        
        df_valid['IS_FAIL'] = is_fail
        
        # 시험항목명 정제
        df_valid[reason_col] = (
            df_valid[reason_col].astype(str)
            .str.replace('일광견뢰도 : 제논아크법', '일광견뢰도', regex=False)
            .str.replace('폼알데하이드 함유량=본원', '폼알데하이드', regex=False)
            .str.replace('납(Pb) 함유량=본원', '납(Pb) 함유량', regex=False)
            .str.strip()
        )
        df_valid[company_col] = df_valid[company_col].astype(str).str.strip()

        total_item_rows = len(df_valid)
        fail_item_rows = int(df_valid['IS_FAIL'].sum())
        
        if receipt_col and df_valid[receipt_col].nunique() > 1:
            total_cases = int(df_valid[receipt_col].nunique())
            fail_cases = int(df_valid[df_valid['IS_FAIL']][receipt_col].nunique())
            unit_label = "접수 건"
        else:
            total_cases = total_item_rows
            fail_cases = fail_item_rows
            unit_label = "건"
            
        overall_fail_rate = (fail_cases / total_cases * 100) if total_cases > 0 else 0
        total_vendors = int(df_valid[company_col].nunique())
        df_fail = df_valid[df_valid['IS_FAIL']].copy()

        # 상단 Executive KPI 카드
        st.markdown(f"""
<div style="display: flex; gap: 16px; margin-bottom: 28px;">
    <div style="flex: 1; background: #1F2937; padding: 20px; border-radius: 10px; border: 1px solid #374151; border-top: 4px solid #3B82F6;">
        <div style="color: #9CA3AF; font-size: 13px; font-weight: 700;">총 시험 접수 ({unit_label})</div>
        <div style="color: #F9FAFB; font-size: 30px; font-weight: 900; margin-top: 6px;">{total_cases:,}<span style="font-size: 15px; color: #9CA3AF; font-weight: 500;"> 건</span></div>
        <div style="color: #60A5FA; font-size: 12px; margin-top: 4px;">총 시험 항목 행수: {total_item_rows:,}행</div>
    </div>
    <div style="flex: 1; background: #1F2937; padding: 20px; border-radius: 10px; border: 1px solid #374151; border-top: 4px solid #EF4444;">
        <div style="color: #9CA3AF; font-size: 13px; font-weight: 700;">총 불합격 접수</div>
        <div style="color: #EF4444; font-size: 30px; font-weight: 900; margin-top: 6px;">{fail_cases:,}<span style="font-size: 15px; color: #9CA3AF; font-weight: 500;"> 건</span></div>
        <div style="color: #F87171; font-size: 12px; margin-top: 4px;">불합격 항목 발생: {fail_item_rows:,}건</div>
    </div>
    <div style="flex: 1; background: #1F2937; padding: 20px; border-radius: 10px; border: 1px solid #374151; border-top: 4px solid #F59E0B;">
        <div style="color: #9CA3AF; font-size: 13px; font-weight: 700;">종합 불합격률 (FAIL RATE)</div>
        <div style="color: #F59E0B; font-size: 30px; font-weight: 900; margin-top: 6px;">{overall_fail_rate:.1f}<span style="font-size: 18px;">%</span></div>
        <div style="color: #FBBF24; font-size: 12px; margin-top: 4px;">전체 {total_cases:,}건 중 {fail_cases:,}건 불합격</div>
    </div>
    <div style="flex: 1; background: #1F2937; padding: 20px; border-radius: 10px; border: 1px solid #374151; border-top: 4px solid #10B981;">
        <div style="color: #9CA3AF; font-size: 13px; font-weight: 700;">의뢰 신청업체(벤더)</div>
        <div style="color: #10B981; font-size: 30px; font-weight: 900; margin-top: 6px;">{total_vendors:,}<span style="font-size: 15px; color: #9CA3AF; font-weight: 500;"> 개사</span></div>
        <div style="color: #34D399; font-size: 12px; margin-top: 4px;">불합격 발생 업체: {df_fail[company_col].nunique():,}개사</div>
    </div>
</div>
""", unsafe_allow_html=True)

        # 4개 심층 분석 탭 구성
        tab1, tab2, tab3, tab4 = st.tabs([
            "📈 1. 현황 및 주차별 추이",
            "🎯 2. 리스크 집중 (항목·품목·표준)",
            "🔬 3. 최다 불합격 항목 심층 분석",
            "🏢 4. 신청업체별 현황 및 개선 가이드"
        ])

        premium_colors = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#06B6D4', '#F97316', '#14B8A6', '#6366F1']

        # ==============================================================================
        # TAB 1: 현황 및 주차별 추이
        # ==============================================================================
        with tab1:
            if fail_item_rows > 0:
                col_t1, col_t2 = st.columns(2)
                
                with col_t1:
                    if type_col:
                        st.markdown("#### 📌 시험 세부유형별 불합격률 비교")
                        if receipt_col:
                            type_grp = df_valid.groupby(type_col).agg(
                                접수건수=(receipt_col, 'nunique'),
                                불합격건수=('IS_FAIL', lambda x: df_valid.loc[x.index][x][receipt_col].nunique())
                            ).reset_index()
                        else:
                            type_grp = df_valid.groupby(type_col).agg(
                                접수건수=('IS_FAIL', 'count'),
                                불합격건수=('IS_FAIL', 'sum')
                            ).reset_index()
                        type_grp['불합격률(%)'] = (type_grp['불합격건수'] / type_grp['접수건수'] * 100).round(1)
                        type_grp = type_grp.sort_values('불합격률(%)', ascending=True)
                        type_grp['라벨'] = type_grp.apply(
                            lambda r: f"{r['불합격률(%)']}% ({int(r['불합격건수'])}/{int(r['접수건수'])}건)", axis=1
                        )
                        
                        fig_type = px.bar(
                            type_grp, x='불합격률(%)', y=type_col, orientation='h',
                            text='라벨', color='불합격률(%)', color_continuous_scale='Blues'
                        )
                        fig_type.update_traces(textposition='outside', textfont=dict(size=14, color='#F9FAFB', family='Arial Black'))
                        fig_type.update_layout(
                            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                            coloraxis_showscale=False, xaxis_title="불합격률 (%)", yaxis_title="",
                            xaxis=dict(range=[0, max(type_grp['불합격률(%)']) * 1.35]),
                            height=350, margin=dict(t=10, b=20, l=10, r=20)
                        )
                        st.plotly_chart(fig_type, use_container_width=True)
                    else:
                        st.markdown("#### 📊 불합격 항목별 점유율 (5% 이하 기타 통합)")
                        f_sum = df_fail[reason_col].value_counts().reset_index()
                        f_sum.columns = ['항목', '건수']
                        f_sum['비율'] = (f_sum['건수'] / fail_item_rows * 100).round(1)
                        cond = f_sum['비율'] <= 5.0
                        if cond.any():
                            o_cnt = f_sum.loc[cond, '건수'].sum()
                            others_row = pd.DataFrame([{'항목': '기타', '건수': o_cnt, '비율': round(o_cnt / fail_item_rows * 100, 1)}])
                            f_pie = pd.concat([f_sum[~cond], others_row], ignore_index=True)
                        else:
                            f_pie = f_sum
                        fig_p = px.pie(f_pie, names='항목', values='건수', hole=0.5, color_discrete_sequence=premium_colors)
                        fig_p.update_traces(textposition='inside', textinfo='percent+label', textfont=dict(size=14, color='white'), sort=False)
                        fig_p.update_layout(template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', height=350, margin=dict(t=10, b=10, l=0, r=0))
                        st.plotly_chart(fig_p, use_container_width=True)

                with col_t2:
                    if gender_col:
                        st.markdown("#### 🚻 성별 / 라인별 불합격률 격차")
                        if receipt_col:
                            gen_grp = df_valid.groupby(gender_col).agg(
                                접수건수=(receipt_col, 'nunique'),
                                불합격건수=('IS_FAIL', lambda x: df_valid.loc[x.index][x][receipt_col].nunique())
                            ).reset_index()
                        else:
                            gen_grp = df_valid.groupby(gender_col).agg(
                                접수건수=('IS_FAIL', 'count'),
                                불합격건수=('IS_FAIL', 'sum')
                            ).reset_index()
                        gen_grp['불합격률(%)'] = (gen_grp['불합격건수'] / gen_grp['접수건수'] * 100).round(1)
                        gen_grp['라벨'] = gen_grp.apply(
                            lambda r: f"{r['불합격률(%)']}% ({int(r['불합격건수'])}/{int(r['접수건수'])})", axis=1
                        )
                        
                        fig_gen = px.bar(
                            gen_grp, x=gender_col, y='불합격률(%)', text='라벨',
                            color=gender_col, color_discrete_sequence=['#3B82F6', '#EC4899', '#10B981']
                        )
                        fig_gen.update_traces(textposition='outside', textfont=dict(size=15, color='#F9FAFB', family='Arial Black'))
                        fig_gen.update_layout(
                            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                            showlegend=False, xaxis_title="", yaxis_title="불합격률 (%)",
                            yaxis=dict(range=[0, max(gen_grp['불합격률(%)']) * 1.3]),
                            height=350, margin=dict(t=10, b=20, l=10, r=10)
                        )
                        st.plotly_chart(fig_gen, use_container_width=True)
                    else:
                        st.markdown("#### 📈 불합격 발생 건수 상위 6개 항목")
                        top6_r = df_fail[reason_col].value_counts().head(6).reset_index()
                        top6_r.columns = ['항목', '건수']
                        fig_r = px.bar(top6_r, x='건수', y='항목', orientation='h', text='건수', color='항목', color_discrete_sequence=premium_colors)
                        fig_r.update_traces(textposition='outside', textfont=dict(size=14, color='#F9FAFB'))
                        fig_r.update_layout(
                            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                            showlegend=False, xaxis_title="", yaxis_title="",
                            yaxis=dict(autorange="reversed"),
                            xaxis=dict(range=[0, max(top6_r['건수']) * 1.25]),
                            height=350, margin=dict(t=10, b=20, l=10, r=20)
                        )
                        st.plotly_chart(fig_r, use_container_width=True)

                # 접수 주차별 불합격률 추이
                if date_col:
                    st.divider()
                    st.markdown("#### 📅 접수 주차별 접수 건수 및 불합격률(%) 추이")
                    df_date = df_valid.copy()
                    df_date['parsed_date'] = pd.to_datetime(df_date[date_col], errors='coerce')
                    df_date = df_date.dropna(subset=['parsed_date'])
                    
                    if not df_date.empty:
                        df_date['주차'] = df_date['parsed_date'].dt.to_period('W-SUN').apply(
                            lambda r: f"{r.start_time.strftime('%m/%d')}~{r.end_time.strftime('%m/%d')}"
                        )
                        df_date['주차_정렬'] = df_date['parsed_date'].dt.to_period('W-SUN').apply(lambda r: r.start_time)
                        
                        if receipt_col:
                            wk_grp = df_date.groupby(['주차_정렬', '주차']).agg(
                                접수건수=(receipt_col, 'nunique'),
                                불합격건수=('IS_FAIL', lambda x: df_date.loc[x.index][x][receipt_col].nunique())
                            ).reset_index().sort_values('주차_정렬')
                        else:
                            wk_grp = df_date.groupby(['주차_정렬', '주차']).agg(
                                접수건수=('IS_FAIL', 'count'),
                                불합격건수=('IS_FAIL', 'sum')
                            ).reset_index().sort_values('주차_정렬')
                        
                        wk_grp['불합격률(%)'] = (wk_grp['불합격건수'] / wk_grp['접수건수'] * 100).round(1)
                        
                        fig_wk = make_subplots(specs=[[{"secondary_y": True}]])
                        fig_wk.add_trace(
                            go.Bar(
                                x=wk_grp['주차'], y=wk_grp['접수건수'], name="접수 건수(건)",
                                marker_color="#3B82F6", opacity=0.7,
                                text=wk_grp['접수건수'], textposition='inside', textfont=dict(color='white', size=14)
                            ),
                            secondary_y=False
                        )
                        fig_wk.add_trace(
                            go.Scatter(
                                x=wk_grp['주차'], y=wk_grp['불합격률(%)'], name="불합격률(%)",
                                mode='lines+markers+text',
                                line=dict(color='#F59E0B', width=4),
                                marker=dict(size=10, color='#F59E0B'),
                                text=wk_grp['불합격률(%)'].apply(lambda x: f"{x}%"),
                                textposition='top center', textfont=dict(color='#FBBF24', size=15, family='Arial Black')
                            ),
                            secondary_y=True
                        )
                        fig_wk.update_layout(
                            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                            height=420, margin=dict(t=40, b=20, l=20, r=20)
                        )
                        fig_wk.update_yaxes(title_text="접수 건수(건)", secondary_y=False, showgrid=False)
                        fig_wk.update_yaxes(title_text="불합격률(%)", secondary_y=True, range=[0, max(wk_grp['불합격률(%)']) * 1.3])
                        st.plotly_chart(fig_wk, use_container_width=True)
                        
                        max_wk = wk_grp.loc[wk_grp['불합격률(%)'].idxmax()]
                        min_wk = wk_grp.loc[wk_grp['불합격률(%)'].idxmin()]
                        insight_txt = (
                            f"주차별 최고 불합격률은 <strong>{max_wk['주차']} 주차({max_wk['불합격률(%)']}%, "
                            f"{int(max_wk['불합격건수'])}/{int(max_wk['접수건수'])}건)</strong>이며, "
                            f"최저 불합격률은 <strong>{min_wk['주차']} 주차({min_wk['불합격률(%)']}%)</strong>로 나타났습니다."
                        )
                        render_insight_box("WEEKLY TREND", insight_txt)

        # ==============================================================================
        # TAB 2: 리스크 집중 분석
        # ==============================================================================
        with tab2:
            if fail_item_rows > 0:
                st.markdown("#### 🎯 불합격 항목 분석: 발생 건수 vs 실시 대비 불합격률(%) & 누적 기여율")
                st.markdown("<p style='color:#9CA3AF; font-size:13px;'>단순 불합격 건수뿐만 아니라 해당 항목의 전체 실시 건수 대비 실제 불합격률(%)과 파레토 누적 기여율을 함께 분석합니다.</p>", unsafe_allow_html=True)
                
                item_stats = df_valid.groupby(reason_col).agg(
                    실시건수=('IS_FAIL', 'count'),
                    불합격건수=('IS_FAIL', 'sum')
                ).reset_index()
                item_stats = item_stats[item_stats['불합격건수'] > 0].sort_values('불합격건수', ascending=False).reset_index(drop=True)
                item_stats['실시대비_불합격률(%)'] = (item_stats['불합격건수'] / item_stats['실시건수'] * 100).round(1)
                item_stats['누적불합격'] = item_stats['불합격건수'].cumsum()
                item_stats['누적기여율(%)'] = (item_stats['누적불합격'] / fail_item_rows * 100).round(1)
                
                top10_stats = item_stats.head(10).copy()
                top10_stats.insert(0, '순위', [f"{i+1}위" for i in range(len(top10_stats))])
                
                fig_pareto = make_subplots(specs=[[{"secondary_y": True}]])
                fig_pareto.add_trace(
                    go.Bar(
                        x=top10_stats[reason_col], y=top10_stats['불합격건수'], name="불합격 건수(건)",
                        marker_color="#3B82F6", text=top10_stats['불합격건수'], textposition='outside',
                        textfont=dict(color='#F9FAFB', size=14, family='Arial Black')
                    ),
                    secondary_y=False
                )
                fig_pareto.add_trace(
                    go.Scatter(
                        x=top10_stats[reason_col], y=top10_stats['누적기여율(%)'], name="누적 기여율(%)",
                        mode='lines+markers+text', line=dict(color='#EF4444', width=3), marker=dict(size=8),
                        text=top10_stats['누적기여율(%)'].apply(lambda x: f"{x}%"), textposition='top center',
                        textfont=dict(color='#F87171', size=13)
                    ),
                    secondary_y=True
                )
                fig_pareto.update_layout(
                    template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                    height=430, margin=dict(t=40, b=20, l=10, r=10)
                )
                fig_pareto.update_yaxes(title_text="불합격 건수(건)", secondary_y=False, range=[0, max(top10_stats['불합격건수']) * 1.25])
                fig_pareto.update_yaxes(title_text="누적 기여율(%)", secondary_y=True, range=[0, 115], showgrid=False)
                st.plotly_chart(fig_pareto, use_container_width=True)
                
                display_cols = ['순위', reason_col, '실시건수', '불합격건수', '실시대비_불합격률(%)', '누적기여율(%)']
                display_stats = top10_stats[display_cols].rename(columns={reason_col: '시험항목'})
                st.dataframe(display_stats, use_container_width=True, hide_index=True)

                if len(top10_stats) >= 2:
                    top2_share = top10_stats.iloc[1]['누적기여율(%)']
                    high_rate_df = item_stats[item_stats['실시건수'] >= 10].sort_values('실시대비_불합격률(%)', ascending=False)
                    high_rate_txt = ""
                    if not high_rate_df.empty:
                        hr = high_rate_df.iloc[0]
                        high_rate_txt = (
                            f" 또한, 실시 10건 이상 기준 <strong>실시 대비 불합격률 1위는 '{hr[reason_col]}' "
                            f"({hr['실시대비_불합격률(%)']}%, {int(hr['불합격건수'])}/{int(hr['실시건수'])}건)</strong>입니다."
                        )
                    finding_txt = (
                        f"전체 불합격 {fail_item_rows}건 중 <strong>상위 2개 항목('{top10_stats.iloc[0][reason_col]}' "
                        f"{int(top10_stats.iloc[0]['불합격건수'])}건, '{top10_stats.iloc[1][reason_col]}' "
                        f"{int(top10_stats.iloc[1]['불합격건수'])}건)에 전체의 {top2_share}%가 집중</strong>되어 있습니다.{high_rate_txt}"
                    )
                    render_insight_box("KEY FINDING", finding_txt, border_color="#EF4444")

                col_c1, col_c2 = st.columns(2)
                with col_c1:
                    if category_col:
                        st.divider()
                        st.markdown("#### 👕 아이템(품목)별 불합격률 상위 (접수 5건 이상)")
                        if receipt_col:
                            cat_grp = df_valid.groupby(category_col).agg(
                                접수건수=(receipt_col, 'nunique'),
                                불합격건수=('IS_FAIL', lambda x: df_valid.loc[x.index][x][receipt_col].nunique())
                            ).reset_index()
                        else:
                            cat_grp = df_valid.groupby(category_col).agg(
                                접수건수=('IS_FAIL', 'count'),
                                불합격건수=('IS_FAIL', 'sum')
                            ).reset_index()
                        cat_grp = cat_grp[cat_grp['접수건수'] >= 5].copy()
                        if not cat_grp.empty:
                            cat_grp['불합격률(%)'] = (cat_grp['불합격건수'] / cat_grp['접수건수'] * 100).round(1)
                            cat_top = cat_grp.sort_values('불합격률(%)', ascending=False).head(10)
                            cat_top['라벨'] = cat_top.apply(
                                lambda r: f"{r['불합격률(%)']}% ({int(r['불합격건수'])}/{int(r['접수건수'])})", axis=1
                            )
                            
                            fig_cat = px.bar(
                                cat_top, x='불합격률(%)', y=category_col, orientation='h',
                                text='라벨', color='불합격률(%)', color_continuous_scale='Reds'
                            )
                            fig_cat.update_traces(textposition='outside', textfont=dict(size=13, color='#F9FAFB'))
                            fig_cat.update_layout(
                                template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                                coloraxis_showscale=False, xaxis_title="불합격률 (%)", yaxis_title="",
                                yaxis=dict(autorange="reversed"),
                                xaxis=dict(range=[0, max(cat_top['불합격률(%)']) * 1.35]),
                                height=420, margin=dict(t=10, b=10, l=10, r=20)
                            )
                            st.plotly_chart(fig_cat, use_container_width=True)

                with col_c2:
                    if standard_col:
                        st.divider()
                        st.markdown("#### 📜 제품표준별 불합격률 상위 (접수 5건 이상)")
                        if receipt_col:
                            std_grp = df_valid.groupby(standard_col).agg(
                                접수건수=(receipt_col, 'nunique'),
                                불합격건수=('IS_FAIL', lambda x: df_valid.loc[x.index][x][receipt_col].nunique())
                            ).reset_index()
                        else:
                            std_grp = df_valid.groupby(standard_col).agg(
                                접수건수=('IS_FAIL', 'count'),
                                불합격건수=('IS_FAIL', 'sum')
                            ).reset_index()
                        std_grp = std_grp[std_grp['접수건수'] >= 5].copy()
                        if not std_grp.empty:
                            std_grp['불합격률(%)'] = (std_grp['불합격건수'] / std_grp['접수건수'] * 100).round(1)
                            std_top = std_grp.sort_values('불합격률(%)', ascending=False).head(10)
                            std_top['라벨'] = std_top.apply(
                                lambda r: f"{r['불합격률(%)']}% ({int(r['불합격건수'])}/{int(r['접수건수'])})", axis=1
                            )
                            
                            fig_std = px.bar(
                                std_top, x='불합격률(%)', y=standard_col, orientation='h',
                                text='라벨', color='불합격률(%)', color_continuous_scale='Oranges'
                            )
                            fig_std.update_traces(textposition='outside', textfont=dict(size=13, color='#F9FAFB'))
                            fig_std.update_layout(
                                template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                                coloraxis_showscale=False, xaxis_title="불합격률 (%)", yaxis_title="",
                                yaxis=dict(autorange="reversed"),
                                xaxis=dict(range=[0, max(std_top['불합격률(%)']) * 1.35]),
                                height=420, margin=dict(t=10, b=10, l=10, r=20)
                            )
                            st.plotly_chart(fig_std, use_container_width=True)

        # ==============================================================================
        # TAB 3: 최다 불합격 항목 집중 분석
        # ==============================================================================
        with tab3:
            if fail_item_rows > 0:
                st.markdown("#### 🔬 최다 불합격 항목 심층 분석 (Drill-Down)")
                top_items_list = item_stats[reason_col].head(5).tolist()
                selected_item = st.selectbox("심층 분석할 주요 불합격 항목을 선택하세요 (기본값: 불합격 1위 항목)", top_items_list)
                
                df_sub = df_valid[df_valid[reason_col] == selected_item].copy()
                sub_total = len(df_sub)
                sub_fail = int(df_sub['IS_FAIL'].sum())
                sub_rate = (sub_fail / sub_total * 100) if sub_total > 0 else 0
                
                st.markdown(f"""
<div style="background: #1F2937; border-left: 6px solid #3B82F6; padding: 16px 22px; border-radius: 8px; margin-bottom: 20px;">
    <span style="font-size: 20px; font-weight: 800; color: #F9FAFB;">「{selected_item}」 집중 분석</span>
    <span style="margin-left: 16px; color: #F87171; font-weight: 700; font-size: 16px;">불합격률 {sub_rate:.1f}% (실시 {sub_total}건 중 불합격 {sub_fail}건)</span>
</div>
""", unsafe_allow_html=True)

                d_col1, d_col2 = st.columns(2)
                
                with d_col1:
                    target_dim = category_col if category_col else (blend_col if blend_col else None)
                    dim_label = "품목별" if category_col else ("혼용 조합별" if blend_col else None)
                    
                    if target_dim:
                        st.markdown(f"##### 📌 {dim_label} 「{selected_item}」 불합격률 (실시 2건 이상)")
                        d_grp = df_sub.groupby(target_dim).agg(
                            실시=('IS_FAIL', 'count'),
                            불합격=('IS_FAIL', 'sum')
                        ).reset_index()
                        d_grp = d_grp[d_grp['실시'] >= 2].copy()
                        if not d_grp.empty:
                            d_grp['불합격률(%)'] = (d_grp['불합격'] / d_grp['실시'] * 100).round(1)
                            d_grp = d_grp.sort_values(['불합격률(%)', '불합격'], ascending=[False, False]).head(8)
                            d_grp['라벨'] = d_grp.apply(
                                lambda r: f"{r['불합격률(%)']}% ({int(r['불합격'])}/{int(r['실시'])})", axis=1
                            )
                            
                            fig_d1 = px.bar(
                                d_grp, x='불합격률(%)', y=target_dim, orientation='h',
                                text='라벨', color='불합격률(%)', color_continuous_scale='Blues'
                            )
                            fig_d1.update_traces(textposition='outside', textfont=dict(size=13, color='#F9FAFB'))
                            fig_d1.update_layout(
                                template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                                coloraxis_showscale=False, xaxis_title="불합격률 (%)", yaxis_title="",
                                yaxis=dict(autorange="reversed"),
                                xaxis=dict(range=[0, max(d_grp['불합격률(%)']) * 1.35]),
                                height=380, margin=dict(t=10, b=10, l=10, r=20)
                            )
                            st.plotly_chart(fig_d1, use_container_width=True)
                        else:
                            st.info("실시 2건 이상인 세부 항목 데이터가 부족합니다.")
                    else:
                        st.info("품목 또는 혼용률 컬럼이 엑셀에 포함되어 있으면 세부 교차 차트가 자동 생성됩니다.")

                with d_col2:
                    st.markdown(f"##### 🏢 신청업체별 「{selected_item}」 불합격 현황 (상위 8개사)")
                    c_grp = df_sub.groupby(company_col).agg(
                        실시=('IS_FAIL', 'count'),
                        불합격=('IS_FAIL', 'sum')
                    ).reset_index()
                    c_grp = c_grp[c_grp['불합격'] > 0].copy()
                    if not c_grp.empty:
                        c_grp['불합격률(%)'] = (c_grp['불합격'] / c_grp['실시'] * 100).round(1)
                        c_grp = c_grp.sort_values(['불합격', '불합격률(%)'], ascending=[False, False]).head(8)
                        c_grp['라벨'] = c_grp.apply(
                            lambda r: f"{int(r['불합격'])}건 ({r['불합격률(%)']}%)", axis=1
                        )
                        
                        fig_d2 = px.bar(
                            c_grp, x='불합격', y=company_col, orientation='h',
                            text='라벨', color='불합격', color_continuous_scale='Teal'
                        )
                        fig_d2.update_traces(textposition='outside', textfont=dict(size=13, color='#F9FAFB'))
                        fig_d2.update_layout(
                            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                            coloraxis_showscale=False, xaxis_title="불합격 건수(건)", yaxis_title="",
                            yaxis=dict(autorange="reversed"),
                            xaxis=dict(range=[0, max(c_grp['불합격']) * 1.35]),
                            height=380, margin=dict(t=10, b=10, l=10, r=20)
                        )
                        st.plotly_chart(fig_d2, use_container_width=True)

                guide_sel = get_improvement_guide(selected_item)
                action_txt = (
                    f"<strong>▪ 주요 원인:</strong> {guide_sel['cause']}<br>"
                    f"<strong>▪ 공정 개선 대책:</strong> {guide_sel['action']}"
                )
                render_insight_box(f"TECHNICAL ACTION GUIDE · {selected_item}", action_txt, border_color="#10B981")

        # ==============================================================================
        # TAB 4: 신청업체별 현황 및 전체 개선 가이드
        # ==============================================================================
        with tab4:
            if fail_item_rows > 0:
                st.markdown("#### 🏢 신청업체별 의뢰 물량 및 불합격률 현황 (접수 5건 이상 상위 15개사)")
                if receipt_col:
                    comp_all = df_valid.groupby(company_col).agg(
                        총접수=(receipt_col, 'nunique'),
                        불합격접수=('IS_FAIL', lambda x: df_valid.loc[x.index][x][receipt_col].nunique())
                    ).reset_index()
                else:
                    comp_all = df_valid.groupby(company_col).agg(
                        총접수=('IS_FAIL', 'count'),
                        불합격접수=('IS_FAIL', 'sum')
                    ).reset_index()
                comp_all['불합격률(%)'] = (comp_all['불합격접수'] / comp_all['총접수'] * 100).round(1)
                
                comp_filtered = comp_all[comp_all['총접수'] >= 5].sort_values(
                    ['불합격률(%)', '불합격접수'], ascending=[False, False]
                ).head(15)
                if comp_filtered.empty:
                    comp_filtered = comp_all.sort_values('불합격접수', ascending=False).head(15)
                
                comp_filtered['라벨'] = comp_filtered.apply(
                    lambda r: f"{r['불합격률(%)']}% ({int(r['불합격접수'])}/{int(r['총접수'])}건)", axis=1
                )
                
                fig_comp_rate = px.bar(
                    comp_filtered, x='불합격률(%)', y=company_col, orientation='h',
                    text='라벨', color='불합격률(%)', color_continuous_scale='Reds'
                )
                fig_comp_rate.update_traces(textposition='outside', textfont=dict(size=14, color='#F9FAFB', family='Arial Black'))
                fig_comp_rate.update_layout(
                    template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                    coloraxis_showscale=False, xaxis_title="불합격률 (%)", yaxis_title="",
                    yaxis=dict(autorange="reversed", tickfont=dict(size=14)),
                    xaxis=dict(range=[0, max(comp_filtered['불합격률(%)']) * 1.3]),
                    height=520, margin=dict(t=10, b=20, l=10, r=30)
                )
                st.plotly_chart(fig_comp_rate, use_container_width=True)

                st.divider()

                # 전체 신청업체 불합격 순위 및 사유별 상세 내역
                st.markdown("#### 📋 전체 신청업체 불합격 순위 및 사유별 상세 내역")
                cross_tab = pd.crosstab(df_fail[company_col], df_fail[reason_col])
                cross_tab['총 불합격 건수'] = cross_tab.sum(axis=1)
                cross_tab = cross_tab.sort_values(by='총 불합격 건수', ascending=False)
                
                cross_tab.insert(0, '순위', [f"{i+1}위" for i in range(len(cross_tab))])
                cols = ['순위', '총 불합격 건수'] + [c for c in cross_tab.columns if c not in ['순위', '총 불합격 건수']]
                cross_tab = cross_tab[cols]
                cross_tab_display = cross_tab.reset_index().rename(columns={company_col: '신청업체명'})
                
                html_table = """
<style>
    .qa-full-table { width: 100%; border-collapse: collapse; background-color: #111827; color: #F9FAFB; font-size: 13px; border: 1px solid #374151; }
    .qa-full-table th { background-color: #1F2937; color: #F3F4F6; font-weight: 700; padding: 10px 4px; border: 1px solid #374151; text-align: center; line-height: 1.3; word-break: keep-all; }
    .qa-full-table td { padding: 8px 4px; border: 1px solid #374151; text-align: center; }
    .qa-full-table td.comp-col { text-align: left; padding-left: 10px; font-weight: 600; white-space: nowrap; }
    .qa-full-table td.rank-col { font-weight: 700; color: #60A5FA; white-space: nowrap; }
    .qa-full-table td.total-col { font-weight: 800; color: #F87171; background-color: rgba(239, 68, 68, 0.08); }
    .qa-full-table tr:hover td { background-color: #1E293B; }
    .zero-val { color: #4B5563; }
    .nonzero-val { color: #F9FAFB; font-weight: 700; }
</style>
<div style="width: 100%; overflow-x: auto;">
<table class="qa-full-table"><thead><tr>
"""
                for col in cross_tab_display.columns:
                    html_table += f"<th>{wrap_header_2lines(col)}</th>"
                html_table += "</tr></thead><tbody>"
                
                for _, row in cross_tab_display.iterrows():
                    html_table += "<tr>"
                    for col in cross_tab_display.columns:
                        val = row[col]
                        if col == '신청업체명':
                            html_table += f"<td class='comp-col'>{val}</td>"
                        elif col == '순위':
                            html_table += f"<td class='rank-col'>{val}</td>"
                        elif col == '총 불합격 건수':
                            html_table += f"<td class='total-col'>{val}</td>"
                        else:
                            html_table += "<td class='zero-val'>0</td>" if val == 0 else f"<td class='nonzero-val'>{val}</td>"
                    html_table += "</tr>"
                html_table += "</tbody></table></div>"
                st.markdown(html_table, unsafe_allow_html=True)

                st.divider()

                # 주요 불합격 항목별 품질 개선 가이드 (Top 10 기준)
                st.markdown("### 🛠️ 주요 불합격 항목별 품질 개선 가이드 (Top 10 기준)")
                top10_g = item_stats.head(10).reset_index(drop=True)
                for i, row in top10_g.iterrows():
                    item_name = row[reason_col]
                    count = int(row['불합격건수'])
                    rate = row['실시대비_불합격률(%)']
                    guide = get_improvement_guide(item_name)
                    badge_color = premium_colors[i % len(premium_colors)]
                    
                    card_html = (
                        f'<div style="background: #1F2937; border: 1px solid #374151; border-left: 6px solid {badge_color}; '
                        f'border-radius: 10px; padding: 18px 22px; margin-bottom: 14px;">'
                        f'<div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;">'
                        f'<div style="font-size: 18px; font-weight: 800; color: #F9FAFB;">'
                        f'<span style="color: {badge_color}; margin-right: 6px;">{i+1}위.</span> {item_name}</div>'
                        f'<div style="background: rgba(239, 68, 68, 0.15); color: #F87171; padding: 4px 12px; '
                        f'border-radius: 20px; font-size: 13px; font-weight: 700;">불합격 {count}건 (실시 대비 {rate}%)</div></div>'
                        f'<div style="font-size: 14px; color: #D1D5DB; margin-bottom: 6px; line-height: 1.5;">'
                        f'<strong style="color: #FBBF24;">▪ 주요 원인:</strong> {guide["cause"]}</div>'
                        f'<div style="font-size: 14px; color: #E5E7EB; line-height: 1.6;">'
                        f'<strong style="color: #34D399;">▪ 개선 대책:</strong> {guide["action"]}</div>'
                        f'</div>'
                    )
                    st.markdown(card_html, unsafe_allow_html=True)
            else:
                st.success("불합격 데이터가 존재하지 않습니다.")

    except Exception as e:
        st.error(f"데이터 처리 중 오류가 발생했습니다: {e}")
else:
    st.info("👈 좌측 상단의 사이드바를 열어 품질 시험 데이터 엑셀 파일을 업로드해 주세요.")
