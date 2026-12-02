import streamlit as st
import pandas as pd
import plotly.express as px
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
from io import BytesIO
from datetime import datetime
from supabase import create_client
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# 1. 페이지 기본 설정
st.set_page_config(
    page_title="다이소 품질 관리 대시보드",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Matplotlib 한글 폰트 설정 (Linux/Windows/Mac 환경 대응)
def setup_korean_font():
    font_candidates = [
        'NanumGothic', 'Malgun Gothic', 'AppleGothic', 'Noto Sans CJK KR', 'DejaVu Sans'
    ]
    available_fonts = {f.name for f in fm.fontManager.ttflist}
    for f_name in font_candidates:
        if f_name in available_fonts:
            plt.rcParams['font.family'] = f_name
            break
    plt.rcParams['axes.unicode_minus'] = False

setup_korean_font()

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

# 기본 품질 개선 가이드 마스터 데이터 (7번 탭 시트 초기값)
DEFAULT_GUIDES_LIST = [
    {
        "시험항목": "땀견뢰도",
        "주요 원인": "염색 후 수세(Soaping) 불충분으로 인한 미고착 잔류 염료 존재 및 고착제(Fixing Agent) 처리 미흡",
        "개선 대책": "① 염색 완료 후 충분한 열탕 수세(Soaping) 공정 강화 ② 원단 소재(면·폴리에스터·혼방)에 적합한 전용 고착제(Fixing Agent) 후처리 적용 ③ 농색(Dark Color) 원단의 경우 승화 견뢰도가 우수한 염료로 교체"
    },
    {
        "시험항목": "pH",
        "주요 원인": "정련·표백·염색 공정에서 사용된 강산 또는 강알칼리(가성소다 등) 약품의 중화 및 수세 부족",
        "개선 대책": "① 최종 수세 단계에서 유기산(초산·구연산 등)을 활용한 정확한 중화 공정(Neutralization) 실시 ② 건조 전 습윤 상태 원단의 간이 pH 체크리스트 의무화(중성 범위 pH 4.0~7.5 유지)"
    },
    {
        "시험항목": "필링",
        "주요 원인": "단섬유(Staple Fiber) 방적사의 꼬임(연수) 부족, 조직 밀도 저하 및 표면 마찰 저항성 미흡",
        "개선 대책": "① 원사 연수(Twist) 상향 조정 및 코마사(Combed Yarn) 등 장섬유 비율 확대 ② 편직·제직 밀도(Gauge) 상향 설계 ③ 항필링(Anti-Pilling) 특수 유연제 후가공 및 모소(Singeing)·효소 감량 처리 병행"
    },
    {
        "시험항목": "세탁견뢰도",
        "주요 원인": "원단 섬유 조성과 맞지 않는 염료 선정, 열처리(열고정) 온도 미달 및 이염(Staining) 방지 처리 부족",
        "개선 대책": "① 반응성 염료 또는 분산 염료의 고착 온도·시간 표준 준수 ② 배색 원단(흰색+농색) 조합 시 사전 이염 테스트 및 고착제 농도 상향 ③ 나일론·폴리 혼방 소재는 환원세정(Reduction Clearing) 필수 진행"
    },
    {
        "시험항목": "마찰견뢰도",
        "주요 원인": "원단 표면에 과도하게 잔류한 미고착 염료 및 나염(프린트) 바인더 경화 불량",
        "개선 대책": "① 습마찰 및 건마찰 개선용 특수 실리콘·우레탄계 마찰견뢰도 증진제 패딩(Padding) 처리 ② 안료 나염 시 바인더 배합 비율 상향 및 큐어링(열경화) 온도·시간 엄수"
    },
    {
        "시험항목": "세탁치수변화율",
        "주요 원인": "편직·제직 및 텐터(Tenter) 가공 시 과도한 장력(Over-feeding 부족)으로 인한 잔류 응력 발생",
        "개선 대책": "① 텐터 가공 시 오버피드(Over-feed) 비율을 높여 원단 수축 여유분 확보 ② 방축가공(Sanforizing) 또는 텀블 건조(Pre-shrinking) 공정 추가 ③ 재단 전 최소 24시간 이상 원단 자연 방치(Relaxation) 실시"
    },
    {
        "시험항목": "일광견뢰도",
        "주요 원인": "자외선(UV)에 취약한 형광증백제 또는 저견뢰도 염료 사용(특히 파스텔·형광·연한 색상)",
        "개선 대책": "① 일광 견뢰도 등급(4급 이상)이 검증된 내광성 전용 염료로 처방 변경 ② 염색 후처리 단계에서 자외선 흡수제(UV Absorber) 동시 처리"
    },
    {
        "시험항목": "폼알데하이드",
        "주요 원인": "구김 방지(수지 가공), 나염 바인더, 접착 심지 및 포장재에서 유래한 잔류 유리 폼알데하이드",
        "개선 대책": "① 논포르말린(Non-Formalin) 또는 초저포르말린 인증 수지·바인더·접착제 사용 ② 가공 후 열풍 건조 및 충분한 수세·환기 공정 거친 후 밀폐 포장"
    },
    {
        "시험항목": "납(Pb) 함유량",
        "주요 원인": "금속 부자재(단추·지퍼·리벳), PVC 코팅 원단, 도료(페인트) 및 안료 내 중금속 기준치 초과",
        "개선 대책": "① 무연(Lead-Free) 인증을 받은 검증된 부자재 협력사 원료로 즉시 교체 ② 도금·코팅 전 원재료 단계에서 XRF(형광X선분석기) 사전 스크리닝 검사 의무화"
    },
    {
        "시험항목": "굽힘강도",
        "주요 원인": "제품 구조 설계상 하중 집중 부위의 두께 부족, 재질 강성 미달 및 사출 성형 조건 불량",
        "개선 대책": "① 하중이 가해지는 연결부·프레임의 리브(Rib) 보강 설계 및 살두께 증대 ② 내충격성·강성이 우수한 엔지니어링 플라스틱 또는 고강도 합금 소재로 변경"
    },
    {
        "시험항목": "손잡이와 대의 강도",
        "주요 원인": "손잡이와 본체(대) 결합부의 용접·리벳·나사 체결 강도 부족 및 접합 면적 협소",
        "개선 대책": "① 접합부 이중 리벳 체결 또는 용접 비드 두께 강화 ② 손잡이 삽입 깊이 연장 및 연결 브라켓 보강 구조 적용"
    },
    {
        "시험항목": "손세탁 후 외관",
        "주요 원인": "심지 박리, 부자재 탈락·변색, 봉제선 울음(Puckering) 및 원단 표면 보풀·변형 발생",
        "개선 대책": "① 접착 심지 프레스 온도·압력·시간 표준화 및 세탁 내구성 테스트 ② 봉제 장력 완화 및 번수 조정으로 봉제선 울음 방지"
    }
]

# 세션 상태에 품질 개선 가이드 시트 초기화
if "guide_sheet_df" not in st.session_state:
    st.session_state["guide_sheet_df"] = pd.DataFrame(DEFAULT_GUIDES_LIST)

# 7번 탭 시트에서 실시간 개선 가이드 조회 함수
def get_improvement_guide(item_name):
    df_g = st.session_state.get("guide_sheet_df", pd.DataFrame(DEFAULT_GUIDES_LIST))
    target = str(item_name).strip()
    
    # 1순위: 정확히 일치하는 항목 검색
    for _, row in df_g.iterrows():
        key = str(row.get("시험항목", "")).strip()
        if key and key == target:
            return {
                "cause": str(row.get("주요 원인", "")).strip(),
                "action": str(row.get("개선 대책", "")).strip()
            }
            
    # 2순위: 부분 일치하는 항목 검색
    for _, row in df_g.iterrows():
        key = str(row.get("시험항목", "")).strip()
        if key and (key in target or target in key):
            return {
                "cause": str(row.get("주요 원인", "")).strip(),
                "action": str(row.get("개선 대책", "")).strip()
            }
            
    return {
        "cause": "원부자재 물성 기준 미달, 가공 공정 조건 편차 또는 완제품 출고 전 사전 품질 검증 누락",
        "action": "① 불합격 로트(Lot) 즉시 격리 및 전수 선별 작업 실시 ② 원부자재 입고 단계 시험성적서(COA) 검증 강화 및 생산 공정 표준(SOP) 재정비"
    }

# 시험항목 헤더 2줄 줄바꿈 헬퍼 함수
def wrap_header_2lines(text):
    t = str(text).strip()
    if t in ['신청업체명', '순위', '총 불합격 건수']:
        if t == '총 불합격 건수':
            return '총 불합격<br>건수'
        return t
    if ' ' in t:
        parts = t.split(' ', 1)
        return f"{parts[0]}<br>{parts[1]}"
    if len(t) >= 5:
        mid = (len(t) + 1) // 2
        return f"{t[:mid]}<br>{t[mid:]}"
    return t

# ==============================================================================
# 고해상도 차트 PNG 이미지 생성 헬퍼 (PPT 슬라이드 삽입용)
# ==============================================================================
def create_chart_images(fail_summary_pie, top10_reasons, comp_pie_df, company_col):
    palette = ['#2563EB', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#06B6D4', '#F97316', '#14B8A6', '#6366F1']

    # 1) 불합격 항목 점유율 도넛 차트 PNG
    fig1, ax1 = plt.subplots(figsize=(6.2, 4.3), dpi=180)
    labels1 = fail_summary_pie['불합격 항목'].tolist()
    sizes1 = fail_summary_pie['발생 건수'].tolist()
    colors1 = [palette[i % len(palette)] if lbl != '기타' else '#64748B' for i, lbl in enumerate(labels1)]
    
    wedges, texts, autotexts = ax1.pie(
        sizes1, labels=None, autopct='%1.1f%%', startangle=90, counterclock=False,
        colors=colors1, pctdistance=0.76,
        wedgeprops=dict(width=0.45, edgecolor='white', linewidth=2)
    )
    for at in autotexts:
        at.set_color('white')
        at.set_fontsize(9)
        at.set_weight('bold')
    ax1.legend(wedges, [f"{l} ({s}건)" for l, s in zip(labels1, sizes1)], loc="center left", bbox_to_anchor=(0.95, 0.5), frameon=False, fontsize=9)
    ax1.set_title("불합격 항목별 점유율", fontsize=12, fontweight='bold', color='#0F172A', pad=10)
    plt.tight_layout()
    buf1 = BytesIO()
    fig1.savefig(buf1, format='png', bbox_inches='tight', transparent=True)
    plt.close(fig1)
    buf1.seek(0)

    # 2) Top 10 불합격 빈도 가로 막대 차트 PNG
    fig2, ax2 = plt.subplots(figsize=(6.5, 4.3), dpi=180)
    df_b = top10_reasons.iloc[::-1].reset_index(drop=True)
    y_labels = [f"{len(df_b)-i}. {r['불합격 항목']}" for i, r in df_b.iterrows()]
    x_vals = df_b['발생 건수'].tolist()
    bars = ax2.barh(y_labels, x_vals, color='#2563EB', height=0.6)
    ax2.set_xlim(0, max(x_vals) * 1.25 if x_vals else 10)
    ax2.spines['top'].set_visible(False)
    ax2.spines['right'].set_visible(False)
    ax2.spines['bottom'].set_color('#CBD5E1')
    ax2.spines['left'].set_color('#CBD5E1')
    ax2.tick_params(axis='both', labelsize=9, colors='#1E293B')
    for bar, val in zip(bars, x_vals):
        ax2.text(val + max(x_vals)*0.02, bar.get_y() + bar.get_height()/2, f"{int(val)}건", va='center', fontsize=9, fontweight='bold', color='#DC2626')
    ax2.set_title("주요 불합격 빈도 순위 (Top 10)", fontsize=12, fontweight='bold', color='#0F172A', pad=10)
    plt.tight_layout()
    buf2 = BytesIO()
    fig2.savefig(buf2, format='png', bbox_inches='tight', transparent=True)
    plt.close(fig2)
    buf2.seek(0)

    # 3) 신청업체별 불합격 현황 차트 PNG
    fig3, ax3 = plt.subplots(figsize=(6.2, 4.3), dpi=180)
    labels3 = comp_pie_df[company_col].tolist()
    sizes3 = comp_pie_df['불합격 건수'].tolist()
    colors3 = [palette[i % len(palette)] if lbl != '기타' else '#64748B' for i, lbl in enumerate(labels3)]
    
    wedges3, _, autotexts3 = ax3.pie(
        sizes3, labels=None, autopct='%1.1f%%', startangle=90, counterclock=False,
        colors=colors3, pctdistance=0.76,
        wedgeprops=dict(width=0.45, edgecolor='white', linewidth=2)
    )
    for at in autotexts3:
        at.set_color('white')
        at.set_fontsize(9)
        at.set_weight('bold')
    short_labels3 = [f"{str(l)[:12]} ({s}건)" for l, s in zip(labels3, sizes3)]
    ax3.legend(wedges3, short_labels3, loc="center left", bbox_to_anchor=(0.95, 0.5), frameon=False, fontsize=9)
    ax3.set_title("신청업체별 불합격 비중 (Top 6 및 기타)", fontsize=12, fontweight='bold', color='#0F172A', pad=10)
    plt.tight_layout()
    buf3 = BytesIO()
    fig3.savefig(buf3, format='png', bbox_inches='tight', transparent=True)
    plt.close(fig3)
    buf3.seek(0)

    return buf1, buf2, buf3

# ==============================================================================
# 보고서 1) 차트 이미지가 포함된 고품격 PPT 생성 (.pptx)
# ==============================================================================
def build_visual_pptx(category_title, total_rows, pass_count, fail_count, fail_rate, fail_summary_pie, top10_reasons, company_fails, comp_pie_df, company_col):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]
    today_str = datetime.now().strftime("%Y.%m.%d")

    NAVY = RGBColor(15, 23, 42)
    DARK_BLUE = RGBColor(30, 58, 138)
    ACCENT_BLUE = RGBColor(37, 99, 235)
    RED = RGBColor(220, 38, 38)
    GREEN = RGBColor(5, 150, 105)
    PURPLE = RGBColor(124, 58, 237)
    WHITE = RGBColor(255, 255, 255)
    LIGHT_BG = RGBColor(248, 250, 252)
    BORDER_GRAY = RGBColor(203, 213, 225)
    TEXT_DARK = RGBColor(30, 41, 59)
    TEXT_MUTED = RGBColor(100, 116, 139)

    img_pie, img_bar, img_comp = create_chart_images(fail_summary_pie, top10_reasons, comp_pie_df, company_col)

    def add_header(slide, title_text):
        bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.95))
        bar.fill.solid()
        bar.fill.fore_color.rgb = NAVY
        bar.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.2), Inches(9.5), Inches(0.55))
        p = tb.text_frame.paragraphs[0]
        p.text = title_text
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = WHITE

        tb_r = slide.shapes.add_textbox(Inches(9.8), Inches(0.28), Inches(2.95), Inches(0.4))
        p_r = tb_r.text_frame.paragraphs[0]
        p_r.text = f"FITI Testing & Research | {today_str}"
        p_r.alignment = PP_ALIGN.RIGHT
        p_r.font.size = Pt(10.5)
        p_r.font.color.rgb = RGBColor(148, 163, 184)

    # [슬라이드 1] 표지 및 종합 KPI
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(3.6))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = NAVY
    bg1.line.fill.background()

    t_box = s1.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(11.7), Inches(2.2))
    tf1 = t_box.text_frame
    p_sub = tf1.paragraphs[0]
    p_sub.text = "QUALITY ASSURANCE & TESTING INSIGHT REPORT"
    p_sub.font.size = Pt(13)
    p_sub.font.bold = True
    p_sub.font.color.rgb = RGBColor(96, 165, 250)

    p_main = tf1.add_paragraph()
    p_main.text = f"{category_title} 품질(QA) 심층 분석 보고서"
    p_main.font.size = Pt(34)
    p_main.font.bold = True
    p_main.font.color.rgb = WHITE
    p_main.space_before = Pt(8)

    p_date = tf1.add_paragraph()
    p_date.text = f"발행기관: FITI시험연구원 (상해지사)   |   보고일자: {today_str}"
    p_date.font.size = Pt(14)
    p_date.font.color.rgb = RGBColor(203, 213, 225)
    p_date.space_before = Pt(12)

    kpi_items = [
        ("총 검사 진행 건수", f"{total_rows:,} 건", ACCENT_BLUE),
        ("최종 합격 건수", f"{pass_count:,} 건", GREEN),
        ("최종 불합격 건수", f"{fail_count:,} 건", RED),
        ("종합 불합격률", f"{fail_rate:.1f} %", PURPLE)
    ]
    for idx, (k_label, k_val, k_color) in enumerate(kpi_items):
        left = Inches(0.8 + idx * 3.0)
        card = s1.shapes.add_shape(1, left, Inches(4.15), Inches(2.75), Inches(2.3))
        card.fill.solid()
        card.fill.fore_color.rgb = LIGHT_BG
        card.line.color.rgb = BORDER_GRAY

        top_strip = s1.shapes.add_shape(1, left, Inches(4.15), Inches(2.75), Inches(0.12))
        top_strip.fill.solid()
        top_strip.fill.fore_color.rgb = k_color
        top_strip.line.fill.background()

        c_tb = s1.shapes.add_textbox(left + Inches(0.2), Inches(4.45), Inches(2.35), Inches(1.8))
        ctf = c_tb.text_frame
        kp1 = ctf.paragraphs[0]
        kp1.text = k_label
        kp1.font.size = Pt(14)
        kp1.font.bold = True
        kp1.font.color.rgb = TEXT_MUTED

        kp2 = ctf.add_paragraph()
        kp2.text = k_val
        kp2.font.size = Pt(30)
        kp2.font.bold = True
        kp2.font.color.rgb = k_color
        kp2.space_before = Pt(16)

    # [슬라이드 2] 불합격 항목 점유율 및 Top 10 차트 시각화
    s2 = prs.slides.add_slide(blank_layout)
    add_header(s2, f"1. [{category_title}] 불합격 항목별 점유율 및 주요 빈도 순위")

    c_box1 = s2.shapes.add_shape(1, Inches(0.5), Inches(1.2), Inches(6.0), Inches(4.6))
    c_box1.fill.solid()
    c_box1.fill.fore_color.rgb = LIGHT_BG
    c_box1.line.color.rgb = BORDER_GRAY
    s2.shapes.add_picture(img_pie, Inches(0.6), Inches(1.3), width=Inches(5.8))

    c_box2 = s2.shapes.add_shape(1, Inches(6.8), Inches(1.2), Inches(6.0), Inches(4.6))
    c_box2.fill.solid()
    c_box2.fill.fore_color.rgb = LIGHT_BG
    c_box2.line.color.rgb = BORDER_GRAY
    s2.shapes.add_picture(img_bar, Inches(6.9), Inches(1.3), width=Inches(5.8))

    # 하단 Key Finding 콜아웃 박스
    top1_nm = top10_reasons.iloc[0]['불합격 항목']
    top1_cnt = int(top10_reasons.iloc[0]['발생 건수'])
    top1_shr = top10_reasons.iloc[0]['점유율(%)']
    kf_box = s2.shapes.add_shape(1, Inches(0.5), Inches(6.0), Inches(12.3), Inches(1.1))
    kf_box.fill.solid()
    kf_box.fill.fore_color.rgb = RGBColor(239, 246, 255)
    kf_box.line.color.rgb = ACCENT_BLUE

    kf_tb = s2.shapes.add_textbox(Inches(0.75), Inches(6.12), Inches(11.8), Inches(0.85))
    kf_p = kf_tb.text_frame.paragraphs[0]
    kf_p.text = f"💡 KEY FINDING: 전체 불합격 {fail_count:,}건 중 최다 불합격 항목은 '{top1_nm}' ({top1_cnt}건, 점유율 {top1_shr}%)으로 확인되었으며, 상위 집중 항목에 대한 공정 관리가 시급합니다."
    kf_p.font.size = Pt(13)
    kf_p.font.bold = True
    kf_p.font.color.rgb = DARK_BLUE

    # [슬라이드 3] 신청업체별 불합격 현황 차트 + 상위 10개사 요약표
    s3 = prs.slides.add_slide(blank_layout)
    add_header(s3, f"2. [{category_title}] 신청업체별 불합격 발생 현황 및 순위")

    c_box3 = s3.shapes.add_shape(1, Inches(0.5), Inches(1.25), Inches(6.1), Inches(5.7))
    c_box3.fill.solid()
    c_box3.fill.fore_color.rgb = LIGHT_BG
    c_box3.line.color.rgb = BORDER_GRAY
    s3.shapes.add_picture(img_comp, Inches(0.6), Inches(1.7), width=Inches(5.9))

    top10_c = company_fails.head(10).reset_index(drop=True)
    t_rows = len(top10_c) + 1
    tbl_s3 = s3.shapes.add_table(t_rows, 3, Inches(6.9), Inches(1.25), Inches(5.9), Inches(0.48 * t_rows)).table
    tbl_s3.columns[0].width = Inches(0.9)
    tbl_s3.columns[1].width = Inches(3.5)
    tbl_s3.columns[2].width = Inches(1.5)

    for ci, h_txt in enumerate(["순위", "신청업체명", "불합격 건수"]):
        cell = tbl_s3.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = DARK_BLUE
        p = cell.text_frame.paragraphs[0]
        p.text = h_txt
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

    for ri, r in top10_c.iterrows():
        vals = [f"{ri+1}위", str(r[company_col]), f"{int(r['불합격 건수'])} 건"]
        for ci, v in enumerate(vals):
            cell = tbl_s3.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = LIGHT_BG if ri % 2 == 1 else WHITE
            p = cell.text_frame.paragraphs[0]
            p.text = v
            p.font.size = Pt(11.5)
            p.font.bold = (ci in [0, 2])
            p.font.color.rgb = RED if ci == 2 else TEXT_DARK
            p.alignment = PP_ALIGN.LEFT if ci == 1 else PP_ALIGN.CENTER

    # [슬라이드 4~5] 7번 탭 시트 연동 품질 개선 솔루션
    top6_guides = top10_reasons.head(6).reset_index(drop=True)
    for page_idx in range(0, len(top6_guides), 3):
        s_g = prs.slides.add_slide(blank_layout)
        s_num = 3 + (page_idx // 3)
        add_header(s_g, f"{s_num}. [{category_title}] 주요 불합격 항목별 품질 개선 솔루션 (CAPA)")

        chunk = top6_guides.iloc[page_idx:page_idx+3]
        for idx_in_p, (orig_i, r) in enumerate(chunk.iterrows()):
            item_nm = str(r['불합격 항목'])
            cnt = int(r['발생 건수'])
            shr = r['점유율(%)']
            g = get_improvement_guide(item_nm)

            y_top = Inches(1.25 + idx_in_p * 1.98)
            box = s_g.shapes.add_shape(1, Inches(0.6), y_top, Inches(12.13), Inches(1.82))
            box.fill.solid()
            box.fill.fore_color.rgb = LIGHT_BG
            box.line.color.rgb = BORDER_GRAY

            tb_g = s_g.shapes.add_textbox(Inches(0.8), y_top + Inches(0.1), Inches(11.7), Inches(1.65))
            tf_g = tb_g.text_frame
            tf_g.word_wrap = True

            p1 = tf_g.paragraphs[0]
            p1.text = f"■ {orig_i+1}위. {item_nm}  (불합격 {cnt}건 / 점유율 {shr}%)"
            p1.font.size = Pt(14.5)
            p1.font.bold = True
            p1.font.color.rgb = DARK_BLUE

            p2 = tf_g.add_paragraph()
            p2.text = f"• 주요 발생 원인: {g['cause']}"
            p2.font.size = Pt(12)
            p2.font.color.rgb = TEXT_DARK
            p2.space_before = Pt(4)

            p3 = tf_g.add_paragraph()
            p3.text = f"• 현장 개선 대책: {g['action']}"
            p3.font.size = Pt(12)
            p3.font.bold = True
            p3.font.color.rgb = GREEN
            p3.space_before = Pt(4)

    buf = BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()

# ==============================================================================
# 보고서 2) 1페이지 요약 인포그래픽 PDF/인쇄 리포트 생성 (.html)
# ==============================================================================
def build_onepage_infographic_html(category_title, total_rows, pass_count, fail_count, fail_rate, top10_reasons, company_fails, company_col):
    today_str = datetime.now().strftime("%Y.%m.%d")
    top5 = top10_reasons.head(5).reset_index(drop=True)
    max_v = top5['발생 건수'].max() if not top5.empty else 1

    bars_html = ""
    for i, r in top5.iterrows():
        w_pct = int((r['발생 건수'] / max_v) * 100)
        bars_html += f"""
        <div style="margin-bottom:8px;">
            <div style="display:flex; justify-content:space-between; font-size:11.5px; font-weight:700; margin-bottom:2px;">
                <span>{i+1}위. {r['불합격 항목']}</span>
                <span style="color:#DC2626;">{int(r['발생 건수'])}건 ({r['점유율(%)']}%)</span>
            </div>
            <div style="background:#E2E8F0; height:10px; border-radius:5px;">
                <div style="background:#2563EB; height:10px; border-radius:5px; width:{w_pct}%;"></div>
            </div>
        </div>
        """

    comp_rows = ""
    for i, r in company_fails.head(5).iterrows():
        cnt = int(r['불합격 건수'])
        shr = round(cnt / fail_count * 100, 1) if fail_count > 0 else 0
        comp_rows += f"<tr><td style='font-weight:700; color:#1E3A8A;'>{i+1}</td><td style='text-align:left; font-weight:600;'>{r[company_col]}</td><td style='color:#DC2626; font-weight:700;'>{cnt}건</td><td>{shr}%</td></tr>"

    capa_html = ""
    for i, r in top10_reasons.head(3).iterrows():
        nm = r['불합격 항목']
        g = get_improvement_guide(nm)
        capa_html += f"""
        <div style="background:#F8FAFC; border:1px solid #CBD5E1; border-left:4px solid #10B981; border-radius:6px; padding:8px 12px; margin-bottom:8px;">
            <div style="font-size:12px; font-weight:800; color:#0F172A;">{i+1}위. {nm} ({int(r['발생 건수'])}건)</div>
            <div style="font-size:11px; color:#334155; margin-top:2px;"><strong>원인:</strong> {g['cause']}</div>
            <div style="font-size:11px; color:#065F46; margin-top:2px;"><strong>대책:</strong> {g['action']}</div>
        </div>
        """

    top2_share = top10_reasons.head(2)['점유율(%)'].sum() if len(top10_reasons) >= 2 else (top10_reasons.iloc[0]['점유율(%)'] if len(top10_reasons)==1 else 0)

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>{category_title} 1페이지 요약 인포그래픽 리포트</title>
<style>
    @page {{ size: A4 landscape; margin: 8mm; }}
    body {{ font-family: 'Malgun Gothic', sans-serif; margin: 0; padding: 16px; background: #E2E8F0; color: #1E293B; }}
    .sheet {{ width: 277mm; min-height: 190mm; margin: 0 auto; background: #FFFFFF; padding: 18px 22px; box-sizing: border-box; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); }}
    .top-bar {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 3px solid #0F172A; padding-bottom: 8px; margin-bottom: 12px; }}
    .kpi-row {{ display: flex; gap: 12px; margin-bottom: 12px; }}
    .kpi {{ flex: 1; background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 6px; padding: 10px 14px; }}
    .grid-2 {{ display: flex; gap: 16px; margin-bottom: 12px; }}
    .box {{ flex: 1; border: 1px solid #CBD5E1; border-radius: 6px; padding: 12px; }}
    h3 {{ font-size: 13px; color: #0F172A; margin: 0 0 8px 0; border-left: 3px solid #2563EB; padding-left: 8px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 11px; }}
    th, td {{ border: 1px solid #E2E8F0; padding: 5px; text-align: center; }}
    th {{ background: #1E293B; color: white; }}
    @media print {{
        body {{ background: white; padding: 0; }}
        .sheet {{ box-shadow: none; width: 100%; padding: 0; }}
        .no-print {{ display: none; }}
    }}
</style>
</head>
<body>
<div class="no-print" style="max-width:277mm; margin:0 auto 10px auto; background:#1E293B; color:white; padding:10px 16px; border-radius:6px; display:flex; justify-content:space-between; align-items:center;">
    <span style="font-size:13px;">📄 <strong>A4 1페이지 요약 인포그래픽</strong>입니다. 우측 버튼을 눌러 PDF로 저장하세요.</span>
    <button onclick="window.print()" style="background:#3B82F6; color:white; border:none; padding:7px 16px; border-radius:5px; font-weight:700; cursor:pointer;">🖨️ 1페이지 PDF 저장 / 인쇄</button>
</div>
<div class="sheet">
    <div class="top-bar">
        <div>
            <span style="font-size:10px; font-weight:800; color:#2563EB; letter-spacing:1px;">EXECUTIVE ONE-PAGE QUALITY BRIEF</span>
            <div style="font-size:20px; font-weight:900; color:#0F172A;">📦 {category_title} 품질(QA) 현황 1페이지 요약 보고서</div>
        </div>
        <div style="text-align:right; font-size:11px; color:#475569;">
            <strong>FITI시험연구원 상해지사</strong> | 기준일: {today_str}
        </div>
    </div>

    <div class="kpi-row">
        <div class="kpi" style="border-top:3px solid #2563EB;"><div style="font-size:11px; color:#64748B; font-weight:700;">총 검사 진행</div><div style="font-size:22px; font-weight:900; color:#0F172A;">{total_rows:,}건</div></div>
        <div class="kpi" style="border-top:3px solid #10B981;"><div style="font-size:11px; color:#64748B; font-weight:700;">최종 합격</div><div style="font-size:22px; font-weight:900; color:#059669;">{pass_count:,}건</div></div>
        <div class="kpi" style="border-top:3px solid #EF4444;"><div style="font-size:11px; color:#64748B; font-weight:700;">최종 불합격</div><div style="font-size:22px; font-weight:900; color:#DC2626;">{fail_count:,}건</div></div>
        <div class="kpi" style="border-top:3px solid #8B5CF6;"><div style="font-size:11px; color:#64748B; font-weight:700;">종합 불합격률</div><div style="font-size:22px; font-weight:900; color:#7C3AED;">{fail_rate:.1f}%</div></div>
    </div>

    <div style="background:#EFF6FF; border:1px solid #BFDBFE; border-left:4px solid #2563EB; padding:8px 12px; border-radius:5px; font-size:12px; color:#1E3A8A; font-weight:700; margin-bottom:12px;">
        💡 핵심 인사이트: 전체 불합격 {fail_count:,}건 중 상위 2개 핵심 항목에 전체의 {top2_share:.1f}%가 집중되어 있으므로 사전 원부자재 검증 및 공정 개선이 필수적입니다.
    </div>

    <div class="grid-2">
        <div class="box">
            <h3>1. 주요 불합격 항목 Top 5</h3>
            {bars_html}
        </div>
        <div class="box">
            <h3>2. 불합격 다발 신청업체 Top 5</h3>
            <table>
                <thead><tr><th style="width:40px;">순위</th><th>신청업체명</th><th style="width:70px;">불합격</th><th style="width:60px;">비중</th></tr></thead>
                <tbody>{comp_rows}</tbody>
            </table>
        </div>
    </div>

    <div>
        <h3>3. 핵심 불합격 항목별 시정조치(CAPA) 가이드</h3>
        {capa_html}
    </div>
</div>
</body>
</html>"""
    return html.encode("utf-8")

# ==============================================================================
# 보고서 3) 업체별 개별 맞춤형 품질 분석 및 개선 요청서 생성 (.html)
# ==============================================================================
def build_vendor_custom_report(category_title, vendor_name, df_vendor_all, df_vendor_fail, reason_col):
    today_str = datetime.now().strftime("%Y년 %m월 %d일")
    v_total = len(df_vendor_all)
    v_fail = len(df_vendor_fail)
    v_pass = v_total - v_fail
    v_rate = (v_fail / v_total * 100) if v_total > 0 else 0

    v_reasons = df_vendor_fail[reason_col].value_counts().reset_index()
    v_reasons.columns = ['불합격 항목', '발생 건수']
    v_reasons['비중(%)'] = (v_reasons['발생 건수'] / v_fail * 100).round(1) if v_fail > 0 else 0

    reason_rows = ""
    capa_cards = ""
    for i, r in v_reasons.iterrows():
        nm = r['불합격 항목']
        cnt = int(r['발생 건수'])
        shr = r['비중(%)']
        g = get_improvement_guide(nm)
        reason_rows += f"<tr><td style='font-weight:700; color:#1E3A8A;'>{i+1}위</td><td style='text-align:left; font-weight:700;'>{nm}</td><td style='color:#DC2626; font-weight:800;'>{cnt}건</td><td>{shr}%</td></tr>"
        capa_cards += f"""
        <div style="border:1px solid #CBD5E1; border-left:5px solid #2563EB; border-radius:8px; padding:14px 18px; margin-bottom:12px; background:#F8FAFC; page-break-inside:avoid;">
            <div style="display:flex; justify-content:space-between; margin-bottom:6px;">
                <strong style="font-size:15px; color:#0F172A;">[{i+1}순위 시정항목] {nm}</strong>
                <span style="background:#FEE2E2; color:#B91C1C; padding:2px 10px; border-radius:12px; font-size:12px; font-weight:700;">귀사 불합격 {cnt}건 ({shr}%)</span>
            </div>
            <div style="font-size:13px; color:#334155; margin-bottom:4px;"><strong>▪ 주요 발생 원인:</strong> {g['cause']}</div>
            <div style="font-size:13px; color:#065F46;"><strong>▪ 권장 공정 개선 대책:</strong> {g['action']}</div>
        </div>
        """

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>[{vendor_name}] 개별 품질(QA) 분석 및 시정조치 요청서</title>
<style>
    body {{ font-family: 'Malgun Gothic', sans-serif; color: #1E293B; margin: 0; padding: 30px; background: #FFFFFF; }}
    .container {{ max-width: 960px; margin: 0 auto; }}
    .header {{ border-bottom: 3px solid #0F172A; padding-bottom: 14px; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: flex-end; }}
    .kpi-grid {{ display: flex; gap: 14px; margin-bottom: 24px; }}
    .kpi-card {{ flex: 1; border: 1px solid #CBD5E1; border-radius: 8px; padding: 16px; background: #F8FAFC; }}
    h2 {{ font-size: 17px; color: #0F172A; border-left: 4px solid #2563EB; padding-left: 10px; margin-top: 26px; margin-bottom: 12px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; margin-bottom: 20px; }}
    th, td {{ border: 1px solid #CBD5E1; padding: 9px; text-align: center; }}
    th {{ background: #1E293B; color: #FFFFFF; }}
    @media print {{
        body {{ padding: 0; }}
        .no-print {{ display: none; }}
    }}
</style>
</head>
<body>
<div class="container">
    <div class="no-print" style="background:#EFF6FF; border:1px solid #BFDBFE; padding:12px 16px; border-radius:8px; margin-bottom:20px; display:flex; justify-content:space-between; align-items:center;">
        <span style="font-size:13px; color:#1E40AF; font-weight:700;">🏢 [{vendor_name}] 전용 맞춤형 품질 피드백 리포트입니다. PDF 저장 후 업체에 바로 발송하세요.</span>
        <button onclick="window.print()" style="background:#2563EB; color:white; border:none; padding:8px 16px; border-radius:6px; font-weight:700; cursor:pointer;">🖨️ PDF 저장 / 인쇄하기</button>
    </div>

    <div class="header">
        <div>
            <div style="font-size:11px; font-weight:800; color:#2563EB; letter-spacing:1px;">VENDOR QUALITY FEEDBACK & CAPA REPORT ({category_title})</div>
            <div style="font-size:24px; font-weight:900; color:#0F172A; margin-top:4px;">📋 [{vendor_name}] 품질 시험 분석 및 개선 가이드</div>
        </div>
        <div style="text-align:right; font-size:12px; color:#475569;">
            <strong>FITI Testing & Research Institute</strong><br>발행일자: {today_str}
        </div>
    </div>

    <div style="background:#F1F5F9; border-radius:8px; padding:14px 18px; margin-bottom:20px; font-size:13px; line-height:1.6;">
        귀사의 지속적인 품질 향상과 무결점 납품 지원에 감사드립니다.<br>
        본 리포트는 <strong>[{category_title}]</strong> 의뢰 건 중 <strong>{vendor_name}</strong>의 시험 결과를 심층 분석한 자료로, 불합격 발생 항목에 대한 근본 원인 파악 및 공정 개선(CAPA) 수립에 활용해 주시기 바랍니다.
    </div>

    <div class="kpi-grid">
        <div class="kpi-card" style="border-top:4px solid #2563EB;"><div style="font-size:12px; color:#64748B; font-weight:700;">귀사 총 의뢰 건수</div><div style="font-size:26px; font-weight:900; margin-top:4px;">{v_total:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #059669;"><div style="font-size:12px; color:#64748B; font-weight:700;">합격 건수</div><div style="font-size:26px; font-weight:900; color:#059669; margin-top:4px;">{v_pass:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #DC2626;"><div style="font-size:12px; color:#64748B; font-weight:700;">불합격 건수</div><div style="font-size:26px; font-weight:900; color:#DC2626; margin-top:4px;">{v_fail:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #7C3AED;"><div style="font-size:12px; color:#64748B; font-weight:700;">귀사 불합격률</div><div style="font-size:26px; font-weight:900; color:#7C3AED; margin-top:4px;">{v_rate:.1f} %</div></div>
    </div>

    <h2>1. 귀사 주요 불합격 시험항목 상세 내역</h2>
    <table>
        <thead><tr><th style="width:70px;">순위</th><th>불합격 시험항목</th><th style="width:120px;">발생 건수</th><th style="width:120px;">불합격 내 비중</th></tr></thead>
        <tbody>{reason_rows}</tbody>
    </table>

    <h2>2. 불합격 항목별 기술 원인 분석 및 현장 개선 솔루션</h2>
    {capa_cards}
</div>
</body>
</html>"""
    return html.encode("utf-8")

# ==============================================================================
# 공통 대시보드 렌더링 함수 (1~5번 카테고리 탭 공용)
# ==============================================================================
def render_qa_dashboard(df_sub, df_fail_sub, reason_col, company_col, key_prefix, category_title):
    total_rows = len(df_sub)
    fail_count = len(df_fail_sub)
    pass_count = total_rows - fail_count
    fail_rate = (fail_count / total_rows * 100) if total_rows > 0 else 0

    if total_rows == 0:
        st.info(f"'{category_title}' 카테고리에 해당하는 검사 데이터가 없습니다.")
        return

    if fail_count > 0:
        fail_summary = df_fail_sub[reason_col].value_counts().reset_index()
        fail_summary.columns = ['불합격 항목', '발생 건수']
        fail_summary['점유율(%)'] = (fail_summary['발생 건수'] / fail_count * 100).round(1)
        top10_reasons = fail_summary.head(10).sort_values('발생 건수', ascending=False).reset_index(drop=True)

        # 5% 이하 '기타' 병합
        cond_others = fail_summary['점유율(%)'] <= 5.0
        if cond_others.any():
            others_count = fail_summary.loc[cond_others, '발생 건수'].sum()
            fail_summary_pie = fail_summary[~cond_others].copy().sort_values('발생 건수', ascending=False)
            others_df = pd.DataFrame([{'불합격 항목': '기타', '발생 건수': others_count, '점유율(%)': round((others_count/fail_count)*100, 1)}])
            fail_summary_pie = pd.concat([fail_summary_pie, others_df], ignore_index=True)
        else:
            fail_summary_pie = fail_summary.sort_values('발생 건수', ascending=False)

        company_fails = df_fail_sub.groupby(company_col).size().reset_index(name='불합격 건수')
        company_fails = company_fails.sort_values('불합격 건수', ascending=False).reset_index(drop=True)

        if len(company_fails) > 6:
            top6_comp = company_fails.iloc[:6].copy()
            others_comp_count = company_fails.iloc[6:]['불합격 건수'].sum()
            others_comp_df = pd.DataFrame([{company_col: '기타', '불합격 건수': others_comp_count}])
            comp_pie_df = pd.concat([top6_comp, others_comp_df], ignore_index=True)
        else:
            comp_pie_df = company_fails.copy()

        # ======================================================================
        # 전문가용 3종 보고서 원클릭 생성 및 다운로드 패널
        # ======================================================================
        today_file = datetime.now().strftime("%Y%m%d")
        pptx_bytes = build_visual_pptx(
            category_title, total_rows, pass_count, fail_count, fail_rate,
            fail_summary_pie, top10_reasons, company_fails, comp_pie_df, company_col
        )
        onepage_bytes = build_onepage_infographic_html(
            category_title, total_rows, pass_count, fail_count, fail_rate,
            top10_reasons, company_fails, company_col
        )

        with st.container():
            st.markdown(f"""
            <div style="background:#1E293B; border:1px solid #334155; border-left:5px solid #3B82F6; padding:12px 18px; border-radius:8px; margin-bottom:12px;">
                <span style="color:#F8FAFC; font-weight:800; font-size:15px;">📤 [{category_title}] 전문가용 보고서 & 업체 맞춤형 리포트 내보내기</span>
                <span style="color:#94A3B8; font-size:12.5px; margin-left:10px;">(7번 탭 '품질 개선 가이드' 시트 내용이 자동 반영됩니다)</span>
            </div>
            """, unsafe_allow_html=True)

            c_btn1, c_btn2, c_sel, c_btn3 = st.columns([1.2, 1.2, 1.3, 1.3])
            with c_btn1:
                st.download_button(
                    label="📊 차트 포함 고품격 PPT (.pptx)",
                    data=pptx_bytes,
                    file_name=f"FITI_{category_title}_품질분석발표자료_{today_file}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    use_container_width=True,
                    key=f"{key_prefix}_btn_pptx"
                )
            with c_btn2:
                st.download_button(
                    label="📑 1페이지 요약 인포그래픽 (PDF용)",
                    data=onepage_bytes,
                    file_name=f"FITI_{category_title}_1페이지요약리포트_{today_file}.html",
                    mime="text/html",
                    use_container_width=True,
                    key=f"{key_prefix}_btn_1page"
                )
            with c_sel:
                vendor_list = company_fails[company_col].tolist()
                selected_vendor = st.selectbox(
                    "개별 리포트 대상 업체 선택",
                    vendor_list,
                    label_visibility="collapsed",
                    key=f"{key_prefix}_vendor_sel"
                )
            with c_btn3:
                df_v_all = df_sub[df_sub[company_col] == selected_vendor]
                df_v_fail = df_fail_sub[df_fail_sub[company_col] == selected_vendor]
                vendor_bytes = build_vendor_custom_report(
                    category_title, selected_vendor, df_v_all, df_v_fail, reason_col
                )
                safe_v_name = str(selected_vendor).replace("/", "_").replace("\\", "_")[:20]
                st.download_button(
                    label="🏢 선택 업체 맞춤형 리포트 다운",
                    data=vendor_bytes,
                    file_name=f"FITI_{safe_v_name}_품질개선리포트_{today_file}.html",
                    mime="text/html",
                    use_container_width=True,
                    key=f"{key_prefix}_btn_vendor"
                )
        st.markdown("<div style='margin-bottom:20px;'></div>", unsafe_allow_html=True)

    # --- 상단 KPI 카드 ---
    st.markdown(f"""
<div style="display: flex; gap: 20px; margin-bottom: 40px;">
    <div style="flex: 1; background: #1F2937; padding: 25px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #3B82F6;">
        <div style="color: #9CA3AF; font-size: 15px; font-weight: 700; margin-bottom: 8px;">[{category_title}] 총 검사 진행 건수</div>
        <div style="color: #F9FAFB; font-size: 32px; font-weight: 900;">{total_rows:,} <span style="font-size: 16px; font-weight: normal; color: #9CA3AF;">건</span></div>
    </div>
    <div style="flex: 1; background: #1F2937; padding: 25px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #10B981;">
        <div style="color: #9CA3AF; font-size: 15px; font-weight: 700; margin-bottom: 8px;">최종 합격 건수</div>
        <div style="color: #10B981; font-size: 32px; font-weight: 900;">{pass_count:,} <span style="font-size: 16px; font-weight: normal; color: #9CA3AF;">건</span></div>
    </div>
    <div style="flex: 1; background: #1F2937; padding: 25px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #EF4444;">
        <div style="color: #9CA3AF; font-size: 15px; font-weight: 700; margin-bottom: 8px;">최종 불합격 건수</div>
        <div style="color: #EF4444; font-size: 32px; font-weight: 900;">{fail_count:,} <span style="font-size: 16px; font-weight: normal; color: #9CA3AF;">건</span></div>
    </div>
    <div style="flex: 1; background: #1F2937; padding: 25px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #8B5CF6;">
        <div style="color: #9CA3AF; font-size: 15px; font-weight: 700; margin-bottom: 8px;">종합 불합격률(Defect Rate)</div>
        <div style="color: #8B5CF6; font-size: 32px; font-weight: 900;">{fail_rate:.1f}%</div>
    </div>
</div>
""", unsafe_allow_html=True)

    if fail_count == 0:
        st.success(f"🎉 '{category_title}' 카테고리에 해당하는 불합격 데이터가 존재하지 않습니다. (총 {total_rows:,}건 전량 합격)")
        return

    premium_colors = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#06B6D4', '#F97316', '#14B8A6', '#6366F1']
    unique_items = fail_summary_pie['불합격 항목'].tolist()
    color_map = {item: premium_colors[i % len(premium_colors)] for i, item in enumerate(unique_items) if item != '기타'}
    color_map['기타'] = '#4B5563'

    # ==========================================
    # 1. 불합격 항목별 점유율 (도너츠 차트)
    # ==========================================
    st.markdown("### 📊 불합격 항목별 점유율")
    col_left1, _ = st.columns([2.2, 0.8])
    
    with col_left1:
        fig_pie = px.pie(
            fail_summary_pie, 
            names='불합격 항목', 
            values='발생 건수', 
            hole=0.5,
            color='불합격 항목',
            color_discrete_map=color_map
        )
        fig_pie.update_traces(
            textposition='inside', 
            textinfo='percent+label',
            textfont=dict(size=18, color='white', family="Arial Black"),
            marker=dict(line=dict(color='#0E1117', width=2)),
            sort=False 
        )
        fig_pie.update_layout(
            template='plotly_dark',
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)',
            title=None,
            legend=dict(
                orientation="v",       
                yanchor="middle", y=0.5, 
                xanchor="left", x=1.02,   
                font=dict(size=22, color="#F9FAFB"),
                itemsizing="constant",
                tracegroupgap=10
            ),
            margin=dict(t=20, b=20, l=0, r=200), 
            height=550
        )
        st.plotly_chart(fig_pie, use_container_width=True, key=f"{key_prefix}_pie_reason")

    st.divider()

    # ==========================================
    # 2. 주요 불합격 빈도 순위 (1번 최다 ~ 10번 최소)
    # ==========================================
    st.markdown("### 📈 주요 불합격 빈도 순위 (1위 ~ 10위)")
    
    top10_reasons_chart = top10_reasons.copy()
    top10_reasons_chart['순위_항목'] = [f"{i+1}. {row['불합격 항목']}" for i, row in top10_reasons_chart.iterrows()]
    bar_color_map = {f"{i+1}. {row['불합격 항목']}": color_map.get(row['불합격 항목'], '#3B82F6') for i, row in top10_reasons_chart.iterrows()}
    
    fig_bar = px.bar(
        top10_reasons_chart, 
        x='발생 건수', 
        y='순위_항목', 
        orientation='h',
        text='발생 건수',
        color='순위_항목',
        color_discrete_map=bar_color_map
    )
    fig_bar.update_traces(
        textfont=dict(size=18, color="#F9FAFB", family="Arial Black"), 
        textposition="outside"
    )
    fig_bar.update_layout(
        template='plotly_dark',
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        showlegend=False,
        xaxis_title="",
        yaxis_title="",
        yaxis=dict(
            categoryorder="array",
            categoryarray=top10_reasons_chart['순위_항목'].tolist()[::-1],
            tickfont=dict(size=18, color="#F9FAFB")
        ),
        margin=dict(t=20, b=20, l=10, r=60),
        height=600
    )
    st.plotly_chart(fig_bar, use_container_width=True, key=f"{key_prefix}_bar_top10")

    st.divider()

    # ==========================================
    # 3. 신청업체별 불합격 발생 현황 (도넛 차트)
    # ==========================================
    st.markdown("### 🏢 신청업체별 불합격 발생 현황 (Top 6 및 기타)")
    
    comp_pie_df['도넛_라벨'] = comp_pie_df[company_col].apply(lambda x: str(x).split()[0] if str(x).strip() else str(x))

    comp_unique = comp_pie_df[company_col].tolist()
    comp_color_map = {comp: premium_colors[i % len(premium_colors)] for i, comp in enumerate(comp_unique) if comp != '기타'}
    comp_color_map['기타'] = '#4B5563'
    
    col_left2, _ = st.columns([2.5, 0.5])
    
    with col_left2:
        fig_comp_pie = px.pie(
            comp_pie_df,
            names=company_col,
            values='불합격 건수',
            hole=0.5,
            color=company_col,
            color_discrete_map=comp_color_map,
            custom_data=['도넛_라벨']
        )
        fig_comp_pie.update_traces(
            textposition='inside',
            texttemplate='%{customdata[0]}<br>%{percent}',
            textfont=dict(size=16, color='white', family="Arial Black"),
            marker=dict(line=dict(color='#0E1117', width=2)),
            sort=False
        )
        fig_comp_pie.update_layout(
            template='plotly_dark',
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)',
            title=None,
            legend=dict(
                orientation="v",
                yanchor="middle", y=0.5,
                xanchor="left", x=1.02,
                font=dict(size=20, color="#F9FAFB"),
                itemsizing="constant",
                tracegroupgap=12
            ),
            margin=dict(t=20, b=20, l=0, r=320),
            height=600
        )
        st.plotly_chart(fig_comp_pie, use_container_width=True, key=f"{key_prefix}_pie_comp")

    st.markdown("<br>", unsafe_allow_html=True)
    
    # ==========================================
    # 4. 전체 신청업체 불합격 순위 및 사유별 상세 내역
    # ==========================================
    st.markdown("#### 📋 전체 신청업체 불합격 순위 및 사유별 상세 내역")
    
    cross_tab = pd.crosstab(df_fail_sub[company_col], df_fail_sub[reason_col])
    cross_tab['총 불합격 건수'] = cross_tab.sum(axis=1)
    cross_tab = cross_tab.sort_values(by='총 불합격 건수', ascending=False)
    
    cross_tab.insert(0, '순위', [f"{i+1}위" for i in range(len(cross_tab))])
    cols = ['순위', '총 불합격 건수'] + [c for c in cross_tab.columns if c not in ['순위', '총 불합격 건수']]
    cross_tab = cross_tab[cols]
    cross_tab_display = cross_tab.reset_index().rename(columns={company_col: '신청업체명'})
    
    html_table = """
<style>
    .qa-full-table {
        width: 100%;
        border-collapse: collapse;
        background-color: #111827;
        color: #F9FAFB;
        font-size: 13px;
        border: 1px solid #374151;
        table-layout: auto;
    }
    .qa-full-table th {
        background-color: #1F2937;
        color: #F3F4F6;
        font-weight: 700;
        padding: 10px 4px;
        border: 1px solid #374151;
        text-align: center;
        vertical-align: middle;
        line-height: 1.3;
        word-break: keep-all;
    }
    .qa-full-table td {
        padding: 8px 4px;
        border: 1px solid #374151;
        text-align: center;
        vertical-align: middle;
    }
    .qa-full-table td.comp-col {
        text-align: left;
        padding-left: 10px;
        font-weight: 600;
        white-space: nowrap;
    }
    .qa-full-table td.rank-col {
        font-weight: 700;
        color: #60A5FA;
        white-space: nowrap;
    }
    .qa-full-table td.total-col {
        font-weight: 800;
        color: #F87171;
        background-color: rgba(239, 68, 68, 0.08);
    }
    .qa-full-table tr:hover td {
        background-color: #1E293B;
    }
    .zero-val {
        color: #4B5563;
    }
    .nonzero-val {
        color: #F9FAFB;
        font-weight: 700;
    }
</style>
<div style="width: 100%; overflow-x: auto;">
<table class="qa-full-table">
<thead><tr>
"""
    for col in cross_tab_display.columns:
        wrapped_col = wrap_header_2lines(col)
        html_table += f"<th>{wrapped_col}</th>"
    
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
                if val == 0:
                    html_table += "<td class='zero-val'>0</td>"
                else:
                    html_table += f"<td class='nonzero-val'>{val}</td>"
        html_table += "</tr>"
    
    html_table += "</tbody></table></div>"
    st.markdown(html_table, unsafe_allow_html=True)

    st.divider()

    # ==========================================
    # 5. 주요 불합격 빈도 순위(Top 10) 항목별 품질 개선 가이드 (7번 탭 시트 연동)
    # ==========================================
    st.markdown("### 🛠️ 주요 불합격 항목별 품질 개선 가이드 (Top 10 기준)")
    st.markdown("<p style='color: #9CA3AF; font-size: 14px; margin-bottom: 20px;'>7번 탭 [주요불합격 항목별 품질 개선 가이드] 시트에 등록된 내용이 실시간으로 연동되어 표시됩니다.</p>", unsafe_allow_html=True)
    
    for i, row in top10_reasons.iterrows():
        item_name = row['불합격 항목']
        count = row['발생 건수']
        share = row['점유율(%)']
        guide = get_improvement_guide(item_name)
        badge_color = color_map.get(item_name, '#3B82F6')
        
        card_html = (
            f'<div style="background: #1F2937; border: 1px solid #374151; border-left: 6px solid {badge_color}; '
            f'border-radius: 10px; padding: 18px 22px; margin-bottom: 14px;">'
            f'<div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;">'
            f'<div style="font-size: 18px; font-weight: 800; color: #F9FAFB;">'
            f'<span style="color: {badge_color}; margin-right: 6px;">{i+1}위.</span> {item_name}</div>'
            f'<div style="background: rgba(239, 68, 68, 0.15); color: #F87171; padding: 4px 12px; '
            f'border-radius: 20px; font-size: 13px; font-weight: 700;">불합격 {count}건 ({share}%)</div></div>'
            f'<div style="font-size: 14px; color: #D1D5DB; margin-bottom: 6px; line-height: 1.5;">'
            f'<strong style="color: #FBBF24;">▪ 주요 원인:</strong> {guide["cause"]}</div>'
            f'<div style="font-size: 14px; color: #E5E7EB; line-height: 1.6;">'
            f'<strong style="color: #34D399;">▪ 개선 대책:</strong> {guide["action"]}</div>'
            f'</div>'
        )
        st.markdown(card_html, unsafe_allow_html=True)

# 3. 사이드바
with st.sidebar:
    st.title("⚙️ 데이터 업로드")
    uploaded_file = st.file_uploader("검사 결과 엑셀 (.xlsx, .xls)", type=["xlsx", "xls"])
    st.divider()
    if supabase is None:
        st.error("⚠️ Supabase 연결 실패")
    else:
        st.success("🟢 Supabase 연동 완료")

# 4. 메인 타이틀
st.title("📦 다이소 협력사 품질(QA) 통합 대시보드")
st.markdown("<br>", unsafe_allow_html=True)

# 7개 카테고리 탭 구성 (파일 업로드 전에도 7번 시트 편집 가능하도록 구성)
tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "📊 1. 다이소 TOTAL 분석 차트",
    "🏢 2. 다이소(상해) 분석 차트",
    "🏢 3. 다이소(이우) 분석 차트",
    "🏢 4. 다이소(심천) 분석 차트",
    "🤝 5. 다이소 협력사 분석 차트",
    "📋 6. 상세원본데이터",
    "🛠️ 7. 주요불합격 항목별 품질 개선 가이드"
])

if uploaded_file is not None:
    try:
        file_name = uploaded_file.name.lower()
        engine = 'xlrd' if file_name.endswith('.xls') else 'openpyxl'
        df = pd.read_excel(uploaded_file, engine=engine)
        
        # 컬럼 자동 매칭 ('기타' 컬럼 최우선 인식)
        status_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['판정', 'result', 'status', '합격'])), df.columns[0])
        reason_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['시험항목', '사유', '불합격', '항목', 'reason', 'fail'])), df.columns[1] if len(df.columns) > 1 else df.columns[0])
        company_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['신청업체', '업체', '신청인', '협력사', 'client', 'company'])), df.columns[2] if len(df.columns) > 2 else df.columns[0])
        branch_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['기타', '지사', '지역', '구분', '사무소', 'branch', 'region'])), None)

        # 전체 데이터 텍스트 정제
        df_clean = df.copy()
        df_clean[reason_col] = (
            df_clean[reason_col].astype(str)
            .str.replace('일광견뢰도 : 제논아크법', '일광견뢰도', regex=False)
            .str.replace('폼알데하이드 함유량=본원', '폼알데하이드', regex=False)
            .str.replace('납(Pb) 함유량=본원', '납(Pb) 함유량', regex=False)
        )
        df_clean[company_col] = df_clean[company_col].astype(str).str.strip()

        # L열('기타') 기준으로 지사 구분
        if branch_col:
            branch_series = df_clean[branch_col].fillna('').astype(str).str.strip()
        else:
            branch_series = df_clean[company_col]

        # 5개 카테고리 마스크 (상해 / 이우 / 심천 / 나머지 협력사)
        mask_shanghai = branch_series.str.contains('상해|상하이|shanghai', case=False, na=False)
        mask_yiwu = branch_series.str.contains('이우|yiwu', case=False, na=False)
        mask_shenzhen = branch_series.str.contains('심천|선전|shenzhen', case=False, na=False)
        mask_partners = ~(mask_shanghai | mask_yiwu | mask_shenzhen)

        df_total = df_clean
        df_shanghai = df_clean[mask_shanghai]
        df_yiwu = df_clean[mask_yiwu]
        df_shenzhen = df_clean[mask_shenzhen]
        df_partners = df_clean[mask_partners]

        # 불합격 데이터 추출 헬퍼 함수
        fail_keywords = ['불합격', 'fail', '不合格', 'x', 'n', '부적합']
        def get_fail_df(target_df):
            if target_df.empty:
                return target_df
            m = target_df[status_col].astype(str).str.lower().apply(lambda x: any(kw in x for kw in fail_keywords))
            return target_df[m].copy()

        # 엑셀 데이터에 존재하는 신규 불합격 항목이 7번 시트에 없으면 자동으로 행 추가해 편집 편의 제공
        all_fail_df = get_fail_df(df_clean)
        if not all_fail_df.empty:
            existing_keys = set(st.session_state["guide_sheet_df"]["시험항목"].astype(str).str.strip())
            new_rows = []
            for item in all_fail_df[reason_col].dropna().unique():
                item_str = str(item).strip()
                if item_str and item_str != 'nan' and item_str not in existing_keys:
                    g_default = get_improvement_guide(item_str)
                    new_rows.append({
                        "시험항목": item_str,
                        "주요 원인": g_default["cause"],
                        "개선 대책": g_default["action"]
                    })
                    existing_keys.add(item_str)
            if new_rows:
                st.session_state["guide_sheet_df"] = pd.concat(
                    [st.session_state["guide_sheet_df"], pd.DataFrame(new_rows)], ignore_index=True
                )

        with tab1:
            render_qa_dashboard(df_total, get_fail_df(df_total), reason_col, company_col, "tab_total", "다이소 TOTAL")

        with tab2:
            render_qa_dashboard(df_shanghai, get_fail_df(df_shanghai), reason_col, company_col, "tab_shanghai", "다이소(상해)")

        with tab3:
            render_qa_dashboard(df_yiwu, get_fail_df(df_yiwu), reason_col, company_col, "tab_yiwu", "다이소(이우)")

        with tab4:
            render_qa_dashboard(df_shenzhen, get_fail_df(df_shenzhen), reason_col, company_col, "tab_shenzhen", "다이소(심천)")

        with tab5:
            render_qa_dashboard(df_partners, get_fail_df(df_partners), reason_col, company_col, "tab_partners", "다이소 협력사")

        with tab6:
            st.markdown("#### 📂 엑셀 원본 전체 데이터")
            st.dataframe(df, use_container_width=True, height=700)

    except Exception as e:
        st.error(f"데이터 처리 중 오류가 발생했습니다: {e}")
else:
    for t in [tab1, tab2, tab3, tab4, tab5, tab6]:
        with t:
            st.info("👈 좌측 상단의 사이드바를 열어 다이소 품질 관리 엑셀 파일을 업로드해 주세요.")

# ==============================================================================
# TAB 7: 주요불합격 항목별 품질 개선 가이드 (엑셀 스타일 실시간 편집 시트)
# ==============================================================================
with tab7:
    st.markdown("### 🛠️ 주요불합격 항목별 품질 개선 가이드 (마스터 시트)")
    st.markdown("""
    <div style="background:#1E293B; border:1px solid #334155; border-left:5px solid #10B981; padding:12px 18px; border-radius:8px; margin-bottom:18px; font-size:14px; color:#E2E8F0;">
        💡 아래 표의 셀을 더블클릭하여 <strong>[시험항목]</strong>, <strong>[주요 원인]</strong>, <strong>[개선 대책]</strong>을 엑셀처럼 직접 수정하거나 맨 아래 행(<code>+</code>)을 눌러 새 항목을 추가할 수 있습니다.<br>
        수정 후 <strong>[✅ 시트 변경사항 적용하기]</strong> 버튼을 누르면 <strong>1~5번 대시보드 화면과 모든 다운로드 보고서(PPT, 1페이지 PDF, 업체별 리포트)에 즉시 반영</strong>됩니다.
    </div>
    """, unsafe_allow_html=True)

    edited_df = st.data_editor(
        st.session_state["guide_sheet_df"],
        num_rows="dynamic",
        use_container_width=True,
        height=600,
        column_config={
            "시험항목": st.column_config.TextColumn("시험항목명", width="medium", required=True),
            "주요 원인": st.column_config.TextColumn("주요 발생 원인", width="large"),
            "개선 대책": st.column_config.TextColumn("현장 공정 개선 대책 (CAPA)", width="large")
        },
        key="guide_master_editor"
    )

    btn_c1, btn_c2, _ = st.columns([1.2, 1.2, 2.6])
    with btn_c1:
        if st.button("✅ 시트 변경사항 적용하기", type="primary", use_container_width=True):
            st.session_state["guide_sheet_df"] = edited_df.dropna(subset=["시험항목"]).reset_index(drop=True)
            st.success("변경된 품질 개선 가이드가 1~5번 대시보드 및 모든 다운로드 보고서에 즉시 반영되었습니다!")
            st.rerun()
    with btn_c2:
        csv_guide = st.session_state["guide_sheet_df"].to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="📥 개선 가이드 시트 백업 (.csv)",
            data=csv_guide,
            file_name=f"FITI_품질개선가이드_마스터시트_{datetime.now().strftime('%Y%m%d')}.csv",
            mime="text/csv",
            use_container_width=True
        )
