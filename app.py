import os
import html
import hashlib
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

# 7번 탭 다중행 에디터 + 관리자 보안 콘솔 다크 스타일
st.markdown("""
<style>
.guide-row-card {
    background: #111827;
    border: 1px solid #374151;
    border-radius: 10px;
    padding: 16px 18px 8px 18px;
    margin-bottom: 16px;
}
.guide-row-badge {
    display: inline-block;
    background: #1E3A8A;
    color: #93C5FD;
    font-size: 12px;
    font-weight: 800;
    padding: 3px 10px;
    border-radius: 999px;
    margin-bottom: 10px;
}
div[data-testid="stTextArea"] textarea {
    min-height: 155px !important;
    line-height: 1.55 !important;
    font-size: 13.5px !important;
    padding: 12px 14px !important;
    background-color: #1F2937 !important;
    color: #F9FAFB !important;
    border: 1px solid #4B5563 !important;
    border-radius: 8px !important;
    white-space: pre-wrap !important;
}
div[data-testid="stTextArea"] textarea:focus {
    border-color: #3B82F6 !important;
}
.admin-role-pill-admin {
    display: inline-block;
    background: rgba(139, 92, 246, 0.18);
    color: #C4B5FD;
    border: 1px solid rgba(139, 92, 246, 0.45);
    font-size: 11.5px;
    font-weight: 700;
    padding: 2px 10px;
    border-radius: 999px;
}
.admin-role-pill-user {
    display: inline-block;
    background: rgba(59, 130, 246, 0.18);
    color: #93C5FD;
    border: 1px solid rgba(59, 130, 246, 0.45);
    font-size: 11.5px;
    font-weight: 700;
    padding: 2px 10px;
    border-radius: 999px;
}
.admin-user-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 11px 14px;
    border-bottom: 1px solid #1F2937;
    color: #F9FAFB;
    font-size: 14px;
}
.admin-status-dot {
    color: #10B981;
    font-size: 12px;
    font-weight: 700;
    margin-left: 10px;
}
</style>
""", unsafe_allow_html=True)

# Matplotlib 한글 폰트 강제 로드
@st.cache_resource
def setup_korean_font():
    linux_fonts = [
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
        "/usr/share/fonts/truetype/nanum/NanumBarunGothic.ttf",
        "/usr/share/fonts/truetype/nanum/NanumSquareR.ttf",
        "C:/Windows/Fonts/malgun.ttf",
        "/System/Library/Fonts/AppleSDGothicNeo.ttc"
    ]
    for f_path in linux_fonts:
        if os.path.exists(f_path):
            fm.fontManager.addfont(f_path)
            font_prop = fm.FontProperties(fname=f_path)
            plt.rcParams['font.family'] = font_prop.get_name()
            plt.rcParams['axes.unicode_minus'] = False
            return font_prop

    for f in fm.fontManager.ttflist:
        if any(k in f.name for k in ['Nanum', 'Malgun', 'AppleGothic', 'Noto Sans CJK']):
            plt.rcParams['font.family'] = f.name
            plt.rcParams['axes.unicode_minus'] = False
            return fm.FontProperties(fname=f.fname)
    return None

KR_FONT_PROP = setup_korean_font()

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

# ==============================================================================
# 관리자 권한 · RBAC · 감사 로그 헬퍼 (Supabase 연동 + 안전한 세션 Fallback)
# ==============================================================================
def hash_pw(pw_text):
    return hashlib.sha256(str(pw_text).encode("utf-8")).hexdigest()

def get_default_admin_pw():
    try:
        return str(st.secrets["ADMIN_PASSWORD"])
    except Exception:
        return "fiti1234"

if "view_mode" not in st.session_state:
    st.session_state["view_mode"] = "dashboard"
if "admin_logged_in" not in st.session_state:
    st.session_state["admin_logged_in"] = False
if "current_admin_user" not in st.session_state:
    st.session_state["current_admin_user"] = None
if "local_users" not in st.session_state:
    st.session_state["local_users"] = [
        {
            "username": "kshan@fiti.re.kr",
            "name": "관리자",
            "role": "Admin",
            "password_hash": hash_pw(get_default_admin_pw()),
            "status": "Active"
        }
    ]
if "local_audit_logs" not in st.session_state:
    st.session_state["local_audit_logs"] = [
        {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "user_label": "관리자 (kshan@fiti.re.kr)",
            "role": "Admin",
            "activity": "DB 연결 상태 점검",
            "status": "성공"
        }
    ]

def fetch_users():
    if supabase is not None:
        try:
            res = supabase.table("qa_users").select("*").execute()
            if res.data is not None and len(res.data) > 0:
                return res.data, True
        except Exception:
            pass
    return st.session_state["local_users"], False

def register_user(username, name, password, role):
    new_record = {
        "username": username.strip(),
        "name": name.strip(),
        "role": role,
        "password_hash": hash_pw(password),
        "status": "Active"
    }
    if supabase is not None:
        try:
            supabase.table("qa_users").insert(new_record).execute()
            return True, "Supabase DB에 담당자가 등록되었습니다."
        except Exception:
            pass
    st.session_state["local_users"].append(new_record)
    return True, "담당자가 등록되었습니다. (세션 저장)"

def remove_user(username):
    if username == "kshan@fiti.re.kr":
        return False, "기본 관리자(kshan@fiti.re.kr) 계정은 삭제할 수 없습니다."
    if supabase is not None:
        try:
            supabase.table("qa_users").delete().eq("username", username).execute()
            return True, "Supabase DB에서 담당자가 삭제되었습니다."
        except Exception:
            pass
    st.session_state["local_users"] = [
        u for u in st.session_state["local_users"] if u["username"] != username
    ]
    return True, "담당자가 삭제되었습니다."

def add_audit_log(user_label, role, activity, status="성공"):
    entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "user_label": user_label,
        "role": role,
        "activity": activity,
        "status": status
    }
    if supabase is not None:
        try:
            supabase.table("qa_audit_logs").insert(entry).execute()
            return
        except Exception:
            pass
    st.session_state["local_audit_logs"].insert(0, entry)
    st.session_state["local_audit_logs"] = st.session_state["local_audit_logs"][:50]

def fetch_audit_logs():
    if supabase is not None:
        try:
            res = supabase.table("qa_audit_logs").select("*").order("timestamp", desc=True).limit(30).execute()
            if res.data is not None:
                return res.data, True
        except Exception:
            pass
    return st.session_state["local_audit_logs"], False

# 대용량 엑셀 캐싱 로더
@st.cache_data(show_spinner="엑셀 데이터를 불러오는 중입니다...")
def load_excel_cached(file_bytes, file_name):
    engine = 'xlrd' if file_name.lower().endswith('.xls') else 'openpyxl'
    return pd.read_excel(BytesIO(file_bytes), engine=engine)

# 기본 품질 개선 가이드 마스터 데이터
DEFAULT_GUIDES_LIST = [
    {
        "시험항목": "땀견뢰도",
        "주요 원인": "염색 후 수세(Soaping) 불충분으로 인한 미고착 잔류 염료 존재 및 고착제(Fixing Agent) 처리 미흡",
        "개선 대책": "① 염색 완료 후 충분한 열탕 수세(Soaping) 공정 강화\n② 원단 소재(면·폴리에스터·혼방)에 적합한 전용 고착제(Fixing Agent) 후처리 적용\n③ 농색(Dark Color) 원단의 경우 승화 견뢰도가 우수한 염료로 교체"
    },
    {
        "시험항목": "pH",
        "주요 원인": "정련·표백·염색 공정에서 사용된 강산 또는 강알칼리(가성소다 등) 약품의 중화 및 수세 부족",
        "개선 대책": "① 최종 수세 단계에서 유기산(초산·구연산 등)을 활용한 정확한 중화 공정(Neutralization) 실시\n② 건조 전 습윤 상태 원단의 간이 pH 체크리스트 의무화(중성 범위 pH 4.0~7.5 유지)"
    },
    {
        "시험항목": "필링",
        "주요 원인": "단섬유(Staple Fiber) 방적사의 꼬임(연수) 부족, 조직 밀도 저하 및 표면 마찰 저항성 미흡",
        "개선 대책": "① 원사 연수(Twist) 상향 조정 및 코마사(Combed Yarn) 등 장섬유 비율 확대\n② 편직·제직 밀도(Gauge) 상향 설계\n③ 항필링(Anti-Pilling) 특수 유연제 후가공 및 모소(Singeing)·효소 감량 처리 병행"
    },
    {
        "시험항목": "세탁견뢰도",
        "주요 원인": "원단 섬유 조성과 맞지 않는 염료 선정, 열처리(열고정) 온도 미달 및 이염(Staining) 방지 처리 부족",
        "개선 대책": "① 반응성 염료 또는 분산 염료의 고착 온도·시간 표준 준수\n② 배색 원단(흰색+농색) 조합 시 사전 이염 테스트 및 고착제 농도 상향\n③ 나일론·폴리 혼방 소재는 환원세정(Reduction Clearing) 필수 진행"
    },
    {
        "시험항목": "마찰견뢰도",
        "주요 원인": "원단 표면에 과도하게 잔류한 미고착 염료 및 나염(프린트) 바인더 경화 불량",
        "개선 대책": "① 습마찰 및 건마찰 개선용 특수 실리콘·우레탄계 마찰견뢰도 증진제 패딩(Padding) 처리\n② 안료 나염 시 바인더 배합 비율 상향 및 큐어링(열경화) 온도·시간 엄수"
    },
    {
        "시험항목": "세탁치수변화율",
        "주요 원인": "편직·제직 및 텐터(Tenter) 가공 시 과도한 장력(Over-feeding 부족)으로 인한 잔류 응력 발생",
        "개선 대책": "① 텐터 가공 시 오버피드(Over-feed) 비율을 높여 원단 수축 여유분 확보\n② 방축가공(Sanforizing) 또는 텀블 건조(Pre-shrinking) 공정 추가\n③ 재단 전 최소 24시간 이상 원단 자연 방치(Relaxation) 실시"
    },
    {
        "시험항목": "일광견뢰도",
        "주요 원인": "자외선(UV)에 취약한 형광증백제 또는 저견뢰도 염료 사용(특히 파스텔·형광·연한 색상)",
        "개선 대책": "① 일광 견뢰도 등급(4급 이상)이 검증된 내광성 전용 염료로 처방 변경\n② 염색 후처리 단계에서 자외선 흡수제(UV Absorber) 동시 처리"
    },
    {
        "시험항목": "폼알데하이드",
        "주요 원인": "구김 방지(수지 가공), 나염 바인더, 접착 심지 및 포장재에서 유래한 잔류 유리 폼알데하이드",
        "개선 대책": "① 논포르말린(Non-Formalin) 또는 초저포르말린 인증 수지·바인더·접착제 사용\n② 가공 후 열풍 건조 및 충분한 수세·환기 공정 거친 후 밀폐 포장"
    },
    {
        "시험항목": "납(Pb) 함유량",
        "주요 원인": "금속 부자재(단추·지퍼·리벳), PVC 코팅 원단, 도료(페인트) 및 안료 내 중금속 기준치 초과",
        "개선 대책": "① 무연(Lead-Free) 인증을 받은 검증된 부자재 협력사 원료로 즉시 교체\n② 도금·코팅 전 원재료 단계에서 XRF(형광X선분석기) 사전 스크리닝 검사 의무화"
    },
    {
        "시험항목": "굽힘강도",
        "주요 원인": "제품 구조 설계상 하중 집중 부위의 두께 부족, 재질 강성 미달 및 사출 성형 조건 불량",
        "개선 대책": "① 하중이 가해지는 연결부·프레임의 리브(Rib) 보강 설계 및 살두께 증대\n② 내충격성·강성이 우수한 엔지니어링 플라스틱 또는 고강도 합금 소재로 변경"
    },
    {
        "시험항목": "손잡이와 대의 강도",
        "주요 원인": "손잡이와 본체(대) 결합부의 용접·리벳·나사 체결 강도 부족 및 접합 면적 협소",
        "개선 대책": "① 접합부 이중 리벳 체결 또는 용접 비드 두께 강화\n② 손잡이 삽입 깊이 연장 및 연결 브라켓 보강 구조 적용"
    },
    {
        "시험항목": "손세탁 후 외관",
        "주요 원인": "심지 박리, 부자재 탈락·변색, 봉제선 울음(Puckering) 및 원단 표면 보풀·변형 발생",
        "개선 대책": "① 접착 심지 프레스 온도·압력·시간 표준화 및 세탁 내구성 테스트\n② 봉제 장력 완화 및 번수 조정으로 봉제선 울음 방지"
    }
]

if "guide_sheet_df" not in st.session_state:
    st.session_state["guide_sheet_df"] = pd.DataFrame(DEFAULT_GUIDES_LIST)

def get_guide_lookup(guide_records, item_name):
    target = str(item_name).strip()
    for row in guide_records:
        key = str(row.get("시험항목", "")).strip()
        if key and key == target:
            return {"cause": str(row.get("주요 원인", "")).strip(), "action": str(row.get("개선 대책", "")).strip()}
    for row in guide_records:
        key = str(row.get("시험항목", "")).strip()
        if key and (key in target or target in key):
            return {"cause": str(row.get("주요 원인", "")).strip(), "action": str(row.get("개선 대책", "")).strip()}
    return {
        "cause": "원부자재 물성 기준 미달, 가공 공정 조건 편차 또는 완제품 출고 전 사전 품질 검증 누락",
        "action": "① 불합격 로트(Lot) 즉시 격리 및 전수 선별 작업 실시\n② 원부자재 입고 단계 시험성적서(COA) 검증 강화 및 생산 공정 표준(SOP) 재정비"
    }

def esc(val):
    return html.escape(str(val))

def wrap_header_2lines(text):
    t = str(text).strip()
    if t in ['신청업체명', '순위', '총 불합격 건수']:
        return '총 불합격<br>건수' if t == '총 불합격 건수' else esc(t)
    if ' ' in t:
        parts = t.split(' ', 1)
        return f"{esc(parts[0])}<br>{esc(parts[1])}"
    if len(t) >= 5:
        mid = (len(t) + 1) // 2
        return f"{esc(t[:mid])}<br>{esc(t[mid:])}"
    return esc(t)

# 안전한 불합격 판정 함수 ('x', 'n' 오탐지 방지)
def is_fail_status(val):
    s = str(val).strip().lower()
    if not s or s == 'nan':
        return False
    if s in ['x', 'n', 'f']:
        return True
    substr_keywords = ['불합격', 'fail', '不合格', '부적합']
    return any(kw in s for kw in substr_keywords)

# ==============================================================================
# 다크 모드 전용 고해상도 한글 차트 PNG 이미지 생성 헬퍼 (PPT 4장 삽입용)
# ==============================================================================
def create_dark_chart_images(fail_summary_pie, top10_reasons, comp_pie_df, company_col):
    palette = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#06B6D4', '#F97316', '#14B8A6', '#6366F1']
    card_bg = '#111827'
    text_main = '#F9FAFB'
    text_sub = '#9CA3AF'

    fig1, ax1 = plt.subplots(figsize=(6.0, 4.2), dpi=180)
    fig1.patch.set_facecolor(card_bg)
    ax1.set_facecolor(card_bg)
    labels1 = fail_summary_pie['불합격 항목'].tolist()
    sizes1 = fail_summary_pie['발생 건수'].tolist()
    colors1 = [palette[i % len(palette)] if lbl != '기타' else '#4B5563' for i, lbl in enumerate(labels1)]

    wedges, _, autotexts = ax1.pie(
        sizes1, labels=None, autopct='%1.1f%%', startangle=90, counterclock=False,
        colors=colors1, pctdistance=0.76,
        wedgeprops=dict(width=0.44, edgecolor=card_bg, linewidth=2)
    )
    for at in autotexts:
        at.set_color('#FFFFFF')
        at.set_fontsize(9)
        at.set_weight('bold')
    leg1 = ax1.legend(
        wedges, [f"{l} ({s}건)" for l, s in zip(labels1, sizes1)],
        loc="center left", bbox_to_anchor=(0.95, 0.5), frameon=False, prop=KR_FONT_PROP
    )
    for t in leg1.get_texts():
        t.set_fontsize(9.5)
        t.set_color(text_main)
    ax1.set_title("불합격 항목별 점유율", fontproperties=KR_FONT_PROP, fontsize=12, fontweight='bold', color=text_main, pad=10)
    plt.tight_layout()
    buf1 = BytesIO()
    fig1.savefig(buf1, format='png', bbox_inches='tight', facecolor=card_bg)
    plt.close(fig1)
    buf1.seek(0)

    fig2, ax2 = plt.subplots(figsize=(6.3, 4.2), dpi=180)
    fig2.patch.set_facecolor(card_bg)
    ax2.set_facecolor(card_bg)
    df_b = top10_reasons.iloc[::-1].reset_index(drop=True)
    y_labels = [f"{len(df_b)-i}. {r['불합격 항목']}" for i, r in df_b.iterrows()]
    x_vals = df_b['발생 건수'].tolist()
    bars = ax2.barh(y_labels, x_vals, color='#3B82F6', height=0.58)
    ax2.set_xlim(0, max(x_vals) * 1.25 if x_vals else 10)
    ax2.spines['top'].set_visible(False)
    ax2.spines['right'].set_visible(False)
    ax2.spines['bottom'].set_color('#374151')
    ax2.spines['left'].set_color('#374151')
    ax2.tick_params(axis='x', colors=text_sub, labelsize=8.5)
    for lbl in ax2.get_yticklabels():
        if KR_FONT_PROP:
            lbl.set_fontproperties(KR_FONT_PROP)
        lbl.set_fontsize(9.5)
        lbl.set_color(text_main)
    for bar, val in zip(bars, x_vals):
        ax2.text(
            val + max(x_vals) * 0.02, bar.get_y() + bar.get_height() / 2,
            f"{int(val)}건", fontproperties=KR_FONT_PROP, va='center',
            fontsize=9.5, fontweight='bold', color='#F87171'
        )
    ax2.set_title("주요 불합격 빈도 순위 (Top 10)", fontproperties=KR_FONT_PROP, fontsize=12, fontweight='bold', color=text_main, pad=10)
    plt.tight_layout()
    buf2 = BytesIO()
    fig2.savefig(buf2, format='png', bbox_inches='tight', facecolor=card_bg)
    plt.close(fig2)
    buf2.seek(0)

    fig3, ax3 = plt.subplots(figsize=(6.0, 4.2), dpi=180)
    fig3.patch.set_facecolor(card_bg)
    ax3.set_facecolor(card_bg)
    labels3 = comp_pie_df[company_col].tolist()
    sizes3 = comp_pie_df['불합격 건수'].tolist()
    colors3 = [palette[i % len(palette)] if lbl != '기타' else '#4B5563' for i, lbl in enumerate(labels3)]

    wedges3, _, autotexts3 = ax3.pie(
        sizes3, labels=None, autopct='%1.1f%%', startangle=90, counterclock=False,
        colors=colors3, pctdistance=0.76,
        wedgeprops=dict(width=0.44, edgecolor=card_bg, linewidth=2)
    )
    for at in autotexts3:
        at.set_color('#FFFFFF')
        at.set_fontsize(9)
        at.set_weight('bold')
    short_labels3 = [f"{str(l)[:13]} ({s}건)" for l, s in zip(labels3, sizes3)]
    leg3 = ax3.legend(
        wedges3, short_labels3, loc="center left", bbox_to_anchor=(0.95, 0.5),
        frameon=False, prop=KR_FONT_PROP
    )
    for t in leg3.get_texts():
        t.set_fontsize(9.5)
        t.set_color(text_main)
    ax3.set_title("신청업체별 불합격 비중 (Top 6 및 기타)", fontproperties=KR_FONT_PROP, fontsize=12, fontweight='bold', color=text_main, pad=10)
    plt.tight_layout()
    buf3 = BytesIO()
    fig3.savefig(buf3, format='png', bbox_inches='tight', facecolor=card_bg)
    plt.close(fig3)
    buf3.seek(0)

    return buf1, buf2, buf3

# ==============================================================================
# 보고서 1) 다크 모드 벤토 그리드 4슬라이드 전문가 PPT 생성 (.pptx)
# ==============================================================================
@st.cache_data(show_spinner=False)
def build_visual_pptx_cached(
    category_title, total_rows, pass_count, fail_count, fail_rate,
    fail_summary_pie, top10_reasons, company_fails, comp_pie_df, company_col, guide_records
):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]
    today_str = datetime.now().strftime("%Y.%m.%d")
    pass_rate = (pass_count / total_rows * 100) if total_rows > 0 else 0

    CANVAS_DARK = RGBColor(11, 15, 25)
    CARD_DARK = RGBColor(17, 24, 39)
    CARD_ELEVATED = RGBColor(31, 41, 55)
    BORDER_DARK = RGBColor(55, 65, 81)
    ACCENT_BLUE = RGBColor(59, 130, 246)
    EMERALD = RGBColor(16, 185, 129)
    CORAL_RED = RGBColor(248, 113, 113)
    PURPLE = RGBColor(167, 139, 250)
    AMBER = RGBColor(251, 191, 36)
    TEXT_WHITE = RGBColor(249, 250, 251)
    TEXT_GRAY = RGBColor(156, 163, 175)

    img_pie, img_bar, img_comp = create_dark_chart_images(fail_summary_pie, top10_reasons, comp_pie_df, company_col)

    def apply_dark_canvas(slide, step_tag, title_text):
        bg = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = CANVAS_DARK
        bg.line.fill.background()

        top_bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.06))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = ACCENT_BLUE
        top_bar.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.25), Inches(9.6), Inches(0.75))
        tf = tb.text_frame
        p0 = tf.paragraphs[0]
        p0.text = step_tag
        p0.font.size = Pt(10.5)
        p0.font.bold = True
        p0.font.color.rgb = ACCENT_BLUE

        p1 = tf.add_paragraph()
        p1.text = title_text
        p1.font.size = Pt(22)
        p1.font.bold = True
        p1.font.color.rgb = TEXT_WHITE
        p1.space_before = Pt(2)

        tb_r = slide.shapes.add_textbox(Inches(10.1), Inches(0.32), Inches(2.58), Inches(0.5))
        p_r = tb_r.text_frame.paragraphs[0]
        p_r.text = f"FITI QA BRIEF  |  {today_str}"
        p_r.alignment = PP_ALIGN.RIGHT
        p_r.font.size = Pt(10)
        p_r.font.color.rgb = TEXT_GRAY

    s1 = prs.slides.add_slide(blank_layout)
    apply_dark_canvas(s1, "01 | EXECUTIVE SUMMARY", f"{category_title} 품질(QA) 핵심 지표 및 합격률 요약")

    kpis = [
        ("총 검사 진행 건수", f"{total_rows:,} 건", ACCENT_BLUE),
        ("최종 합격 건수", f"{pass_count:,} 건", EMERALD),
        ("최종 불합격 건수", f"{fail_count:,} 건", CORAL_RED),
        ("종합 불합격률", f"{fail_rate:.1f} %", PURPLE)
    ]
    for i, (lbl, val, col) in enumerate(kpis):
        x_pos = Inches(0.65 + i * 3.04)
        card = s1.shapes.add_shape(1, x_pos, Inches(1.2), Inches(2.88), Inches(1.65))
        card.fill.solid()
        card.fill.fore_color.rgb = CARD_DARK
        card.line.color.rgb = BORDER_DARK

        left_accent = s1.shapes.add_shape(1, x_pos, Inches(1.2), Inches(0.08), Inches(1.65))
        left_accent.fill.solid()
        left_accent.fill.fore_color.rgb = col
        left_accent.line.fill.background()

        ctb = s1.shapes.add_textbox(x_pos + Inches(0.22), Inches(1.35), Inches(2.5), Inches(1.35))
        ctf = ctb.text_frame
        pk1 = ctf.paragraphs[0]
        pk1.text = lbl
        pk1.font.size = Pt(12.5)
        pk1.font.bold = True
        pk1.font.color.rgb = TEXT_GRAY

        pk2 = ctf.add_paragraph()
        pk2.text = val
        pk2.font.size = Pt(27)
        pk2.font.bold = True
        pk2.font.color.rgb = col
        pk2.space_before = Pt(12)

    pr_card = s1.shapes.add_shape(1, Inches(0.65), Inches(3.1), Inches(12.03), Inches(1.75))
    pr_card.fill.solid()
    pr_card.fill.fore_color.rgb = CARD_DARK
    pr_card.line.color.rgb = BORDER_DARK

    pr_tb = s1.shapes.add_textbox(Inches(0.9), Inches(3.25), Inches(11.5), Inches(0.5))
    pr_p = pr_tb.text_frame.paragraphs[0]
    pr_p.text = f"✅ 전체 합격률 (Pass Rate): {pass_rate:.1f}%   (합격 {pass_count:,}건 / 전체 {total_rows:,}건 · 불합격 {fail_rate:.1f}%)"
    pr_p.font.size = Pt(15)
    pr_p.font.bold = True
    pr_p.font.color.rgb = EMERALD

    bar_bg = s1.shapes.add_shape(1, Inches(0.9), Inches(3.9), Inches(11.53), Inches(0.45))
    bar_bg.fill.solid()
    bar_bg.fill.fore_color.rgb = CORAL_RED
    bar_bg.line.fill.background()

    pass_w = max(0.0, min(11.53, 11.53 * (pass_rate / 100.0)))
    if pass_w > 0:
        bar_fg = s1.shapes.add_shape(1, Inches(0.9), Inches(3.9), Inches(pass_w), Inches(0.45))
        bar_fg.fill.solid()
        bar_fg.fill.fore_color.rgb = EMERALD
        bar_fg.line.fill.background()
        if pass_w >= 1.5:
            fg_tf = bar_fg.text_frame
            fg_p = fg_tf.paragraphs[0]
            fg_p.text = f"합격 {pass_rate:.1f}%"
            fg_p.alignment = PP_ALIGN.CENTER
            fg_p.font.size = Pt(11)
            fg_p.font.bold = True
            fg_p.font.color.rgb = CANVAS_DARK

    top1_nm = top10_reasons.iloc[0]['불합격 항목'] if not top10_reasons.empty else "-"
    top1_cnt = int(top10_reasons.iloc[0]['발생 건수']) if not top10_reasons.empty else 0
    top1_shr = top10_reasons.iloc[0]['점유율(%)'] if not top10_reasons.empty else 0
    top_comp_nm = str(company_fails.iloc[0][company_col]) if not company_fails.empty else "-"
    top_comp_cnt = int(company_fails.iloc[0]['불합격 건수']) if not company_fails.empty else 0

    ins_card = s1.shapes.add_shape(1, Inches(0.65), Inches(5.1), Inches(12.03), Inches(1.85))
    ins_card.fill.solid()
    ins_card.fill.fore_color.rgb = CARD_ELEVATED
    ins_card.line.color.rgb = ACCENT_BLUE

    ins_tb = s1.shapes.add_textbox(Inches(0.9), Inches(5.28), Inches(11.5), Inches(1.5))
    itf = ins_tb.text_frame
    itf.word_wrap = True
    ip1 = itf.paragraphs[0]
    ip1.text = "💡 KEY INSIGHT · 핵심 분석 요약"
    ip1.font.size = Pt(13)
    ip1.font.bold = True
    ip1.font.color.rgb = AMBER

    ip2 = itf.add_paragraph()
    ip2.text = f"• 최다 불합격 발생 시험항목은 '{top1_nm}' ({top1_cnt}건, 불합격 내 점유율 {top1_shr}%)로 집계되었습니다."
    ip2.font.size = Pt(13)
    ip2.font.color.rgb = TEXT_WHITE
    ip2.space_before = Pt(8)

    ip3 = itf.add_paragraph()
    ip3.text = f"• 불합격 건수 최다 발생 신청업체는 '{top_comp_nm}' ({top_comp_cnt}건)이며, 상위 집중 항목 대상 선제적 품질 관리가 필요합니다."
    ip3.font.size = Pt(12.5)
    ip3.font.color.rgb = TEXT_GRAY
