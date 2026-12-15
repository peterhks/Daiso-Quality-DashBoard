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

# 7번 탭 다중행 에디터 + 관리자 보안 콘솔 + 고선명 이미지 렌더링 스타일
st.markdown("""
<style>
div[data-testid="stImage"] img {
image-rendering: -webkit-optimize-contrast;
border-radius: 10px;
}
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
# 통합 로그인 · 관리자 권한(RBAC) · 비밀번호 수정 · 감사 로그 헬퍼
# ==============================================================================
def hash_pw(pw_text):
    return hashlib.sha256(str(pw_text).encode("utf-8")).hexdigest()

def get_default_admin_pw():
    try:
        return str(st.secrets["ADMIN_PASSWORD"])
    except Exception:
        return "fiti1234"

if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False
if "current_user_label" not in st.session_state:
    st.session_state["current_user_label"] = None
if "current_user_role" not in st.session_state:
    st.session_state["current_user_role"] = None
if "view_mode" not in st.session_state:
    st.session_state["view_mode"] = "dashboard"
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

def update_user_password(username, new_password):
    new_hash = hash_pw(new_password)
    if supabase is not None:
        try:
            supabase.table("qa_users").update({"password_hash": new_hash}).eq("username", username).execute()
            return True, f"'{username}' 계정의 비밀번호가 Supabase DB에 안전하게 변경되었습니다."
        except Exception:
            pass
    for u in st.session_state["local_users"]:
        if u["username"] == username:
            u["password_hash"] = new_hash
            return True, f"'{username}' 계정의 비밀번호가 변경되었습니다. (세션 저장)"
    return False, "해당 계정을 찾을 수 없습니다."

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

# ==============================================================================
# 첫 화면 통합 로그인 게이트
# ==============================================================================
def render_login_gate():
    now_str = datetime.now().strftime("%Y.%m.%d %H:%M")
    st.markdown("<div style='height:24px;'></div>", unsafe_allow_html=True)
    _, col_img, col_login, _ = st.columns([0.2, 1.25, 1.05, 0.2], gap="large")

    with col_img:
        img_candidates = [
            "다이소 로그인 화면.png",
            "다이소.png",
            "다이소.jpg",
            "daiso.png",
            "daiso.jpg"
        ]
        found_img = next((p for p in img_candidates if os.path.exists(p)), None)
        with st.container(border=True):
            if found_img:
                st.image(found_img, use_container_width=True)
            else:
                st.info("저장소 루트 폴더에 `다이소 로그인 화면.png` 파일을 추가해 주세요.")
            st.caption("ASUNG DAISO × FITI | 협력사 품질(QA) 통합 관리 시스템")

    with col_login:
        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
        with st.container(border=True):
            st.subheader("🔐 시스템 로그인")
            st.caption("관리자 또는 등록된 담당자 계정으로 로그인해 주세요.")

            with st.form("main_login_form"):
                login_id = st.text_input("아이디 (이메일)", value="kshan@fiti.re.kr", placeholder="이메일 주소 입력")
                login_pw = st.text_input("비밀번호", type="password", placeholder="비밀번호 입력")
                submitted = st.form_submit_button("🔓 대시보드 접속하기", type="primary", use_container_width=True)
                if submitted:
                    users_list, _ = fetch_users()
                    pw_hashed = hash_pw(login_pw)
                    matched = next(
                        (u for u in users_list if u.get("username") == login_id.strip() and u.get("password_hash") == pw_hashed),
                        None
                    )
                    is_fallback_admin = (
                        login_id.strip() == "kshan@fiti.re.kr"
                        and login_pw == get_default_admin_pw()
                        and not any(u.get("username") == "kshan@fiti.re.kr" for u in users_list)
                    )
                    if matched or is_fallback_admin:
                        u_name = matched["name"] if matched else "관리자"
                        u_role = matched["role"] if matched else "Admin"
                        st.session_state["authenticated"] = True
                        st.session_state["current_user_label"] = f"{u_name} ({login_id.strip()})"
                        st.session_state["current_user_role"] = u_role
                        st.session_state["view_mode"] = "dashboard"
                        add_audit_log(st.session_state["current_user_label"], u_role, "시스템 로그인", "성공")
                        st.rerun()
                    else:
                        add_audit_log(f"미인증 ({login_id.strip()})", "Unknown", "로그인 시도", "실패")
                        st.error("아이디 또는 비밀번호가 일치하지 않습니다.")

            st.caption(f"🔒 SHA-256 Encrypted  |  {now_str}")

# 미인증 상태면 첫 화면으로 통합 로그인 게이트만 표시하고 중단
if not st.session_state["authenticated"]:
    render_login_gate()
    st.stop()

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

# 3단계 판정 분류 함수 (합격 / 불합격 / 기타(판정 없음))
def classify_status(val):
    s = str(val).strip().lower()
    # 3. 기타(판정 없음): N/A, **, -, 빈값
    if not s or s in ['nan', 'none', 'n/a', '**', '-', '(필드 값 없음)']:
        return '기타(판정 없음)'
    # 2. 불합격: FAIL, 부적합, 불합격 (먼저 판별하여 부적합이 적합으로 오분류되지 않도록 방지)
    if any(kw in s for kw in ['fail', '부적합', '불합격']):
        return '불합격'
    # 1. 합격: PASS, 적합
    if any(kw in s for kw in ['pass', '적합']):
        return '합격'
    return '기타(판정 없음)'

# 안전한 불합격 판정 함수 (classify_status 연동)
def is_fail_status(val):
    return classify_status(val) == '불합격'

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
    fail_summary_pie, top10_reasons, company_fails, comp_pie_df, company_col, guide_records, other_count=0
):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]
    today_str = datetime.now().strftime("%Y.%m.%d")
    judged_total = pass_count + fail_count
    pass_rate = (pass_count / judged_total * 100) if judged_total > 0 else 0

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
        ("기타 (판정 없음)", f"{other_count:,} 건", AMBER)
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
    pr_p.text = f"✅ 판정대상 합격률 (Pass Rate): {pass_rate:.1f}%   (합격 {pass_count:,}건 / 판정대상 {judged_total:,}건 · 불합격 {fail_rate:.1f}% · 기타 {other_count:,}건)"
    pr_p.font.size = Pt(14)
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
    ip3.space_before = Pt(5)

    s2 = prs.slides.add_slide(blank_layout)
    apply_dark_canvas(s2, "02 | DEFECT ITEM ANALYSIS", f"{category_title} 불합격 항목별 점유율 및 빈도 순위")

    c_l2 = s2.shapes.add_shape(1, Inches(0.65), Inches(1.2), Inches(5.88), Inches(5.75))
    c_l2.fill.solid()
    c_l2.fill.fore_color.rgb = CARD_DARK
    c_l2.line.color.rgb = BORDER_DARK
    s2.shapes.add_picture(img_pie, Inches(0.75), Inches(1.75), width=Inches(5.68))

    c_r2 = s2.shapes.add_shape(1, Inches(6.8), Inches(1.2), Inches(5.88), Inches(5.75))
    c_r2.fill.solid()
    c_r2.fill.fore_color.rgb = CARD_DARK
    c_r2.line.color.rgb = BORDER_DARK
    s2.shapes.add_picture(img_bar, Inches(6.9), Inches(1.75), width=Inches(5.68))

    s3 = prs.slides.add_slide(blank_layout)
    apply_dark_canvas(s3, "03 | VENDOR RISK ANALYSIS", f"{category_title} 신청업체별 불합격 발생 현황")

    c_l3 = s3.shapes.add_shape(1, Inches(0.65), Inches(1.2), Inches(6.0), Inches(5.75))
    c_l3.fill.solid()
    c_l3.fill.fore_color.rgb = CARD_DARK
    c_l3.line.color.rgb = BORDER_DARK
    s3.shapes.add_picture(img_comp, Inches(0.75), Inches(1.75), width=Inches(5.8))

    top8_c = company_fails.head(8).reset_index(drop=True)
    t_rows = len(top8_c) + 1
    tbl_s3 = s3.shapes.add_table(t_rows, 3, Inches(6.95), Inches(1.2), Inches(5.73), Inches(0.55 * t_rows)).table
    tbl_s3.columns[0].width = Inches(0.85)
    tbl_s3.columns[1].width = Inches(3.58)
    tbl_s3.columns[2].width = Inches(1.3)

    for ci, h_txt in enumerate(["순위", "신청업체명", "불합격"]):
        cell = tbl_s3.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = CARD_ELEVATED
        p = cell.text_frame.paragraphs[0]
        p.text = h_txt
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = ACCENT_BLUE if ci == 0 else TEXT_WHITE
        p.alignment = PP_ALIGN.CENTER

    for ri, r in top8_c.iterrows():
        vals = [f"{ri+1}위", str(r[company_col]), f"{int(r['불합격 건수'])}건"]
        for ci, v in enumerate(vals):
            cell = tbl_s3.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = CARD_ELEVATED if ri % 2 == 1 else CARD_DARK
            p = cell.text_frame.paragraphs[0]
            p.text = v
            p.font.size = Pt(11.5)
            p.font.bold = (ci in [0, 2])
            p.font.color.rgb = CORAL_RED if ci == 2 else (ACCENT_BLUE if ci == 0 else TEXT_WHITE)
            p.alignment = PP_ALIGN.CENTER

    s4 = prs.slides.add_slide(blank_layout)
    apply_dark_canvas(s4, "04 | CORRECTIVE ACTION PLAN", f"{category_title} 핵심 불합격 항목별 개선 가이드 (Top 4)")

    accent_list = [ACCENT_BLUE, EMERALD, AMBER, CORAL_RED]
    top4_g = top10_reasons.head(4).reset_index(drop=True)
    for idx, r in top4_g.iterrows():
        col_i = idx % 2
        row_i = idx // 2
        x_card = Inches(0.65 + col_i * 6.13)
        y_card = Inches(1.2 + row_i * 2.98)
        card_accent = accent_list[idx % len(accent_list)]

        item_nm = str(r['불합격 항목'])
        cnt = int(r['발생 건수'])
        shr = r['점유율(%)']
        g = get_guide_lookup(guide_records, item_nm)

        c_bg = s4.shapes.add_shape(1, x_card, y_card, Inches(5.9), Inches(2.75))
        c_bg.fill.solid()
        c_bg.fill.fore_color.rgb = CARD_DARK
        c_bg.line.color.rgb = BORDER_DARK

        c_bar = s4.shapes.add_shape(1, x_card, y_card, Inches(0.08), Inches(2.75))
        c_bar.fill.solid()
        c_bar.fill.fore_color.rgb = card_accent
        c_bar.line.fill.background()

        gtb = s4.shapes.add_textbox(x_card + Inches(0.22), y_card + Inches(0.14), Inches(5.5), Inches(2.48))
        gtf = gtb.text_frame
        gtf.word_wrap = True

        gp1 = gtf.paragraphs[0]
        gp1.text = f"{idx+1}위. {item_nm}   ({cnt}건 / {shr}%)"
        gp1.font.size = Pt(14)
        gp1.font.bold = True
        gp1.font.color.rgb = TEXT_WHITE

        cause_single = g['cause'].replace('\n', ' ')
        action_single = g['action'].replace('\n', ' ')

        gp2 = gtf.add_paragraph()
        gp2.text = f"▪ 주요 원인: {cause_single}"
        gp2.font.size = Pt(11)
        gp2.font.color.rgb = AMBER
        gp2.space_before = Pt(6)

        gp3 = gtf.add_paragraph()
        gp3.text = f"▪ 개선 대책: {action_single}"
        gp3.font.size = Pt(11)
        gp3.font.bold = True
        gp3.font.color.rgb = EMERALD
        gp3.space_before = Pt(6)

    buf = BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()

# ==============================================================================
# 보고서 2) 1페이지 요약 인포그래픽 PDF/인쇄 리포트
# ==============================================================================
def build_onepage_infographic_html(category_title, total_rows, pass_count, fail_count, fail_rate, top10_reasons, company_fails, company_col, guide_records, other_count=0):
    today_str = datetime.now().strftime("%Y.%m.%d")
    top5 = top10_reasons.head(5).reset_index(drop=True)
    max_v = top5['발생 건수'].max() if not top5.empty else 1

    bars_html = ""
    for i, r in top5.iterrows():
        w_pct = int((r['발생 건수'] / max_v) * 100)
        bars_html += f"""
        <div style="margin-bottom:8px;">
            <div style="display:flex; justify-content:space-between; font-size:11.5px; font-weight:700; margin-bottom:2px;">
                <span>{i+1}위. {esc(r['불합격 항목'])}</span>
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
        comp_rows += f"<tr><td style='font-weight:700; color:#1E3A8A;'>{i+1}</td><td style='text-align:left; font-weight:600;'>{esc(r[company_col])}</td><td style='color:#DC2626; font-weight:700;'>{cnt}건</td><td>{shr}%</td></tr>"

    capa_html = ""
    for i, r in top10_reasons.head(3).iterrows():
        nm = r['불합격 항목']
        g = get_guide_lookup(guide_records, nm)
        c_txt = esc(g['cause']).replace('\n', ' ')
        a_txt = esc(g['action']).replace('\n', ' ')
        capa_html += f"""
        <div style="background:#F8FAFC; border:1px solid #CBD5E1; border-left:4px solid #10B981; border-radius:6px; padding:8px 12px; margin-bottom:8px;">
            <div style="font-size:12px; font-weight:800; color:#0F172A;">{i+1}위. {esc(nm)} ({int(r['발생 건수'])}건)</div>
            <div style="font-size:11px; color:#334155; margin-top:2px;"><strong>원인:</strong> {c_txt}</div>
            <div style="font-size:11px; color:#065F46; margin-top:2px;"><strong>대책:</strong> {a_txt}</div>
        </div>
        """

    top2_share = top10_reasons.head(2)['점유율(%)'].sum() if len(top10_reasons) >= 2 else (top10_reasons.iloc[0]['점유율(%)'] if len(top10_reasons) == 1 else 0)

    html_doc = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>{esc(category_title)} 1페이지 요약 인포그래픽 리포트</title>
<style>
    @page {{ size: A4 landscape; margin: 8mm; }}
    body {{ font-family: 'Malgun Gothic', sans-serif; margin: 0; padding: 16px; background: #E2E8F0; color: #1E293B; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
    .no-print-bar {{ max-width: 277mm; margin: 0 auto 10px auto; background: #1E293B; color: white; padding: 10px 16px; border-radius: 6px; display: flex; justify-content: space-between; align-items: center; }}
    .sheet {{ width: 277mm; min-height: 185mm; margin: 0 auto; background: #FFFFFF; padding: 18px 22px; box-sizing: border-box; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); }}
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
        body {{ background: #FFFFFF !important; padding: 0 !important; margin: 0 !important; }}
        .no-print-bar, .no-print-bar * {{ display: none !important; visibility: hidden !important; height: 0 !important; overflow: hidden !important; margin: 0 !important; padding: 0 !important; }}
        .sheet {{ box-shadow: none !important; border-radius: 0 !important; width: 100% !important; min-height: auto !important; padding: 0 !important; margin: 0 !important; }}
    }}
</style>
</head>
<body>
<div class="no-print-bar">
    <span style="font-size:13px;">📄 <strong>A4 1페이지 요약 인포그래픽</strong>입니다. 우측 버튼을 눌러 PDF로 저장하세요. (인쇄 시 이 안내 바는 자동 제거됩니다)</span>
    <button onclick="window.print()" style="background:#3B82F6; color:white; border:none; padding:7px 16px; border-radius:5px; font-weight:700; cursor:pointer;">🖨️ 1페이지 PDF 저장 / 인쇄</button>
</div>
<div class="sheet">
    <div class="top-bar">
        <div>
            <span style="font-size:10px; font-weight:800; color:#2563EB; letter-spacing:1px;">EXECUTIVE ONE-PAGE QUALITY BRIEF</span>
            <div style="font-size:20px; font-weight:900; color:#0F172A;">📦 {esc(category_title)} 품질(QA) 현황 1페이지 요약 보고서</div>
        </div>
        <div style="text-align:right; font-size:11px; color:#475569;">
            <strong>FITI시험연구원 상해지사</strong> | 기준일: {today_str}
        </div>
    </div>

    <div class="kpi-row">
        <div class="kpi" style="border-top:3px solid #2563EB;"><div style="font-size:11px; color:#64748B; font-weight:700;">총 검사 진행</div><div style="font-size:22px; font-weight:900; color:#0F172A;">{total_rows:,}건</div></div>
        <div class="kpi" style="border-top:3px solid #10B981;"><div style="font-size:11px; color:#64748B; font-weight:700;">최종 합격</div><div style="font-size:22px; font-weight:900; color:#059669;">{pass_count:,}건</div></div>
        <div class="kpi" style="border-top:3px solid #EF4444;"><div style="font-size:11px; color:#64748B; font-weight:700;">최종 불합격</div><div style="font-size:22px; font-weight:900; color:#DC2626;">{fail_count:,}건</div></div>
        <div class="kpi" style="border-top:3px solid #F59E0B;"><div style="font-size:11px; color:#64748B; font-weight:700;">기타 (판정 없음)</div><div style="font-size:22px; font-weight:900; color:#D97706;">{other_count:,}건</div></div>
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
    return html_doc.encode("utf-8")

# ==============================================================================
# 보고서 3) 업체별 개별 맞춤형 품질 분석 리포트
# ==============================================================================
def build_vendor_custom_report(category_title, vendor_name, df_vendor_all, df_vendor_fail, reason_col, guide_records, status_col=None):
    today_str = datetime.now().strftime("%Y년 %m월 %d일")
    v_total = len(df_vendor_all)
    if status_col and status_col in df_vendor_all.columns:
        v_status = df_vendor_all[status_col].apply(classify_status)
        v_pass = int((v_status == '합격').sum())
        v_fail = int((v_status == '불합격').sum())
        v_other = int((v_status == '기타(판정 없음)').sum())
    else:
        v_fail = len(df_vendor_fail)
        v_pass = v_total - v_fail
        v_other = 0
    v_judged = v_pass + v_fail
    v_rate = (v_fail / v_judged * 100) if v_judged > 0 else 0

    v_reasons = df_vendor_fail[reason_col].value_counts().reset_index()
    v_reasons.columns = ['불합격 항목', '발생 건수']
    v_reasons['비중(%)'] = (v_reasons['발생 건수'] / v_fail * 100).round(1) if v_fail > 0 else 0

    reason_rows = ""
    capa_cards = ""
    for i, r in v_reasons.iterrows():
        nm = r['불합격 항목']
        cnt = int(r['발생 건수'])
        shr = r['비중(%)']
        g = get_guide_lookup(guide_records, nm)
        c_html = esc(g['cause']).replace('\n', '<br>')
        a_html = esc(g['action']).replace('\n', '<br>')
        reason_rows += f"<tr><td style='font-weight:700; color:#1E3A8A;'>{i+1}위</td><td style='text-align:left; font-weight:700;'>{esc(nm)}</td><td style='color:#DC2626; font-weight:800;'>{cnt}건</td><td>{shr}%</td></tr>"
        capa_cards += f"""
        <div style="border:1px solid #CBD5E1; border-left:5px solid #2563EB; border-radius:8px; padding:14px 18px; margin-bottom:12px; background:#F8FAFC; page-break-inside:avoid;">
            <div style="display:flex; justify-content:space-between; margin-bottom:6px;">
                <strong style="font-size:15px; color:#0F172A;">[{i+1}순위 시정항목] {esc(nm)}</strong>
                <span style="background:#FEE2E2; color:#B91C1C; padding:2px 10px; border-radius:12px; font-size:12px; font-weight:700;">귀사 불합격 {cnt}건 ({shr}%)</span>
            </div>
            <div style="font-size:13px; color:#334155; margin-bottom:4px;"><strong>▪ 주요 발생 원인:</strong><br>{c_html}</div>
            <div style="font-size:13px; color:#065F46;"><strong>▪ 권장 공정 개선 대책:</strong><br>{a_html}</div>
        </div>
        """

    html_doc = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>[{esc(vendor_name)}] 개별 품질(QA) 분석 및 시정조치 요청서</title>
<style>
    body {{ font-family: 'Malgun Gothic', sans-serif; color: #1E293B; margin: 0; padding: 30px; background: #FFFFFF; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
    .no-print-bar {{ max-width: 960px; margin: 0 auto 20px auto; background: #EFF6FF; border: 1px solid #BFDBFE; padding: 12px 16px; border-radius: 8px; display: flex; justify-content: space-between; align-items: center; }}
    .container {{ max-width: 960px; margin: 0 auto; }}
    .header {{ border-bottom: 3px solid #0F172A; padding-bottom: 14px; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: flex-end; }}
    .kpi-grid {{ display: flex; gap: 14px; margin-bottom: 24px; }}
    .kpi-card {{ flex: 1; border: 1px solid #CBD5E1; border-radius: 8px; padding: 16px; background: #F8FAFC; }}
    h2 {{ font-size: 17px; color: #0F172A; border-left: 4px solid #2563EB; padding-left: 10px; margin-top: 26px; margin-bottom: 12px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; margin-bottom: 20px; }}
    th, td {{ border: 1px solid #CBD5E1; padding: 9px; text-align: center; }}
    th {{ background: #1E293B; color: #FFFFFF; }}
    @media print {{
        body {{ padding: 0 !important; margin: 0 !important; }}
        .no-print-bar, .no-print-bar * {{ display: none !important; visibility: hidden !important; height: 0 !important; overflow: hidden !important; margin: 0 !important; padding: 0 !important; }}
        .container {{ max-width: 100% !important; margin: 0 !important; padding: 0 !important; }}
    }}
</style>
</head>
<body>
<div class="no-print-bar">
    <span style="font-size:13px; color:#1E40AF; font-weight:700;">🏢 [{esc(vendor_name)}] 전용 맞춤형 품질 피드백 리포트입니다. (PDF 저장 시 이 안내 바는 자동 제거됩니다)</span>
    <button onclick="window.print()" style="background:#2563EB; color:white; border:none; padding:8px 16px; border-radius:6px; font-weight:700; cursor:pointer;">🖨️ PDF 저장 / 인쇄하기</button>
</div>

<div class="container">
    <div class="header">
        <div>
            <div style="font-size:11px; font-weight:800; color:#2563EB; letter-spacing:1px;">VENDOR QUALITY FEEDBACK & CAPA REPORT ({esc(category_title)})</div>
            <div style="font-size:24px; font-weight:900; color:#0F172A; margin-top:4px;">📋 [{esc(vendor_name)}] 품질 시험 분석 및 개선 가이드</div>
        </div>
        <div style="text-align:right; font-size:12px; color:#475569;">
            <strong>FITI Testing & Research Institute</strong><br>발행일자: {today_str}
        </div>
    </div>

    <div style="background:#F1F5F9; border-radius:8px; padding:14px 18px; margin-bottom:20px; font-size:13px; line-height:1.6;">
        귀사의 지속적인 품질 향상과 무결점 납품 지원에 감사드립니다.<br>
        본 리포트는 <strong>[{esc(category_title)}]</strong> 의뢰 건 중 <strong>{esc(vendor_name)}</strong>의 시험 결과를 심층 분석한 자료로, 불합격 발생 항목에 대한 근본 원인 파악 및 공정 개선(CAPA) 수립에 활용해 주시기 바랍니다.
    </div>

    <div class="kpi-grid">
        <div class="kpi-card" style="border-top:4px solid #2563EB;"><div style="font-size:12px; color:#64748B; font-weight:700;">귀사 총 의뢰 건수</div><div style="font-size:24px; font-weight:900; margin-top:4px;">{v_total:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #059669;"><div style="font-size:12px; color:#64748B; font-weight:700;">합격 건수</div><div style="font-size:24px; font-weight:900; color:#059669; margin-top:4px;">{v_pass:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #DC2626;"><div style="font-size:12px; color:#64748B; font-weight:700;">불합격 건수</div><div style="font-size:24px; font-weight:900; color:#DC2626; margin-top:4px;">{v_fail:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #F59E0B;"><div style="font-size:12px; color:#64748B; font-weight:700;">기타 (판정 없음)</div><div style="font-size:24px; font-weight:900; color:#D97706; margin-top:4px;">{v_other:,} 건</div></div>
        <div class="kpi-card" style="border-top:4px solid #7C3AED;"><div style="font-size:12px; color:#64748B; font-weight:700;">귀사 불합격률</div><div style="font-size:24px; font-weight:900; color:#7C3AED; margin-top:4px;">{v_rate:.1f} %</div></div>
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
    return html_doc.encode("utf-8")

# ==============================================================================
# 관리자 보안 콘솔 렌더링 함수 (Admin 전용)
# ==============================================================================
def render_admin_console():
    now_str = datetime.now().strftime("%Y.%m.%d %H:%M")

    if st.session_state.get("current_user_role") != "Admin":
        st.error("관리자(Admin) 권한이 필요한 페이지입니다.")
        return

    st.markdown(f"""
<div style="display:flex; justify-content:space-between; align-items:center; background:#111827; border:1px solid #1F2937; border-left:5px solid #3B82F6; border-radius:12px; padding:16px 22px; margin-bottom:22px;">
<div>
<div style="font-size:12px; font-weight:800; color:#60A5FA; letter-spacing:0.8px;">FITI QA DASHBOARD · SECURITY CONTROL PANEL</div>
<div style="font-size:22px; font-weight:900; color:#F9FAFB; margin-top:2px;">🛡️ 관리자 권한 및 보안 설정 콘솔</div>
</div>
<div style="text-align:right; font-size:12.5px; color:#9CA3AF;">
<span style="background:rgba(16,185,129,0.15); color:#34D399; padding:4px 10px; border-radius:999px; font-weight:700; margin-right:10px;">● System Active</span>
<span>{now_str}</span>
</div>
</div>
""", unsafe_allow_html=True)

    users_list, db_users_ok = fetch_users()
    logs_list, db_logs_ok = fetch_audit_logs()

    if not db_users_ok or not db_logs_ok:
        st.info("ℹ️ 현재 세션 메모리 모드로 동작 중입니다. Supabase에 `qa_users`, `qa_audit_logs` 테이블을 생성하면 자동으로 DB 영구 저장 모드로 전환됩니다.")

    col_left, col_right = st.columns([1.4, 1.05])

    # [좌측 카드] RBAC 등록된 담당자 목록
    with col_left:
        with st.container(border=True):
            h_l1, h_l2 = st.columns([2.2, 1.0])
            with h_l1:
                st.markdown("#### 👥 Role-Based Access Control (RBAC)")
                st.caption("등록된 담당자 목록")
            with h_l2:
                st.markdown(f"<div style='text-align:right; color:#9CA3AF; font-size:13px; margin-top:10px;'><strong>{len(users_list)}</strong> Active Staff</div>", unsafe_allow_html=True)

            search_q = st.text_input("담당자 검색", placeholder="🔍 이름 또는 ID로 검색...", label_visibility="collapsed", key="admin_user_search")
            filtered_users = [
                u for u in users_list
                if not search_q.strip() or search_q.strip().lower() in str(u.get("name", "")).lower() or search_q.strip().lower() in str(u.get("username", "")).lower()
            ]

            admins = [u for u in filtered_users if u.get("role") == "Admin"]
            normal_users = [u for u in filtered_users if u.get("role") != "Admin"]

            st.markdown("<div style='margin-top:12px; margin-bottom:6px;'><span class='admin-role-pill-admin'>[관리자 / Admin]</span></div>", unsafe_allow_html=True)
            if admins:
                for u in admins:
                    st.markdown(
                        f"<div class='admin-user-row'>"
                        f"<div><strong>{esc(u.get('name', ''))}</strong> <span style='color:#9CA3AF;'>({esc(u.get('username', ''))})</span></div>"
                        f"<div><span class='admin-role-pill-admin'>Admin</span><span class='admin-status-dot'>● Active</span></div>"
                        f"</div>",
                        unsafe_allow_html=True
                    )
            else:
                st.markdown("<div style='padding:10px 14px; color:#6B7280; font-size:13px;'>검색된 관리자가 없습니다.</div>", unsafe_allow_html=True)

            st.markdown("<div style='margin-top:18px; margin-bottom:6px;'><span class='admin-role-pill-user'>[사용자 / User]</span></div>", unsafe_allow_html=True)
            if normal_users:
                for u in normal_users:
                    st.markdown(
                        f"<div class='admin-user-row'>"
                        f"<div><strong>{esc(u.get('name', ''))}</strong> <span style='color:#9CA3AF;'>({esc(u.get('username', ''))})</span></div>"
                        f"<div><span class='admin-role-pill-user'>User</span><span class='admin-status-dot'>● Active</span></div>"
                        f"</div>",
                        unsafe_allow_html=True
                    )
            else:
                st.markdown("<div style='padding:12px 14px; background:#1F2937; border-radius:8px; color:#9CA3AF; font-size:13px;'>등록된 사용자가 없습니다.</div>", unsafe_allow_html=True)

    # [우측 카드] 담당자 추가 / 비밀번호 수정 / 담당자 삭제 (3탭)
    with col_right:
        with st.container(border=True):
            st.markdown("#### ⚙️ Account Management")
            st.caption("담당자 등록 · 비밀번호 변경 · 삭제")
            u_tab1, u_tab2, u_tab3 = st.tabs(["➕ 담당자 추가", "🔑 비밀번호 수정", "🗑️ 담당자 삭제"])

            with u_tab1:
                with st.form("add_user_form", clear_on_submit=True):
                    new_id = st.text_input("ID (Username)", placeholder="예: gdhong@fiti.re.kr")
                    new_name = st.text_input("이름 (Full Name)", placeholder="홍길동")
                    new_pw = st.text_input("비밀번호 입력 (Password)", type="password", placeholder="초기 비밀번호")
                    new_role_label = st.selectbox("권한 설정", ["사용자 (User)", "관리자 (Admin)"])
                    reg_clicked = st.form_submit_button("➕ 담당자 등록 (Register User)", type="primary", use_container_width=True)
                    if reg_clicked:
                        if not new_id.strip() or not new_name.strip() or not new_pw.strip():
                            st.warning("ID, 이름, 비밀번호를 모두 입력해 주세요.")
                        elif any(u.get("username") == new_id.strip() for u in users_list):
                            st.warning("이미 등록된 ID입니다.")
                        else:
                            role_val = "Admin" if "Admin" in new_role_label else "User"
                            ok, msg = register_user(new_id, new_name, new_pw, role_val)
                            if ok:
                                add_audit_log(st.session_state["current_user_label"], "Admin", f"담당자 등록 ({new_name.strip()} / {role_val})", "성공")
                                st.success(msg)
                                st.rerun()

            with u_tab2:
                all_user_options = [f"{u.get('name', '')} ({u.get('username', '')})" for u in users_list]
                if all_user_options:
                    with st.form("change_pw_form", clear_on_submit=True):
                        selected_label = st.selectbox("비밀번호를 변경할 담당자 선택", all_user_options)
                        pw_new1 = st.text_input("새 비밀번호", type="password", placeholder="새 비밀번호 입력")
                        pw_new2 = st.text_input("새 비밀번호 확인", type="password", placeholder="새 비밀번호 다시 입력")
                        pw_submit = st.form_submit_button("🔑 비밀번호 변경 저장", type="primary", use_container_width=True)
                        if pw_submit:
                            if not pw_new1.strip():
                                st.warning("새 비밀번호를 입력해 주세요.")
                            elif pw_new1 != pw_new2:
                                st.error("새 비밀번호와 확인 비밀번호가 일치하지 않습니다.")
                            else:
                                target_username = selected_label.split("(")[-1].rstrip(")")
                                ok, msg = update_user_password(target_username, pw_new1)
                                if ok:
                                    add_audit_log(st.session_state["current_user_label"], "Admin", f"비밀번호 변경 ({target_username})", "성공")
                                    st.success(msg)
                                    st.rerun()
                                else:
                                    st.error(msg)
                else:
                    st.info("등록된 담당자가 없습니다.")

            with u_tab3:
                deletable = [u["username"] for u in users_list if u.get("username") != "kshan@fiti.re.kr"]
                if deletable:
                    del_target = st.selectbox("삭제할 담당자 선택", deletable, key="del_user_sel")
                    if st.button("🗑️ 선택한 담당자 삭제", use_container_width=True, key="btn_del_user"):
                        ok, msg = remove_user(del_target)
                        if ok:
                            add_audit_log(st.session_state["current_user_label"], "Admin", f"담당자 삭제 ({del_target})", "성공")
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)
                else:
                    st.markdown("<div style='color:#6B7280; font-size:13px; padding:12px 4px;'>삭제 가능한 추가 계정이 없습니다. (기본 관리자 계정은 보호됩니다)</div>", unsafe_allow_html=True)

    # [하단 카드] 로그인 및 작업 감사 로그
    with st.container(border=True):
        st.markdown("#### 📋 Login & Activity Audit Log")
        st.caption("로그인 및 주요 보안 작업 기록 로그")
        if logs_list:
            log_df = pd.DataFrame(logs_list)[["timestamp", "user_label", "role", "activity", "status"]].rename(
                columns={
                    "timestamp": "일시 (Timestamp)",
                    "user_label": "사용자 (User)",
                    "role": "권한 (Role)",
                    "activity": "작업 내용 (Activity)",
                    "status": "상태 (Status)"
                }
            )
            st.dataframe(log_df, use_container_width=True, hide_index=True, height=280)
        else:
            st.info("기록된 감사 로그가 없습니다.")

# ==============================================================================
# 공통 대시보드 렌더링 함수 (1~5번 카테고리 탭 공용)
# ==============================================================================
def render_qa_dashboard(df_sub, df_fail_sub, reason_col, company_col, key_prefix, category_title, guide_records, status_col=None):
    total_rows = len(df_sub)
    if status_col and status_col in df_sub.columns:
        status_series = df_sub[status_col].apply(classify_status)
        pass_count = int((status_series == '합격').sum())
        fail_count = int((status_series == '불합격').sum())
        other_count = int((status_series == '기타(판정 없음)').sum())
    else:
        fail_count = len(df_fail_sub)
        pass_count = total_rows - fail_count
        other_count = 0

    judged_count = pass_count + fail_count
    fail_rate = (fail_count / judged_count * 100) if judged_count > 0 else 0
    pass_rate = (pass_count / judged_count * 100) if judged_count > 0 else 0

    if total_rows == 0:
        st.info(f"'{category_title}' 카테고리에 해당하는 검사 데이터가 없습니다.")
        return

    if fail_count > 0:
        fail_summary = df_fail_sub[reason_col].value_counts().reset_index()
        fail_summary.columns = ['불합격 항목', '발생 건수']
        fail_summary['점유율(%)'] = (fail_summary['발생 건수'] / fail_count * 100).round(1)
        top10_reasons = fail_summary.head(10).sort_values('발생 건수', ascending=False).reset_index(drop=True)

        cond_others = fail_summary['점유율(%)'] <= 5.0
        if cond_others.any():
            others_count = fail_summary.loc[cond_others, '발생 건수'].sum()
            fail_summary_pie = fail_summary[~cond_others].copy().sort_values('발생 건수', ascending=False)
            others_df = pd.DataFrame([{'불합격 항목': '기타', '발생 건수': others_count, '점유율(%)': round((others_count / fail_count) * 100, 1)}])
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

        today_file = datetime.now().strftime("%Y%m%d")
        pptx_bytes = build_visual_pptx_cached(
            category_title, total_rows, pass_count, fail_count, fail_rate,
            fail_summary_pie, top10_reasons, company_fails, comp_pie_df, company_col, guide_records, other_count=other_count
        )
        onepage_bytes = build_onepage_infographic_html(
            category_title, total_rows, pass_count, fail_count, fail_rate,
            top10_reasons, company_fails, company_col, guide_records, other_count=other_count
        )

        with st.container():
            st.markdown(
                f'<div style="background:#1E293B; border:1px solid #334155; border-left:5px solid #3B82F6; padding:12px 18px; border-radius:8px; margin-bottom:12px;">'
                f'<span style="color:#F8FAFC; font-weight:800; font-size:15px;">📤 [{esc(category_title)}] 전문가용 보고서 & 업체 맞춤형 리포트 내보내기</span>'
                f'<span style="color:#94A3B8; font-size:12.5px; margin-left:10px;">(7번 탭 \'품질 개선 가이드\' 시트 내용이 자동 반영됩니다)</span>'
                f'</div>',
                unsafe_allow_html=True
            )

            c_btn1, c_btn2, c_sel, c_btn3 = st.columns([1.2, 1.2, 1.3, 1.3])
            with c_btn1:
                st.download_button(
                    label="📊 차트 포함 4장 PPT (.pptx)",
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
                    category_title, selected_vendor, df_v_all, df_v_fail, reason_col, guide_records, status_col=status_col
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

    # --- 상단 KPI 카드 (합격 / 불합격 / 기타(판정 없음) 3단계 분리) ---
    st.markdown(f"""
<div style="display: flex; gap: 16px; margin-bottom: 24px; flex-wrap: wrap;">
<div style="flex: 1; min-width: 180px; background: #1F2937; padding: 22px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #3B82F6;">
<div style="color: #9CA3AF; font-size: 14px; font-weight: 700; margin-bottom: 8px;">[{esc(category_title)}] 총 검사 진행</div>
<div style="color: #F9FAFB; font-size: 30px; font-weight: 900;">{total_rows:,} <span style="font-size: 15px; font-weight: normal; color: #9CA3AF;">건</span></div>
</div>
<div style="flex: 1; min-width: 180px; background: #1F2937; padding: 22px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #10B981;">
<div style="color: #9CA3AF; font-size: 14px; font-weight: 700; margin-bottom: 8px;">최종 합격 (PASS·적합)</div>
<div style="color: #10B981; font-size: 30px; font-weight: 900;">{pass_count:,} <span style="font-size: 15px; font-weight: normal; color: #9CA3AF;">건</span></div>
</div>
<div style="flex: 1; min-width: 180px; background: #1F2937; padding: 22px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #EF4444;">
<div style="color: #9CA3AF; font-size: 14px; font-weight: 700; margin-bottom: 8px;">최종 불합격 (FAIL·부적합)</div>
<div style="color: #EF4444; font-size: 30px; font-weight: 900;">{fail_count:,} <span style="font-size: 15px; font-weight: normal; color: #9CA3AF;">건</span></div>
</div>
<div style="flex: 1; min-width: 180px; background: #1F2937; padding: 22px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #F59E0B;">
<div style="color: #9CA3AF; font-size: 14px; font-weight: 700; margin-bottom: 8px;">기타 (판정 없음 · N/A·**)</div>
<div style="color: #F59E0B; font-size: 30px; font-weight: 900;">{other_count:,} <span style="font-size: 15px; font-weight: normal; color: #9CA3AF;">건</span></div>
</div>
<div style="flex: 1; min-width: 180px; background: #1F2937; padding: 22px; border-radius: 12px; border: 1px solid #374151; border-left: 6px solid #8B5CF6;">
<div style="color: #9CA3AF; font-size: 14px; font-weight: 700; margin-bottom: 8px;">종합 불합격률 (판정대상 기준)</div>
<div style="color: #8B5CF6; font-size: 30px; font-weight: 900;">{fail_rate:.1f}%</div>
</div>
</div>
""", unsafe_allow_html=True)

    # --- 전체 합격률(Pass Rate) 현황 바 ---
    pass_bar_text = f"합격 {pass_rate:.1f}%" if pass_rate >= 12 else ""
    st.markdown(f"""
<div style="background: #1F2937; border: 1px solid #374151; border-radius: 12px; padding: 20px 24px; margin-bottom: 36px;">
<div style="display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 12px; flex-wrap: wrap; gap: 8px;">
<div style="font-size: 17px; font-weight: 800; color: #F9FAFB;">✅ [{esc(category_title)}] 판정대상 합격률 (Pass Rate)</div>
<div>
<span style="font-size: 28px; font-weight: 900; color: #10B981;">{pass_rate:.1f}%</span>
<span style="font-size: 14px; color: #9CA3AF; margin-left: 8px;">(합격 {pass_count:,}건 / 판정대상 {judged_count:,}건 · 불합격 {fail_rate:.1f}% · 기타 {other_count:,}건 제외)</span>
</div>
</div>
<div style="width: 100%; height: 22px; background-color: #EF4444; border-radius: 999px; overflow: hidden; display: flex;">
<div style="width: {pass_rate:.2f}%; height: 100%; background: linear-gradient(90deg, #059669, #10B981); display: flex; align-items: center; justify-content: center; color: #FFFFFF; font-size: 12px; font-weight: 800;">{pass_bar_text}</div>
</div>
</div>
""", unsafe_allow_html=True)

    if fail_count == 0:
        st.success(f"🎉 '{category_title}' 카테고리에 해당하는 불합격 데이터가 존재하지 않습니다. (합격 {pass_count:,}건 / 기타 {other_count:,}건)")
        return

    premium_colors = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#06B6D4', '#F97316', '#14B8A6', '#6366F1']
    unique_items = fail_summary_pie['불합격 항목'].tolist()
    color_map = {item: premium_colors[i % len(premium_colors)] for i, item in enumerate(unique_items) if item != '기타'}
    color_map['기타'] = '#4B5563'

    st.markdown("### 📊 불합격 항목별 점유율")
    col_left1, _ = st.columns([2.2, 0.8])
    with col_left1:
        fig_pie = px.pie(
            fail_summary_pie, names='불합격 항목', values='발생 건수', hole=0.5,
            color='불합격 항목', color_discrete_map=color_map
        )
        fig_pie.update_traces(
            textposition='inside', textinfo='percent+label',
            textfont=dict(size=18, color='white', family="Arial Black"),
            marker=dict(line=dict(color='#0E1117', width=2)), sort=False
        )
        fig_pie.update_layout(
            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', title=None,
            legend=dict(orientation="v", yanchor="middle", y=0.5, xanchor="left", x=1.02, font=dict(size=22, color="#F9FAFB"), itemsizing="constant", tracegroupgap=10),
            margin=dict(t=20, b=20, l=0, r=200), height=550
        )
        st.plotly_chart(fig_pie, use_container_width=True, key=f"{key_prefix}_pie_reason")

    st.divider()

    st.markdown("### 📈 주요 불합격 빈도 순위 (1위 ~ 10위)")
    top10_reasons_chart = top10_reasons.copy()
    top10_reasons_chart['순위_항목'] = [f"{i+1}. {row['불합격 항목']}" for i, row in top10_reasons_chart.iterrows()]
    bar_color_map = {f"{i+1}. {row['불합격 항목']}": color_map.get(row['불합격 항목'], '#3B82F6') for i, row in top10_reasons_chart.iterrows()}

    fig_bar = px.bar(
        top10_reasons_chart, x='발생 건수', y='순위_항목', orientation='h',
        text='발생 건수', color='순위_항목', color_discrete_map=bar_color_map
    )
    fig_bar.update_traces(textfont=dict(size=18, color="#F9FAFB", family="Arial Black"), textposition="outside")
    fig_bar.update_layout(
        template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
        showlegend=False, xaxis_title="", yaxis_title="",
        yaxis=dict(categoryorder="array", categoryarray=top10_reasons_chart['순위_항목'].tolist()[::-1], tickfont=dict(size=18, color="#F9FAFB")),
        margin=dict(t=20, b=20, l=10, r=60), height=600
    )
    st.plotly_chart(fig_bar, use_container_width=True, key=f"{key_prefix}_bar_top10")

    st.divider()

    st.markdown("### 🏢 신청업체별 불합격 발생 현황 (Top 6 및 기타)")
    comp_pie_df['도넛_라벨'] = comp_pie_df[company_col].apply(lambda x: str(x).split()[0] if str(x).strip() else str(x))
    comp_unique = comp_pie_df[company_col].tolist()
    comp_color_map = {comp: premium_colors[i % len(premium_colors)] for i, comp in enumerate(comp_unique) if comp != '기타'}
    comp_color_map['기타'] = '#4B5563'

    col_left2, _ = st.columns([2.5, 0.5])
    with col_left2:
        fig_comp_pie = px.pie(
            comp_pie_df, names=company_col, values='불합격 건수', hole=0.5,
            color=company_col, color_discrete_map=comp_color_map, custom_data=['도넛_라벨']
        )
        fig_comp_pie.update_traces(
            textposition='inside', texttemplate='%{customdata[0]}<br>%{percent}',
            textfont=dict(size=16, color='white', family="Arial Black"),
            marker=dict(line=dict(color='#0E1117', width=2)), sort=False
        )
        fig_comp_pie.update_layout(
            template='plotly_dark', paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', title=None,
            legend=dict(orientation="v", yanchor="middle", y=0.5, xanchor="left", x=1.02, font=dict(size=20, color="#F9FAFB"), itemsizing="constant", tracegroupgap=12),
            margin=dict(t=20, b=20, l=0, r=320), height=600
        )
        st.plotly_chart(fig_comp_pie, use_container_width=True, key=f"{key_prefix}_pie_comp")

    st.markdown("<br>", unsafe_allow_html=True)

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
.qa-full-table { width: 100%; border-collapse: collapse; background-color: #111827; color: #F9FAFB; font-size: 13px; border: 1px solid #374151; table-layout: auto; }
.qa-full-table th { background-color: #1F2937; color: #F3F4F6; font-weight: 700; padding: 10px 4px; border: 1px solid #374151; text-align: center; vertical-align: middle; line-height: 1.3; word-break: keep-all; }
.qa-full-table td { padding: 8px 4px; border: 1px solid #374151; text-align: center; vertical-align: middle; }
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
                html_table += f"<td class='comp-col'>{esc(val)}</td>"
            elif col == '순위':
                html_table += f"<td class='rank-col'>{esc(val)}</td>"
            elif col == '총 불합격 건수':
                html_table += f"<td class='total-col'>{esc(val)}</td>"
            else:
                html_table += "<td class='zero-val'>0</td>" if val == 0 else f"<td class='nonzero-val'>{esc(val)}</td>"
        html_table += "</tr>"
    html_table += "</tbody></table></div>"
    st.markdown(html_table, unsafe_allow_html=True)

    st.divider()

    st.markdown("### 🛠️ 주요 불합격 항목별 품질 개선 가이드 (Top 10 기준)")
    st.markdown("<p style='color: #9CA3AF; font-size: 14px; margin-bottom: 20px;'>7번 탭 [주요불합격 항목별 품질 개선 가이드] 시트에 등록된 내용이 실시간으로 연동되어 표시됩니다.</p>", unsafe_allow_html=True)

    for i, row in top10_reasons.iterrows():
        item_name = row['불합격 항목']
        count = row['발생 건수']
        share = row['점유율(%)']
        guide = get_guide_lookup(guide_records, item_name)
        badge_color = color_map.get(item_name, '#3B82F6')
        c_disp = esc(guide["cause"]).replace('\n', '<br>')
        a_disp = esc(guide["action"]).replace('\n', '<br>')

        card_html = (
            f'<div style="background: #1F2937; border: 1px solid #374151; border-left: 6px solid {badge_color}; '
            f'border-radius: 10px; padding: 18px 22px; margin-bottom: 14px;">'
            f'<div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px;">'
            f'<div style="font-size: 18px; font-weight: 800; color: #F9FAFB;">'
            f'<span style="color: {badge_color}; margin-right: 6px;">{i+1}위.</span> {esc(item_name)}</div>'
            f'<div style="background: rgba(239, 68, 68, 0.15); color: #F87171; padding: 4px 12px; '
            f'border-radius: 20px; font-size: 13px; font-weight: 700;">불합격 {count}건 ({share}%)</div></div>'
            f'<div style="font-size: 14px; color: #D1D5DB; margin-bottom: 8px; line-height: 1.55;">'
            f'<strong style="color: #FBBF24;">▪ 주요 원인:</strong><br>{c_disp}</div>'
            f'<div style="font-size: 14px; color: #E5E7EB; line-height: 1.6;">'
            f'<strong style="color: #34D399;">▪ 개선 대책:</strong><br>{a_disp}</div>'
            f'</div>'
        )
        st.markdown(card_html, unsafe_allow_html=True)

# 3. 사이드바 (기존 업로드 + Supabase 상태 유지 + 권한별 관리자 버튼 & 로그아웃)
with st.sidebar:
    st.title("⚙️ 데이터 업로드")
    uploaded_file = st.file_uploader("검사 결과 엑셀 (.xlsx, .xls)", type=["xlsx", "xls"])
    st.divider()
    if supabase is None:
        st.error("⚠️ Supabase 연결 실패")
    else:
        st.success("🟢 Supabase 연동 완료")

    st.divider()
    role_badge = "Admin" if st.session_state["current_user_role"] == "Admin" else "User"
    st.markdown(
        f"<div style='background:#1F2937; border:1px solid #374151; border-radius:8px; padding:10px 12px; margin-bottom:10px; font-size:12.5px; color:#E5E7EB;'>"
        f"👤 <strong>접속 계정 ({role_badge}):</strong><br><span style='color:#93C5FD;'>{esc(st.session_state['current_user_label'])}</span>"
        f"</div>",
        unsafe_allow_html=True
    )

    if st.session_state["current_user_role"] == "Admin":
        if st.session_state["view_mode"] == "dashboard":
            if st.button("🛡️ 관리자 권한", use_container_width=True, key="btn_open_admin"):
                st.session_state["view_mode"] = "admin"
                st.rerun()
        else:
            if st.button("📊 대시보드로 돌아가기", type="primary", use_container_width=True, key="btn_back_dashboard"):
                st.session_state["view_mode"] = "dashboard"
                st.rerun()

    if st.button("🔒 시스템 잠금 (로그아웃)", use_container_width=True, key="btn_admin_logout"):
        add_audit_log(
            st.session_state["current_user_label"],
            st.session_state["current_user_role"],
            "시스템 잠금(로그아웃)",
            "성공"
        )
        st.session_state["authenticated"] = False
        st.session_state["current_user_label"] = None
        st.session_state["current_user_role"] = None
        st.session_state["view_mode"] = "dashboard"
        st.rerun()

# 4. 메인 화면 분기 (관리자 보안 콘솔 vs 기존 다이소 품질 관리 대시보드)
if st.session_state["view_mode"] == "admin":
    render_admin_console()
    st.stop()

st.title("📦 다이소 협력사 품질(QA) 통합 대시보드")
st.markdown("<br>", unsafe_allow_html=True)

tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "📊 1. 다이소 TOTAL 분석 차트",
    "🏢 2. 다이소(상해) 분석 차트",
    "🏢 3. 다이소(이우) 분석 차트",
    "🏢 4. 다이소(심천) 분석 차트",
    "🤝 5. 다이소 협력사 분석 차트",
    "📋 6. 상세원본데이터",
    "🛠️ 7. 주요불합격 항목별 품질 개선 가이드"
])

guide_records_snapshot = st.session_state["guide_sheet_df"].to_dict("records")

if uploaded_file is not None:
    try:
        df = load_excel_cached(uploaded_file.getvalue(), uploaded_file.name)

        status_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['판정', 'result', 'status', '합격'])), df.columns[0])
        reason_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['시험항목', '사유', '불합격', '항목', 'reason', 'fail'])), df.columns[1] if len(df.columns) > 1 else df.columns[0])
        company_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['신청업체', '업체', '신청인', '협력사', 'client', 'company'])), df.columns[2] if len(df.columns) > 2 else df.columns[0])
        branch_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['비고', '기타', '지사', '지역', '구분', '사무소', 'branch', 'region', 'remark'])), None)

        df_clean = df.copy()
        df_clean[status_col] = df_clean[status_col].fillna("").astype(str).str.strip()
        df_clean[reason_col] = (
            df_clean[reason_col].fillna("").astype(str)
            .str.replace('일광견뢰도 : 제논아크법', '일광견뢰도', regex=False)
            .str.replace('폼알데하이드 함유량=본원', '폼알데하이드', regex=False)
            .str.replace('납(Pb) 함유량=본원', '납(Pb) 함유량', regex=False)
            .str.strip()
            .replace("", "미기재")
        )
        df_clean[company_col] = df_clean[company_col].fillna("").astype(str).str.strip().replace("", "미기재")

        if branch_col:
            branch_prefix = df_clean[branch_col].fillna("").astype(str).str.strip().str[:2]
        else:
            branch_prefix = pd.Series("", index=df_clean.index)

        mask_shanghai = branch_prefix == '상해'
        mask_yiwu = branch_prefix == '이우'
        mask_shenzhen = branch_prefix == '심천'
        mask_partners = ~(mask_shanghai | mask_yiwu | mask_shenzhen)

        df_total = df_clean
        df_shanghai = df_clean[mask_shanghai]
        df_yiwu = df_clean[mask_yiwu]
        df_shenzhen = df_clean[mask_shenzhen]
        df_partners = df_clean[mask_partners]

        def get_fail_df(target_df):
            if target_df.empty:
                return target_df
            m = target_df[status_col].apply(is_fail_status)
            return target_df[m].copy()

        all_fail_df = get_fail_df(df_clean)
        if not all_fail_df.empty:
            existing_keys = set(st.session_state["guide_sheet_df"]["시험항목"].astype(str).str.strip())
            new_rows = []
            for item in all_fail_df[reason_col].dropna().unique():
                item_str = str(item).strip()
                if item_str and item_str not in ['nan', '미기재'] and item_str not in existing_keys:
                    g_default = get_guide_lookup(guide_records_snapshot, item_str)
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
                guide_records_snapshot = st.session_state["guide_sheet_df"].to_dict("records")

        with tab1:
            render_qa_dashboard(df_total, get_fail_df(df_total), reason_col, company_col, "tab_total", "다이소 TOTAL", guide_records_snapshot, status_col=status_col)
        with tab2:
            render_qa_dashboard(df_shanghai, get_fail_df(df_shanghai), reason_col, company_col, "tab_shanghai", "다이소(상해)", guide_records_snapshot, status_col=status_col)
        with tab3:
            render_qa_dashboard(df_yiwu, get_fail_df(df_yiwu), reason_col, company_col, "tab_yiwu", "다이소(이우)", guide_records_snapshot, status_col=status_col)
        with tab4:
            render_qa_dashboard(df_shenzhen, get_fail_df(df_shenzhen), reason_col, company_col, "tab_shenzhen", "다이소(심천)", guide_records_snapshot, status_col=status_col)
        with tab5:
            render_qa_dashboard(df_partners, get_fail_df(df_partners), reason_col, company_col, "tab_partners", "다이소 협력사", guide_records_snapshot, status_col=status_col)
        with tab6:
            st.markdown("#### 📂 엑셀 원본 전체 데이터")
            st.dataframe(df, use_container_width=True, height=700)

    except Exception as e:
        st.error(f"데이터 처리 중 오류가 발생했습니다: {e}")
else:
    admin_img1 = next((p for p in ["다이소 관리자 화면.png", "다이소 관리자 화면.jpg"] if os.path.exists(p)), None)
    admin_img2 = next((p for p in ["다이소 관리자 화면2.png", "다이소 관리자 화면2.jpg"] if os.path.exists(p)), None)
    for t in [tab1, tab2, tab3, tab4, tab5, tab6]:
        with t:
            st.info("👈 좌측 상단의 사이드바를 열어 다이소 품질 관리 엑셀 파일을 업로드해 주세요.")
            if admin_img1 or admin_img2:
                _, col_img1, col_img2, _ = st.columns([0.3, 1.2, 1.2, 0.3], gap="medium")
                with col_img1:
                    if admin_img1:
                        with st.container(border=True):
                            st.image(admin_img1, use_container_width=True)
                with col_img2:
                    if admin_img2:
                        with st.container(border=True):
                            st.image(admin_img2, use_container_width=True)

# TAB 7: 주요불합격 항목별 품질 개선 가이드
def clear_guide_widget_keys():
    for k in list(st.session_state.keys()):
        if k.startswith("guide_item_") or k.startswith("guide_cause_") or k.startswith("guide_action_"):
            del st.session_state[k]

with tab7:
    st.markdown("### 🛠️ 주요불합격 항목별 품질 개선 가이드 (마스터 시트)")
    st.markdown(
        '<div style="background:#1E293B; border:1px solid #334155; border-left:5px solid #10B981; padding:12px 18px; border-radius:8px; margin-bottom:18px; font-size:14px; color:#E2E8F0;">'
        '💡 각 항목의 입력란이 <strong>약 6줄 분량·기존 대비 약 4배 세로 높이</strong>로 넓어졌습니다. <code>Enter</code>로 줄바꿈하며 내용을 길게 작성·수정할 수 있습니다.<br>'
        '수정 후 <strong>[✅ 시트 변경사항 적용하기]</strong>를 누르면 <strong>1~5번 대시보드 및 모든 다운로드 보고서에 즉시 반영</strong>되며, <strong>[📊 표 전체 엑셀 다운로드 (.xlsx)]</strong>로 전체 내용을 내려받을 수 있습니다.'
        '</div>',
        unsafe_allow_html=True
    )

    top_c1, top_c2, top_c3, top_c4 = st.columns([1.2, 1.3, 1.2, 1.3])
    with top_c1:
        apply_clicked = st.button("✅ 시트 변경사항 적용하기", type="primary", use_container_width=True, key="btn_apply_top")
    with top_c2:
        excel_buf = BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            st.session_state["guide_sheet_df"].to_excel(writer, index=False, sheet_name="품질개선가이드")
        excel_buf.seek(0)
        st.download_button(
            label="📊 표 전체 엑셀 다운로드 (.xlsx)",
            data=excel_buf.getvalue(),
            file_name=f"FITI_품질개선가이드_전체_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="btn_xlsx_top"
        )
    with top_c3:
        if st.button("➕ 새 항목 행 추가", use_container_width=True, key="btn_add_row"):
            st.session_state["guide_sheet_df"] = pd.concat(
                [st.session_state["guide_sheet_df"], pd.DataFrame([{"시험항목": "", "주요 원인": "", "개선 대책": ""}])],
                ignore_index=True
            )
            clear_guide_widget_keys()
            st.rerun()
    with top_c4:
        csv_guide = st.session_state["guide_sheet_df"].to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="📥 CSV 백업 (.csv)",
            data=csv_guide,
            file_name=f"FITI_품질개선가이드_마스터시트_{datetime.now().strftime('%Y%m%d')}.csv",
            mime="text/csv",
            use_container_width=True,
            key="btn_csv_top"
        )

    st.markdown("<br>", unsafe_allow_html=True)

    updated_rows = []
    df_curr = st.session_state["guide_sheet_df"].reset_index(drop=True)

    for idx, row in df_curr.iterrows():
        st.markdown(f'<div class="guide-row-card"><span class="guide-row-badge">항목 #{idx + 1}</span>', unsafe_allow_html=True)
        col_item, col_cause, col_action, col_del = st.columns([1.0, 2.2, 2.8, 0.5])

        with col_item:
            val_item = st.text_area("시험항목명", value=str(row.get("시험항목", "")), height=155, key=f"guide_item_{idx}")
        with col_cause:
            val_cause = st.text_area("주요 발생 원인 (최대 6줄 입력 가능)", value=str(row.get("주요 원인", "")), height=155, key=f"guide_cause_{idx}")
        with col_action:
            val_action = st.text_area("현장 공정 개선 대책 (CAPA, 최대 6줄 입력 가능)", value=str(row.get("개선 대책", "")), height=155, key=f"guide_action_{idx}")
        with col_del:
            st.markdown("<div style='height:45px;'></div>", unsafe_allow_html=True)
            del_clicked = st.button("🗑️", help="이 행 삭제", key=f"guide_del_{idx}")

        st.markdown('</div>', unsafe_allow_html=True)

        if del_clicked:
            st.session_state["guide_sheet_df"] = df_curr.drop(index=idx).reset_index(drop=True)
            clear_guide_widget_keys()
            st.rerun()

        updated_rows.append({
            "시험항목": val_item,
            "주요 원인": val_cause,
            "개선 대책": val_action
        })

    if apply_clicked:
        cleaned_df = pd.DataFrame(updated_rows)
        cleaned_df["시험항목"] = cleaned_df["시험항목"].astype(str).str.strip()
        cleaned_df = cleaned_df[cleaned_df["시험항목"] != ""].reset_index(drop=True)
        st.session_state["guide_sheet_df"] = cleaned_df
        clear_guide_widget_keys()
        st.success("변경된 품질 개선 가이드가 1~5번 대시보드 및 모든 다운로드 보고서에 즉시 반영되었습니다!")
        st.rerun()
