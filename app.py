import os
import pickle
import joblib
import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go

# ---------------------------------------------------------
# 0. 지정된 5가지 RGB 컬러 팔레트
# ---------------------------------------------------------
COLOR_GREEN = "rgb(93, 134, 108)"    # 주 강조, 텍스트, 한반도 윤곽선, 기본 말풍선
COLOR_TAN   = "rgb(194, 166, 140)"   # 테두리, 보조 요소, 비선택 지역 점
COLOR_BEIGE = "rgb(230, 216, 195)"   # 카드 배경, 한반도 육지 일러스트 색
COLOR_IVORY = "rgb(245, 245, 240)"   # 메인 페이지 배경, 말풍선 텍스트
COLOR_BLUE  = "rgb(115, 165, 202)"   # 바다 배경, 선택된 말풍선 하이라이트

# ---------------------------------------------------------
# 1. 페이지 설정 및 5색 전용 스타일
# ---------------------------------------------------------
st.set_page_config(
    page_title="한반도 AI 추천 촬영지 말풍선 지도",
    page_icon="🎬",
    layout="wide"
)

st.markdown(f"""
<style>
    .stApp {{
        background-color: {COLOR_IVORY};
        color: {COLOR_GREEN};
    }}
    section[data-testid="stSidebar"] {{
        background-color: {COLOR_BEIGE};
        border-right: 2px solid {COLOR_TAN};
    }}
    section[data-testid="stSidebar"] * {{
        color: {COLOR_GREEN} !important;
    }}
    h1, h2, h3, h4, p, label, span, div {{
        color: {COLOR_GREEN};
    }}
    .info-card {{
        background-color: {COLOR_BEIGE};
        border: 2px solid {COLOR_TAN};
        border-radius: 16px;
        padding: 22px;
        margin-top: 8px;
    }}
    .info-badge {{
        display: inline-block;
        background-color: {COLOR_GREEN};
        color: {COLOR_IVORY} !important;
        padding: 5px 12px;
        border-radius: 999px;
        font-size: 0.82rem;
        font-weight: 700;
        margin-bottom: 10px;
    }}
    .info-title {{
        font-size: 1.5rem;
        font-weight: 800;
        color: {COLOR_GREEN};
        border-bottom: 2px solid {COLOR_TAN};
        padding-bottom: 10px;
        margin-bottom: 14px;
    }}
    .info-row {{
        background-color: {COLOR_IVORY};
        border: 1px solid {COLOR_TAN};
        border-radius: 10px;
        padding: 11px 14px;
        margin-bottom: 9px;
        font-size: 0.96rem;
    }}
    .blue-accent {{
        color: {COLOR_BLUE} !important;
        font-weight: 800;
    }}
</style>
""", unsafe_allow_html=True)


# ---------------------------------------------------------
# 2. 모델 파일 로드 함수 (Orange3 .pkcls 및 Scikit-learn .pkl 지원)
# ---------------------------------------------------------
@st.cache_resource
def load_ml_model(uploaded_file):
    if uploaded_file is not None:
        try:
            uploaded_file.seek(0)
            model = pickle.load(uploaded_file)
            return model, f"모델 로드 완료 ({type(model).__name__})"
        except Exception:
            try:
                uploaded_file.seek(0)
                model = joblib.load(uploaded_file)
                return model, f"모델(Joblib) 로드 완료 ({type(model).__name__})"
            except Exception as e:
                return None, f"모델 로드 실패: {e}"

    for local_file in ["model.pkcls", "model.pkl"]:
        if os.path.exists(local_file):
            try:
                with open(local_file, "rb") as f:
                    model = pickle.load(f)
                return model, f"로컬 모델({local_file}) 자동 로드 완료"
            except Exception:
                pass

    return None, "시트 내 Neural Network 예측값 연동 중 (모델 파일 업로드 가능)"


# ---------------------------------------------------------
# 3. 실제 Orange3 예측 엑셀 데이터 로드 및 좌표 매핑
# ---------------------------------------------------------
@st.cache_data
def load_shooting_locations():
    # 첨부된 실제 시트(data) 기준 12개 명소 데이터 및 좌표 매핑
    coord_lookup = {
        "북촌 백인제가옥 일대": (37.5824, 126.9849, "서울특별시 종로구 북촌로7길 16"),
        "문화비축기지 T6": (37.5714, 126.8932, "서울특별시 마포구 증산로 87"),
        "선녀바위 해수욕장": (37.4368, 126.3785, "인천광역시 중구 을왕동 678-188"),
        "헤이리 예술마을 갈대광장": (37.7895, 126.6987, "경기도 파주시 탄현면 헤이리마을길 70-21"),
        "안반데기 운유길": (37.6241, 128.7389, "강원특별자치도 강릉시 왕산면 안반데기길 428"),
        "구곡폭포 자작나무숲길": (37.7912, 127.6045, "강원특별자치도 춘천시 남산면 강촌구곡길 254"),
        "만천하 스카이워크 전망대": (36.9632, 128.3441, "충청북도 단양군 적성면 옷바위길 10"),
        "신두리 해안사구": (36.8354, 126.1882, "충청남도 태안군 원북면 신두해변길 201-54"),
        "팔복예술공장 폐철길": (35.8471, 127.1084, "전북특별자치도 전주시 덕진구 구렛들1길 46"),
        "순천만 습지 갈대밭 데크": (34.8856, 127.5094, "전라남도 순천시 순천만길 513-25"),
        "흰여울문화마을 해안터널": (35.0789, 129.0445, "부산광역시 영도구 영선동4가 605-3"),
        "용머리해안 퇴적암 지대": (33.2317, 126.3147, "제주특별자치도 서귀포시 안덕면 사계리 112-3")
    }

    excel_path = "제목 없는 스프레드시트.xlsx"
    if os.path.exists(excel_path):
        xls = pd.ExcelFile(excel_path)
        target_sheet = "data" if "data" in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(excel_path, sheet_name=target_sheet)
    else:
        df = pd.DataFrame([
            ["68점", "북촌 백인제가옥 일대", "서울 종로구", "전통가옥/골목", "고즈넉한, 사극, 한옥", "평일 오전 07:00~09:00", "80점", "수도권"],
            ["91점", "문화비축기지 T6", "서울 마포구", "복합문화/폐산업", "인더스트리얼, SF, 뮤비", "화~목요일 오후 14:00~17:00", "80점", "수도권"],
            ["84점", "선녀바위 해수욕장", "인천 중구", "해변/기암괴석", "몽환적, 노을, 드라마", "10~11월 일몰 1시간 전", "80점", "수도권"],
            ["80점", "헤이리 예술마을 갈대광장", "경기 파주시", "야외광장/건축", "모던, 갤러리, 브이로그", "평일 오전 10:00~12:00", "80점", "수도권"],
            ["94점", "안반데기 운유길", "강원 강릉시", "고원/능선", "광활한, 새벽운해, 다큐", "5~6월 일출 직후", "94점", "강원권"],
            ["88점", "구곡폭포 자작나무숲길", "강원 춘천시", "산림/계곡", "청량한, 힐링, 광고", "6월·9월 평일 오전", "94점", "강원권"],
            ["74점", "만천하 스카이워크 전망대", "충북 단양군", "전망/강변", "파노라마, 액티비티, 드론", "3~4월 평일 개장 직후", "92점", "충청권"],
            ["92점", "신두리 해안사구", "충남 태안군", "사막/초원", "이국적, 황량한, 영화", "4~5월 평일 오후", "92점", "충청권"],
            ["86점", "팔복예술공장 폐철길", "전북 전주시", "폐공장/철도", "레트로, 빈티지, 독립영화", "평일 오전 09:00~11:00", "86점", "전라권"],
            ["71점", "순천만 습지 갈대밭 데크", "전남 순천시", "습지/자연", "서정적, 가을감성, 뮤비", "11월 평일 이른 아침", "86점", "전라권"],
            ["69점", "흰여울문화마을 해안터널", "부산 영도구", "해안절벽/골목", "감성적, 바다뷰, 로맨스", "평일 오전 08:00~10:00", "69점", "경상권"],
            ["76점", "용머리해안 퇴적암 지대", "제주 서귀포시", "해안절벽/지질", "웅장한, 판타지, 화보", "물때(간조) 확인 후 평일 오전", "76점", "제주권"]
        ], columns=[
            "촬영 쾌적도 (100점)", "명소명", "지역(시군구)", "장소 타입",
            "촬영 분위기 태그", "추천 촬영 시기·시간대", "Neural Network", "권역"
        ])

    df["위도"] = df["명소명"].map(lambda x: coord_lookup.get(x, (36.5, 127.8, ""))[0])
    df["경도"] = df["명소명"].map(lambda x: coord_lookup.get(x, (36.5, 127.8, ""))[1])
    df["상세위치"] = df.apply(
        lambda r: coord_lookup.get(r["명소명"], (0, 0, r["지역(시군구)"]))[2] or r["지역(시군구)"],
        axis=1
    )

    df["실제점수"] = df["촬영 쾌적도 (100점)"].astype(str).str.replace("점", "", regex=False).astype(float)
    df["NN예측점수"] = df["Neural Network"].astype(str).str.replace("점", "", regex=False).astype(float)
    df["평점"] = (3.5 + (df["NN예측점수"] / 100.0) * 1.5).round(1)

    return df


# ---------------------------------------------------------
# 4. 대한민국 전국 지도 그림 배경 + 말풍선 촬영지 마커 생성
# ---------------------------------------------------------
def build_korea_bubble_map(all_df: pd.DataFrame, filtered_df: pd.DataFrame, selected_place: str):
    """
    지정된 5가지 RGB 색상만으로 대한민국 한반도·제주도 지도 그림 배경을 그리고,
    한반도 지도 위에 말풍선 형태의 클릭 가능한 촬영지 마커를 배치합니다.
    """
    # 한반도(남한 본토) 일러스트 윤곽 좌표
    korea_lon = [
        126.15, 126.55, 127.05, 127.65, 128.35, 128.88, 129.18, 129.45, 129.60,
        129.45, 129.22, 128.92, 128.55, 128.10, 127.65, 127.15, 126.50, 126.12,
        126.32, 126.48, 126.10, 126.25, 126.58, 126.32, 126.15
    ]
    korea_lat = [
        37.75, 37.95, 38.25, 38.30, 38.55, 38.10, 37.65, 37.10, 36.10,
        35.48, 35.08, 34.92, 34.82, 34.72, 34.62, 34.52, 34.42, 34.70,
        35.35, 35.95, 36.60, 37.10, 37.45, 37.65, 37.75
    ]

    # 제주도 일러스트 윤곽 좌표
    jeju_lon = [126.16, 126.55, 126.94, 126.86, 126.45, 126.16, 126.16]
    jeju_lat = [33.32, 33.52, 33.48, 33.26, 33.20, 33.26, 33.32]

    fig = go.Figure()

    # 1) 대한민국 본토 지도 그림 (베이지 육지 + 세이지 그린 해안선)
    fig.add_trace(go.Scatter(
        x=korea_lon,
        y=korea_lat,
        fill="toself",
        fillcolor=COLOR_BEIGE,
        line=dict(color=COLOR_GREEN, width=3.5),
        mode="lines",
        hoverinfo="skip",
        showlegend=False
    ))

    # 2) 제주도 지도 그림
    fig.add_trace(go.Scatter(
        x=jeju_lon,
        y=jeju_lat,
        fill="toself",
        fillcolor=COLOR_BEIGE,
        line=dict(color=COLOR_GREEN, width=3.5),
        mode="lines",
        hoverinfo="skip",
        showlegend=False
    ))

    # 3) 선택되지 않은 권역의 촬영지 (지도 위 보조 위치 표시)
    other_df = all_df[~all_df["명소명"].isin(filtered_df["명소명"])]
    if not other_df.empty:
        fig.add_trace(go.Scatter(
            x=other_df["경도"],
            y=other_df["위도"],
            mode="markers",
            marker=dict(size=10, color=COLOR_TAN, line=dict(color=COLOR_IVORY, width=1.5)),
            text=other_df["명소명"],
            hovertemplate="<b>%{text}</b> (타 권역)<extra></extra>",
            name="기타 권역 촬영지"
        ))

    # 4) 클릭 가능한 촬영지 핀 마커
    pin_colors = [
        COLOR_BLUE if name == selected_place else COLOR_GREEN
        for name in filtered_df["명소명"]
    ]
    pin_sizes = [
        22 if name == selected_place else 15
        for name in filtered_df["명소명"]
    ]

    fig.add_trace(go.Scatter(
        x=filtered_df["경도"],
        y=filtered_df["위도"],
        mode="markers",
        marker=dict(
            size=pin_sizes,
            color=pin_colors,
            symbol="circle",
            line=dict(color=COLOR_IVORY, width=2.5)
        ),
        customdata=filtered_df["명소명"],
        text=filtered_df["명소명"],
        hovertemplate="<b>💬 %{text}</b><br>클릭하면 상세 정보를 볼 수 있습니다<extra></extra>",
        name="추천 촬영지 (말풍선 클릭)"
    ))

    # 5) 한반도 지도 위 말풍선(Speech Bubble) 주석 추가
    # 겹침 방지를 위한 명소별 말풍선 오프셋 미세 조정
    offset_map = {
        "북촌 백인제가옥 일대": (0, 28),
        "문화비축기지 T6": (-48, -26),
        "선녀바위 해수욕장": (-55, 16),
        "헤이리 예술마을 갈대광장": (45, 24),
        "안반데기 운유길": (35, 22),
        "구곡폭포 자작나무숲길": (15, 28),
        "만천하 스카이워크 전망대": (42, 22),
        "신두리 해안사구": (-52, 18),
        "팔복예술공장 폐철길": (-38, 24),
        "순천만 습지 갈대밭 데크": (-30, -28),
        "흰여울문화마을 해안터널": (38, -24),
        "용머리해안 퇴적암 지대": (45, 22)
    }

    for _, row in filtered_df.iterrows():
        place_name = row["명소명"]
        is_selected = (place_name == selected_place)
        ax, ay = offset_map.get(place_name, (0, 26))

        fig.add_annotation(
            x=row["경도"],
            y=row["위도"],
            text=f"💬 {place_name}",
            showarrow=True,
            arrowhead=2,
            arrowsize=1,
            arrowwidth=2,
            arrowcolor=COLOR_BLUE if is_selected else COLOR_GREEN,
            ax=ax,
            ay=-ay if ay > 0 else abs(ay),
            bgcolor=COLOR_BLUE if is_selected else COLOR_GREEN,
            bordercolor=COLOR_IVORY,
            borderwidth=2,
            borderpad=5,
            font=dict(
                color=COLOR_IVORY,
                size=11 if not is_selected else 12,
                family="Pretendard, sans-serif"
            ),
            captureevents=True
        )

    fig.update_layout(
        plot_bgcolor=COLOR_BLUE,
        paper_bgcolor=COLOR_BEIGE,
        margin=dict(l=10, r=10, t=10, b=10),
        height=600,
        clickmode="event+select",
        showlegend=True,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=0.02,
            xanchor="left",
            x=0.02,
            bgcolor=COLOR_IVORY,
            bordercolor=COLOR_TAN,
            borderwidth=1.5,
            font=dict(color=COLOR_GREEN)
        ),
        xaxis=dict(
            range=[125.3, 130.4],
            showgrid=True,
            gridcolor=COLOR_IVORY,
            zeroline=False,
            showticklabels=False,
            fixedrange=True
        ),
        yaxis=dict(
            range=[32.8, 38.9],
            showgrid=True,
            gridcolor=COLOR_IVORY,
            zeroline=False,
            showticklabels=False,
            scaleanchor="x",
            scaleratio=1.22,
            fixedrange=True
        )
    )
    return fig


# ---------------------------------------------------------
# 5. 사이드바: 1) 모델 파일 로드 & 2) 권역/시도 선택
# ---------------------------------------------------------
st.sidebar.title("🎬 촬영지 추천 시스템")
st.sidebar.subheader("1) AI 모델 파일 로드")
uploaded_model = st.sidebar.file_uploader(
    "Orange3(.pkcls) 또는 Scikit-learn(.pkl) 모델 선택",
    type=["pkcls", "pkl", "joblib"]
)
model, model_status = load_ml_model(uploaded_model)
st.sidebar.markdown(f"**모델 상태:** {model_status}")

df = load_shooting_locations()

# 업로드된 모델이 있을 경우 실제 예측 수행
if model is not None:
    try:
        preds = model.predict(df[["실제점수"]].values)
        if isinstance(preds, tuple):
            preds = preds[0]
        df["NN예측점수"] = np.round(np.array(preds, dtype=float), 1)
    except Exception:
        pass

st.sidebar.markdown("---")
st.sidebar.subheader("2) 권역 / 지역 선택")
region_options = ["전국 전체"] + sorted(df["권역"].unique().tolist())
selected_region = st.sidebar.selectbox("탐색할 권역을 선택하세요", region_options)

if selected_region == "전국 전체":
    filtered_df = df.copy()
else:
    filtered_df = df[df["권역"] == selected_region].copy()

if "selected_place" not in st.session_state or st.session_state.selected_place not in filtered_df["명소명"].values:
    st.session_state.selected_place = filtered_df.iloc[0]["명소명"]

# ---------------------------------------------------------
# 6. 메인 화면: 한반도 말풍선 지도 & 촬영지 상세 정보
# ---------------------------------------------------------
st.title("🗺️ 대한민국 추천 촬영지 말풍선 지도")
st.markdown("한반도 지도 위의 **촬영지 말풍선(또는 핀)을 클릭**하면 오른쪽에서 상세 촬영 정보를 확인할 수 있습니다.")

col_map, col_detail = st.columns([1.35, 1.0], gap="large")

with col_map:
    st.subheader(f"📍 {selected_region} 추천 촬영지 ({len(filtered_df)}곳)")
    fig = build_korea_bubble_map(df, filtered_df, st.session_state.selected_place)

    chart_event = st.plotly_chart(
        fig,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key=f"korea_bubble_map_{selected_region}"
    )

    if chart_event and chart_event.get("selection") and chart_event["selection"].get("points"):
        pt = chart_event["selection"]["points"][0]
        clicked_name = pt.get("customdata") or pt.get("text")
        if clicked_name and clicked_name in filtered_df["명소명"].values:
            if st.session_state.selected_place != clicked_name:
                st.session_state.selected_place = clicked_name
                st.rerun()

with col_detail:
    st.subheader("🎥 촬영지 상세 정보")

    # 말풍선 클릭과 동기화되는 선택 버튼 (클릭 편의성 보조)
    selected_radio = st.selectbox(
        "또는 목록에서 촬영지 바로 선택:",
        filtered_df["명소명"].tolist(),
        index=filtered_df["명소명"].tolist().index(st.session_state.selected_place)
    )
    if selected_radio != st.session_state.selected_place:
        st.session_state.selected_place = selected_radio
        st.rerun()

    target = filtered_df[filtered_df["명소명"] == st.session_state.selected_place].iloc[0]

    st.markdown(f"""
    <div class="info-card">
        <span class="info-badge">{target['권역']} · Neural Network 추천 명소</span>
        <div class="info-title">💬 {target['명소명']}</div>
        <div class="info-row"><strong>📌 장소명:</strong> {target['명소명']}</div>
        <div class="info-row"><strong>🏷️ 장소 타입:</strong> {target['장소 타입']}</div>
        <div class="info-row"><strong>🗺️ 위치:</strong> {target['상세위치']} ({target['지역(시군구)']})</div>
        <div class="info-row"><strong>⭐ 평점:</strong> <span class="blue-accent">{target['평점']} / 5.0점</span> (NN 예측 적합도: <span class="blue-accent">{int(target['NN예측점수'])}점</span> / 실제 {int(target['실제점수'])}점)</div>
        <div class="info-row"><strong>🕒 촬영 가능 시간대:</strong> {target['추천 촬영 시기·시간대']}</div>
        <div class="info-row"><strong>🎨 분위기 태그:</strong> #{target['촬영 분위기 태그'].replace(', ', ' #')}</div>
    </div>
    """, unsafe_allow_html=True)
