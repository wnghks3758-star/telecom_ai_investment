import streamlit as st
import pandas as pd
from streamlit_echarts import st_echarts, JsCode
import json
import re

# --- 1. 페이지 스타일 및 안전한 독립 세션 상태 초기화 ---
st.set_page_config(page_title="AI 투자 현황", layout="wide")

if 'active_company' not in st.session_state: st.session_state.active_company = '전체'
if 'active_area' not in st.session_state: st.session_state.active_area = '전체'
if 'active_method' not in st.session_state: st.session_state.active_method = '전체'
if 'last_click_ts' not in st.session_state: st.session_state.last_click_ts = 0

st.markdown("""
    <style>
    .popup-card { background-color: #FFFFFF; padding: 30px; border-radius: 16px; border: 1px solid #E2E8F0; box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.05); margin-top: 20px; }
    .vertical-timeline { position: relative; padding-left: 30px; margin: 20px 0; border-left: 3px solid #E2E8F0; }
    .timeline-node { position: relative; margin-bottom: 25px; }
    .timeline-node::before {
        content: ''; position: absolute; left: -37px; top: 4px; width: 12px; height: 12px;
        background-color: #8B5CF6; border: 3px solid #FFFFFF; border-radius: 50%; box-shadow: 0 0 0 3px #F3E8FF;
    }
    .timeline-node.last::before { background-color: #10B981; box-shadow: 0 0 0 3px #D1FAE5; } 
    .timeline-time { font-size: 13px; font-weight: 700; color: #64748B; margin-bottom: 3px; text-transform: uppercase; }
    .timeline-text { font-size: 15px; color: #1E293B; line-height: 1.5; font-weight: 500; }
    .metric-card { background-color: #F8FAFC; padding: 20px; border-radius: 12px; border: 1px solid #E2E8F0; text-align: center;}
    .metric-title { font-size: 14px; color: #64748B; font-weight: 600; margin-bottom: 5px; }
    .metric-value { font-size: 28px; color: #0F172A; font-weight: 800; }
    </style>
""", unsafe_allow_html=True)

st.title("🎯 통신사 AI 투자 전략 대시보드")
st.caption("거시적인 전략 지형도부터 개별 프로젝트의 세부 진행 이력까지 한눈에 파악할 수 있는 종합 리포트입니다.")

# 💡 [에러 해결] 캐싱 오류를 막기 위해 상수와 함수를 전역 스코프로 분리했습니다.
TIMELINE_AXIS = ["'23. 1Q'", "'23. 2Q'", "'23. 3Q'", "'23. 4Q'", "'24. 1Q'", "'24. 2Q'", "'24. 3Q'", "'24. 4Q'", "'25. 1Q'", "'25. 2Q'", "'25. 3Q'", "'25. 4Q'", "'26. 1Q'", "'26. 2Q'", "'26. 3Q'", "'26. 4Q'"]

def get_axis_idx(q_str):
    q_str = str(q_str).strip()
    if q_str == '진행 중' or pd.isna(q_str): return len(TIMELINE_AXIS) - 1
    if q_str in TIMELINE_AXIS: return TIMELINE_AXIS.index(q_str)
    cleaned = q_str.replace(" ", "")
    for idx, axis in enumerate(TIMELINE_AXIS):
        if axis.replace(" ", "").replace("'", "") in cleaned: return idx
    return -1 # 매칭 실패 시 -1 반환

# --- 2. 데이터 처리 및 인덱싱 매핑 ---
@st.cache_data
def load_echarts_data():
    try:
        df = pd.read_excel('data/SKT_AI_투자현황_정제본.xlsx')
    except FileNotFoundError:
        st.warning("📂 데이터 파일을 찾을 수 없어 임시 데이터를 생성합니다.")
        data = {
            '기업명': ['SK텔레콤']*6,
            '핵심 투자 건명': ['글로벌 텔코 얼라이언스', '앤스로픽 지분 투자', '올거나이즈 지분 투자', '임프리에드 파트너십', '사피온 분사 및 합병', 'A.X LLM 고도화'],
            '투자 영역': ['AI 인프라 (AIDC/GPU 등)', 'AI 서비스 및 기술 (LLM/솔루션)', 'AI 서비스 및 기술 (LLM/솔루션)', '버티컬 AI', 'AI 반도체', 'AI 서비스 및 기술 (LLM/솔루션)'],
            '투자 방식': ['전략적 제휴', '지분 투자', '지분 투자', '전략적 제휴', 'M&A 및 분사', '자체 개발'],
            '시작 분기': ["'23. 3Q'", "'23. 3Q'", "'23. 4Q'", "'24. 1Q'", "'23. 4Q'", "'23. 2Q'"],
            '종료(예정) 분기': ['진행 중', "'24. 1Q'", "'24. 2Q'", '진행 중', "'24. 3Q'", '진행 중'],
            '구체적 내용 및 투자 규모': ['글로벌 통신사 연합 구축\n텔코 특화 LLM 공동 개발', '1억 달러 규모 지분 투자\n다국어 LLM 협력', '기업용 AI 솔루션 협력', '의료/바이오 AI 협력', '자회사 분사 후 리벨리온과 합병', '자체 파운데이션 모델 학습'],
            '1차 출처': ['https://example.com'],
            '진행 이력 타임라인': [
                '[{"date": "23.3Q", "title": "GTAA 출범", "type": "계획", "status": "완료", "detail": "서울에서 4개사 MOU 체결", "url": "#"}, {"date": "24.2Q", "title": "합작법인 설립 합의", "type": "실행", "status": "진행 중", "detail": "동등 지분 출자 합의", "url": "#"}]',
                '[{"date": "23.3Q", "title": "1억 달러 투자 발표", "type": "성과", "status": "완료", "detail": "앤스로픽 전략적 투자 유치", "url": "#"}]',
                '[]', '[]', '[]', '[]'
            ]
        }
        df = pd.DataFrame(data)

    area_mapping = {'A': 'AI 인프라 (AIDC/GPU 등)', 'B': 'AI 서비스 및 기술 (LLM/솔루션)', 'C': '인적 자본 (R&D/인재)', 'D': '데이터 및 거버넌스'}
    col_area = '투자 영역 (A~D 중 1)' if '투자 영역 (A~D 중 1)' in df.columns else '투자 영역'
    if col_area in df.columns:
        df[col_area] = df[col_area].astype(str).str.strip().map(area_mapping).fillna(df[col_area])

    df['start_idx'] = df['시작 분기'].apply(lambda x: max(0, get_axis_idx(x))) 
    df['end_idx'] = df['종료(예정) 분기'].apply(lambda x: max(0, get_axis_idx(x)))
    df['duration'] = df['end_idx'] - df['start_idx'] + 0.8  
    
    # 💡 [에러 해결] 이제 df만 깔끔하게 반환하여 pickle 오류를 방지합니다.
    return df

df = load_echarts_data()

col_company = '기업명' if '기업명' in df.columns else df.columns[0]
col_area = '투자 영역 (A~D 중 1)' if '투자 영역 (A~D 중 1)' in df.columns else '투자 영역'
col_method = '투자 방식 (4가지 중 1)' if '투자 방식 (4가지 중 1)' in df.columns else '투자 방식'

company_opts = ['전체'] + list(df[col_company].dropna().unique())
area_opts = ['전체'] + list(df[col_area].dropna().unique())
method_opts = ['전체'] + list(df[col_method].dropna().unique())

# --- 3. 사이드바 다중 필터링 ---
st.sidebar.header("🔍 대시보드 필터")

if st.sidebar.button("🔄 선택 필터 초기화", use_container_width=True):
    st.session_state.active_company = '전체'
    st.session_state.active_area = '전체'
    st.session_state.active_method = '전체'
    st.rerun()

idx_comp = company_opts.index(st.session_state.active_company) if st.session_state.active_company in company_opts else 0
idx_area = area_opts.index(st.session_state.active_area) if st.session_state.active_area in area_opts else 0
idx_meth = method_opts.index(st.session_state.active_method) if st.session_state.active_method in method_opts else 0

sel_comp = st.sidebar.selectbox("🏢 기업 선택", company_opts, index=idx_comp)
sel_area = st.sidebar.selectbox("🎯 투자 영역 선택", area_opts, index=idx_area)
sel_meth = st.sidebar.selectbox("🛠️ 투자 방식 선택", method_opts, index=idx_meth)

if sel_comp != st.session_state.active_company or sel_area != st.session_state.active_area or sel_meth != st.session_state.active_method:
    st.session_state.active_company = sel_comp
    st.session_state.active_area = sel_area
    st.session_state.active_method = sel_meth
    st.rerun()

# --- 4. 최종 데이터 필터링 적용 ---
filtered_df = df.copy()
if st.session_state.active_company != '전체': 
    filtered_df = filtered_df[filtered_df[col_company] == st.session_state.active_company]
if st.session_state.active_area != '전체': 
    filtered_df = filtered_df[filtered_df[col_area] == st.session_state.active_area]
if st.session_state.active_method != '전체': 
    filtered_df = filtered_df[filtered_df[col_method] == st.session_state.active_method]

filtered_df['차트용_제목'] = filtered_df['핵심 투자 건명'].apply(lambda x: str(x)[:60] + '...' if len(str(x)) > 60 else str(x))

st.markdown("---")

# =====================================================================
# 1단계: Executive Summary
# =====================================================================
st.markdown("### 📊 1. Executive Summary")

if not filtered_df.empty:
    total_projects = len(filtered_df)
    ongoing_projects = len(filtered_df[filtered_df['종료(예정) 분기'] == '진행 중'])
    top_area = filtered_df[col_area].value_counts().index[0] if not filtered_df[col_area].empty else "데이터 없음"
    top_method = filtered_df[col_method].value_counts().index[0] if not filtered_df[col_method].empty else "데이터 없음"

    col1, col2 = st.columns([1.5, 1])
    with col1:
        st.info(f"""
        **핵심 시사점:** 현재 조회된 조건 기준으로 총 **{total_projects}건**의 AI 전략 투자가 집행되었으며, 
        주로 **[{top_area}]** 영역에 **[{top_method}]** 방식으로 자원이 집중되고 있습니다.
        """)
    with col2:
        m1, m2, m3 = st.columns(3)
        m1.markdown(f'<div class="metric-card"><div class="metric-title">총 프로젝트</div><div class="metric-value">{total_projects}건</div></div>', unsafe_allow_html=True)
        m2.markdown(f'<div class="metric-card"><div class="metric-title">진행 중</div><div class="metric-value">{ongoing_projects}건</div></div>', unsafe_allow_html=True)
        m3.markdown(f'<div class="metric-card"><div class="metric-title">주력 방식</div><div style="font-size: 18px; font-weight:800; color:#0F172A; margin-top:8px;">{top_method}</div></div>', unsafe_allow_html=True)

    if sel_comp == "SK텔레콤":
        st.markdown("<br>", unsafe_allow_html=True)
        st.info("""
            ### 🎯 SK텔레콤 AI 전략 로드맵
            ---

            #### 1. AI 인프라 슈퍼 하이웨이 (AI Infrastructure Superhighway)
            SKT는 전국 단위의 촘촘한 AI 인프라를 구축해 대한민국을 아시아·태평양 지역의 AI 허브로 만들겠다는 목표를 추진하고 있음

            * **핵심 3대 축:** AI 데이터센터(AIDC), 구독형 GPU 클라우드 서비스(GPUaaS), 에지 AI(Edge AI)
            * **단계별 인프라 확장:** 2024년 12월 서울 가산 AIDC 개소 및 GPUaaS 상용화를 시작으로, 향후 지역 거점(울산 등)에 100MW 이상의 하이퍼스케일 AIDC를 순차적으로 구축하고 장기적으로는 기가와트(GW)급으로 확장할 계획
            * **맞춤형 사업 모델 (MWC 2025 발표):** 인프라 수익화를 가속하기 위해 구독형 GPUaaS, 소규모 모듈러 AIDC, 보안이 중요한 기업을 위한 고객 전용(Dedicated) 온프레미스 AIDC, 하이퍼스케일 AIDC 등 4대 모델로 사업을 세분화하여 공략

            #### 2. AI 피라미드 2.0 전략 본격화 (B2B/B2C AI 수익화)
            기존에 발표했던 AI 피라미드 전략을 '수익 창출' 중심으로 업그레이드한 2.0 로드맵. AI 인프라(1층)에서 얻은 수익을 바탕으로 B2B와 B2C 영역으로 파이를 확장하는 계획임

            * **글로벌 B2C 에이전트 출시:** 가입자 890만 명을 돌파한 국내 대표 AI 개인비서 '에이닷(A.)'을 고도화함과 동시에, 차별화된 완결형 글로벌 AI 에이전트인 '에스터(Aster, A*)'를 연내 북미 시장에 정식 출시하여 글로벌 진출을 본격화
            * **B2B 시장 공략:** 기업 맞춤형 AI 에이전트와 데이터 사업에 집중하여 실질적인 수익을 창출할 계획
        

            #### 3. 국가 AI 주권 및 안보 (B2G / 국방)
            국가 단위의 초거대 AI 모델 개발 및 안보망 실증을 통해, 국가 차원의 **'소버린 AI(Sovereign AI)'** 역량을 확보하고 신뢰성 있는 레퍼런스를 구축
                
            * **독파모 프로젝트(A.X K1):** 국가 주도 초거대 AI 파운데이션 모델 개발 참여 및 국방망 적용 실증
            * **전략적 가치:** 공공/국방 시장 수주를 위한 압도적 신뢰도 확보 및 국가 안보 기술 기반의 AI 생태계 주도
                """)
        
            
# =====================================================================
# 2단계: 포트폴리오 매트릭스
# =====================================================================
st.markdown("<br>", unsafe_allow_html=True)
st.markdown("### 🗺️ 2. 포트폴리오 매트릭스 (투자 전략 지형도)")
st.caption("💡 **원(버블)을 클릭**하시면 해당 투자 영역 및 방식에 맞춰 대시보드 전체가 **자동 필터링**됩니다.")

if not filtered_df.empty:
    matrix_base_df = df.copy()
    if st.session_state.active_company != '전체':
        matrix_base_df = matrix_base_df[matrix_base_df[col_company] == st.session_state.active_company]
        
    matrix_df = matrix_base_df.groupby([col_area, col_method]).size().reset_index(name='count')
    areas = list(matrix_base_df[col_area].dropna().unique())
    methods = list(matrix_base_df[col_method].dropna().unique())
    
    scatter_data = []
    for _, row in matrix_df.iterrows():
        a_idx = areas.index(row[col_area])
        m_idx = methods.index(row[col_method])
        scatter_data.append([m_idx, a_idx, row['count'], row[col_area], row[col_method]])

    matrix_options = {
        "tooltip": {
            "position": "top",
            "formatter": JsCode("function (params) { return '<b>' + params.data[3] + '</b><br/>' + params.data[4] + ': ' + params.data[2] + '건 (클릭하여 필터링)'; }")
        },
        "grid": {"left": "25%", "right": "10%", "bottom": "15%", "top": "10%"},
        "xAxis": { "type": "category", "data": methods, "splitArea": {"show": True}, "axisLabel": {"fontWeight": "bold"} },
        "yAxis": { "type": "category", "data": areas, "splitArea": {"show": True}, "axisLabel": {"fontWeight": "bold"} },
        "series": [{
            "name": "집중도", "type": "scatter",
            "symbolSize": JsCode("function (val) { return val[2] * 20 + 10; }"),
            "data": scatter_data,
            "itemStyle": {"color": "#8B5CF6", "opacity": 0.8}
        }]
    }
    
    click_js = "function(params) { return {'area': params.data[3], 'method': params.data[4], 'ts': Date.now()}; }"
    
    clicked_matrix = st_echarts(
        options=matrix_options, 
        events={"click": click_js}, 
        height="350px", 
        key="matrix_chart_stable" 
    )

    if clicked_matrix and isinstance(clicked_matrix, dict):
        event_data = clicked_matrix.get('chart_event')
        if event_data and isinstance(event_data, dict):
            c_ts = event_data.get('ts', 0)
            if c_ts > st.session_state.last_click_ts:
                st.session_state.last_click_ts = c_ts
                c_area = event_data.get('area')
                c_method = event_data.get('method')
                
                if c_area in area_opts and c_method in method_opts:
                    if st.session_state.active_area == c_area and st.session_state.active_method == c_method:
                        st.session_state.active_area = '전체'
                        st.session_state.active_method = '전체'
                    else:
                        st.session_state.active_area = c_area
                        st.session_state.active_method = c_method
                    st.rerun()

# =====================================================================
# 3단계: 세부 탐색 (이벤트 기반 Bar 형태 타임라인)
# =====================================================================
st.markdown("<br>", unsafe_allow_html=True)
st.markdown("### ⏳ 3. 프로젝트별 시계열 타임라인 및 상세 이력")

if filtered_df.empty:
    st.warning("⚠️ 선택하신 필터 조건에 맞는 데이터가 없습니다.")
else:
    project_names = filtered_df['차트용_제목'].tolist()
    labels_clean = [a.replace("'", "") for a in TIMELINE_AXIS]
    
    dynamic_height = max(300, len(project_names) * 40)

    type_color_map = {
        "계획": "#3B82F6", # 파랑
        "실행": "#F97316", # 주황
        "성과": "#10B981", # 초록
        "기본": "#94A3B8"  # 회색
    }
    
    # 🔥 [추가] 색상 우선순위 (같은 분기에 겹칠 경우 더 진척된 상태의 색상을 대표로 표시)
    priority = {"기본": 0, "계획": 1, "실행": 2, "성과": 3}
    
    event_blocks_data = []
    # 💡 [핵심 해결] 겹치는 이벤트를 그룹화하기 위한 딕셔너리
    grouped_events = {}

    for y_idx, row in filtered_df.iterrows():
        p_name = row['차트용_제목']
        history_raw = row.get('진행 이력 타임라인')
        
        if pd.notna(history_raw) and str(history_raw).strip() != '':
            try:
                history_list = json.loads(str(history_raw))
                for item in history_list:
                    evt_date = item.get('date', '')
                    evt_type = item.get('type', '기본')
                    evt_title = item.get('title', item.get('event', '상태 업데이트'))
                    
                    x_idx = get_axis_idx(evt_date)
                    
                    if x_idx != -1:
                        key = (p_name, x_idx)
                        if key not in grouped_events:
                            grouped_events[key] = []
                        
                        # 해당 분기 리스트에 이벤트 추가
                        grouped_events[key].append({
                            "type": evt_type,
                            "title": evt_title,
                            "color": type_color_map.get(evt_type, type_color_map["기본"])
                        })
            except:
                pass

    # 💡 그룹화된 데이터를 ECharts 형식으로 변환
    for (p_name, x_idx), events in grouped_events.items():
        # 가장 우선순위가 높은(진척된) 타입을 찾아 블록의 대표 색상으로 지정
        best_type = max(events, key=lambda e: priority.get(e["type"], 0))["type"]
        
        event_blocks_data.append({
            "name": p_name,
            "value": [x_idx, p_name],
            "itemStyle": {"color": type_color_map.get(best_type, type_color_map["기본"])},
            "events_list": events # 🔥 툴팁에서 렌더링하기 위해 이벤트 배열 전체를 전달
        })

    options = {
        "tooltip": {
            "trigger": "item",
            # 텍스트가 길어지거나 이벤트가 여러 개일 때를 대비해 세로로 유연하게 늘어나도록 설정
            "extraCssText": "max-width: 280px; white-space: normal; line-height: 1.5; padding: 12px;", 
            "formatter": JsCode("""
                function (params) {
                    var html = '<div style="margin-bottom: 8px; padding-bottom: 6px; border-bottom: 1px solid rgba(255,255,255,0.2);"><b>' + params.name + '</b></div>';
                    
                    // 🔥 전달받은 이벤트 배열을 순회하며 위아래로 쌓아서 렌더링
                    var evs = params.data.events_list;
                    for (var i = 0; i < evs.length; i++) {
                        html += '<div style="display:flex; align-items:flex-start; margin-bottom: 8px;">' +
                                    '<span style="flex-shrink:0; display:inline-block; margin-top:4px; margin-right:6px; border-radius:3px; width:10px; height:10px; background-color:' + evs[i].color + ';"></span>' +
                                    '<span style="flex:1;">[' + evs[i].type + '] ' + evs[i].title + '</span>' +
                                '</div>';
                    }
                    return html;
                }
            """)
        },
        "grid": {"left": "1%", "right": "4%", "bottom": "8%", "top": "5%", "containLabel": True},
        "xAxis": {
            "type": "category", 
            "data": labels_clean,
            "splitLine": {"show": True, "lineStyle": {"color": "#E2E8F0", "type": "dashed"}},
            "axisTick": {"alignWithLabel": True}
        },
        "yAxis": {
            "type": "category", 
            "data": project_names, 
            "inverse": True, 
            "axisLabel": {"fontWeight": "bold", "color": "#1E293B", "fontSize": 13, "width": 300, "overflow": "truncate"}
        },
        "series": [{
            "type": "scatter",
            "symbol": "roundRect",
            "symbolSize": [50, 24], 
            "data": event_blocks_data
        }]
    }

    st.markdown(f"""
        <div style='display: flex; gap: 15px; justify-content: flex-end; margin-bottom: 5px; font-size: 13px; font-weight: 600; color: #475569;'>
            <span style='display:flex; align-items:center; gap:5px;'><div style='width:12px; height:12px; border-radius:3px; background-color:{type_color_map["계획"]};'></div>계획</span>
            <span style='display:flex; align-items:center; gap:5px;'><div style='width:12px; height:12px; border-radius:3px; background-color:{type_color_map["실행"]};'></div>실행</span>
            <span style='display:flex; align-items:center; gap:5px;'><div style='width:12px; height:12px; border-radius:3px; background-color:{type_color_map["성과"]};'></div>성과</span>
        </div>
    """, unsafe_allow_html=True)

    clicked_info = st_echarts(
        options=options, 
        events={"click": "function(params) { return params.name; }"}, 
        height=f"{dynamic_height}px", 
        key="echarts_event_blocks"
    )

    st.markdown("---")
    st.subheader("📋 세부 과제별 미시 경과 보고서")

    def get_clicked_name(evt):
        if not evt: return None
        if isinstance(evt, dict):
            for val in evt.values():
                if isinstance(val, str): return val
        if isinstance(evt, str):
            if "{" in evt and ":" in evt:
                import re
                match = re.search(r"'(?:[^']*)':\s*'(.*?)'", evt)
                if match: return match.group(1)
            return evt
        import re
        match = re.search(r"value=(?:'|\")([^'\"]+)(?:'|\")", str(evt))
        if match: return match.group(1)
        return str(evt)

    safe_clicked_name = get_clicked_name(clicked_info)
    valid_titles = filtered_df['차트용_제목'].tolist()

    if safe_clicked_name and (safe_clicked_name in valid_titles):
        selected_row = filtered_df[filtered_df['차트용_제목'] == safe_clicked_name].iloc[0]
        
        def get_col_val(row, *possible_keys):
            for k in possible_keys:
                if k in row: return row[k]
            return None

        area = get_col_val(selected_row, '투자 영역 (A~D 중 1)', '투자 영역') or "정보 없음"
        method = get_col_val(selected_row, '투자 방식 (4가지 중 1)', '투자 방식') or "정보 없음"
        details_raw = get_col_val(selected_row, '구체적 내용 및 투자 규모 (수치 위주, 모르면 \'확인 불가\')', '구체적 내용 및 투자 규모') or ""
        details = str(details_raw).replace('\n', '<br>')
        details = re.sub(r'\*\*(.*?)\*\*', r'<strong style="color:#0F172A; font-weight:700;">\1</strong>', details)

        raw_source = get_col_val(selected_row, '1차 출처 (문헌명 및 발표 연월 필수)', '1차 출처')
        links = [s.strip() for s in str(raw_source).split(',') if s.strip().startswith('http')]
        source_html = " | ".join([f"<a href='{url}' target='_blank' style='color:#8b5cf6; text-decoration:none; font-weight:bold;'>[🔗 원문 열기]</a>" for url in links]) if links else "내부 보고서 참조"

        history_raw = get_col_val(selected_row, '진행 이력 타임라인')
        timeline_html = ""
        
        if history_raw and pd.notna(history_raw):
            try:
                history_list = json.loads(str(history_raw))
                for idx, item in enumerate(history_list):
                    is_last = "last" if idx == len(history_list) - 1 else ""
                    date = item.get('date', '')
                    title = item.get('title', item.get('event', '상태 업데이트'))
                    status = item.get('status', '')
                    detail = item.get('detail', '')
                    url = item.get('url', '#')
                    
                    evt_type = item.get('type', '')
                    badge_color = type_color_map.get(evt_type, type_color_map["기본"])
                    type_badge_html = f'<span style="background-color:{badge_color}; color:#ffffff; padding:2px 8px; border-radius:4px; font-size:12px; margin-right:8px;">{evt_type}</span>' if evt_type else ''
                    
                    status_badge = f'<div style="margin: 6px 0;"><span style="background: #e0e7ff; color: #4338ca; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: 700;">{status}</span></div>' if status else ''
                    detail_text = f'<div style="font-size: 13px; color: #475569; margin-top: 5px; line-height: 1.5;">{detail}</div>' if detail else ''
                    
                    timeline_html += f"""
                    <div class="timeline-node {is_last}">
                        <div class="timeline-time">{date}</div>
                        <div class="timeline-content">
                            <div style="font-weight: 700; color: #1e293b; font-size: 16px; display:flex; align-items:center;">
                                {type_badge_html}{title}
                                <a href="{url}" target="_blank" style="font-size: 12px; color: #8b5cf6; margin-left: 8px; text-decoration: none;">[🔗 출처]</a>
                            </div>
                            {status_badge}
                            {detail_text}
                        </div>
                    </div>
                    """
            except Exception as e:
                timeline_html = f"<div style='color: #ef4444; font-size: 13px;'>데이터 로드 에러 발생: {e}</div>"
        else:
            timeline_html = "<div style='color: #64748b; font-size: 14px;'>등록된 세부 진행 이력이 없습니다.</div>"

        full_html = f"""
        <html>
        <head>
            <style>
                body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif; margin: 0; padding: 10px; background-color: transparent; }}
                .popup-card {{ background-color: #FFFFFF; padding: 30px; border-radius: 16px; border: 1px solid #E2E8F0; box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.05); }}
                .badge-purple {{ background-color: #F3E8FF; color: #6B21A8; padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 700; display: inline-block; margin-bottom: 5px; }}
                .badge-blue {{ background-color: #EFF6FF; color: #1E40AF; padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 700; display: inline-block; margin-bottom: 5px; margin-left: 5px; }}
                .summary-text {{ background-color: #F8FAFC; padding: 20px; border-radius: 10px; border-left: 4px solid #8B5CF6; margin: 20px 0; font-size: 14px; line-height: 1.6; color: #334155; }}
                .vertical-timeline {{ position: relative; padding-left: 35px; margin: 20px 0 0 10px; border-left: 3px solid #E2E8F0; }}
                .timeline-node {{ position: relative; margin-bottom: 30px; }}
                .timeline-node::before {{ content: ''; position: absolute; left: -42px; top: 2px; width: 14px; height: 14px; background-color: #8B5CF6; border: 3px solid #FFFFFF; border-radius: 50%; box-shadow: 0 0 0 3px #F3E8FF; }}
                .timeline-node.last::before {{ background-color: #10B981; box-shadow: 0 0 0 3px #D1FAE5; }}
                .timeline-time {{ font-size: 14px; font-weight: 800; color: #64748B; margin-bottom: 6px; letter-spacing: 0.5px; }}
                .timeline-content {{ background-color: #FFFFFF; padding: 0; }}
            </style>
        </head>
        <body>
            <div class="popup-card">
                <div style="margin-bottom:15px;">
                    <span class="badge-purple">💡 영역: {area}</span>
                    <span class="badge-blue">🛠️ 방식: {method}</span>
                </div>
                <h2 style="margin:0 0 8px 0; color:#0F172A; font-size:26px; font-weight: 800;">✨ {selected_row['핵심 투자 건명']}</h2>
                <div style="color:#64748B; font-size:14px; margin-bottom:20px;">📅 총 관측 윈도우: <b>{selected_row['시작 분기']} ~ {selected_row['종료(예정) 분기']}</b></div>
                <div class="summary-text">
                    <strong style="color:#1E293B; display:block; margin-bottom:10px; font-size:16px;">📝 최초 투자 목적 및 개요</strong>
                    {details}
                </div>
                <div style="margin-top: 40px; margin-bottom: 20px;">
                    <strong style="color:#0F172A; font-size:20px; display:block; border-bottom: 2px solid #F1F5F9; padding-bottom: 10px;">🔄 시계열별 실무 진척 이력 타임테이블</strong>
                </div>
                <div class="vertical-timeline">
                    {timeline_html}
                </div>
                <div style="font-size:13px; color:#475569; margin-top:40px; padding-top:20px; border-top:1px solid #E2E8F0; text-align: right;">
                    <b>📌 데이터 신뢰성 검증 출처:</b> {source_html}
                </div>
            </div>
        </body>
        </html>
        """
        import streamlit.components.v1 as components
        components.html(full_html, height=1500, scrolling=True)

    else:
        st.info("💡 위 타임라인 차트에서 색상 블록이나 축 텍스트를 클릭해 보세요. 해당 투자 건에 대한 상세 타임테이블 경과 보고서가 이곳에 즉시 로드됩니다.")