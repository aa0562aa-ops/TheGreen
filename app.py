import io
import os
import json
import math
import time
import random
from urllib.parse import unquote
from datetime import datetime, timedelta
import requests
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ==========================================
# 페이지 및 설정 파일 경로
# ==========================================
st.set_page_config(page_title="나라장터 투찰 분석 대시보드", layout="wide")
st.title("📊 나라장터(G2B) 조경식재·시설물 투찰 분석기")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")

FIXED_INDUSTRY_CODES = ["4993", "0023", "0049"]
FIXED_INDUSTRY_LABEL = "조경식재·시설물공사업 (코드 4993 / 0023 / 0049)"

DEFAULT_CONFIG = {
    "api_key": "",
    "biz_no": "1594500604",
    "region": "경기",
    "local_city": "평택",
    "capacity_limit_k": 1063896,  # 천원 단위 (10억 6,389만 6천원)
}

def load_config():
    cfg = DEFAULT_CONFIG.copy()
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                saved = json.load(f)
                cfg.update(saved)
        except Exception:
            pass
    # Streamlit Cloud Secrets 지원 (설정된 경우 자동 반영)
    try:
        if "api_key" in st.secrets and not cfg["api_key"]:
            cfg["api_key"] = st.secrets["api_key"]
        if "biz_no" in st.secrets:
            cfg["biz_no"] = st.secrets["biz_no"]
    except Exception:
        pass
    return cfg

def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

config = load_config()

# ==========================================
# 유틸리티 & 계산 함수
# ==========================================
def clean_api_key(key):
    return unquote(key.strip())

def safe_int(val, default=0):
    try:
        if val is None or str(val).strip() == "":
            return default
        return int(float(str(val).replace(",", "").strip()))
    except Exception:
        return default

def safe_float(val, default=0.0):
    try:
        if val is None or str(val).strip() == "":
            return default
        return float(str(val).replace(",", "").strip())
    except Exception:
        return default

def format_krw_short(amount):
    if amount >= 100_000_000:
        eok = amount // 100_000_000
        man = (amount % 100_000_000) // 10_000
        return f"{eok}억 {man:,}만 원" if man > 0 else f"{eok}억 원"
    elif amount >= 10_000:
        return f"{amount // 10_000:,}만 원"
    return f"{amount:,}원"

def calc_my_rate(bid_price, base_price, a_value, lower_limit_rate):
    if not base_price or not lower_limit_rate:
        return None
    est_price = ((bid_price - a_value) / (lower_limit_rate / 100.0)) + a_value
    return round((est_price / base_price) * 100.0, 5)

def calc_bid_price(base_price, expected_rate, lower_limit_rate, a_value=0):
    est_price = base_price * (expected_rate / 100.0)
    raw_price = (est_price - a_value) * (lower_limit_rate / 100.0) + a_value
    return math.ceil(raw_price)

def get_weather_grade(diff):
    abs_d = abs(diff)
    if abs_d < 0.2:
        return "☀️ 맑음 (±0.2미만)"
    elif abs_d < 0.3:
        return "🌤️ 구름조금 (±0.3미만)"
    elif abs_d < 0.4:
        return "☁️ 흐림 (±0.4미만)"
    else:
        return "🌧️ 비 (±0.4이상)"

def to_excel_bytes(df, sheet_name="분석결과"):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    return output.getvalue()

# ==========================================
# 모의 입찰 게임 전용 헬퍼 함수
# ==========================================
def generate_15_prep_prices(base_price, spread_pct=3.0):
    """실제 나라장터와 동일하게 -spread~0% 7개, 0%~+spread 8개 생성 후 1~15번 무작위 배치"""
    if base_price <= 0:
        return {}
    rates = []
    # 음수 구간 7개
    step_neg = spread_pct / 7.0
    for i in range(7):
        low = -spread_pct + i * step_neg
        high = low + step_neg
        rates.append(100.0 + random.uniform(low, high))
    # 양수 구간 8개
    step_pos = spread_pct / 8.0
    for i in range(8):
        low = i * step_pos
        high = low + step_pos
        rates.append(100.0 + random.uniform(low, high))

    random.shuffle(rates)
    prep_dict = {}
    for num, r in enumerate(rates, start=1):
        prep_dict[num] = {
            "rate": round(r, 4),
            "price": round(base_price * (r / 100.0))
        }
    return prep_dict

def render_prep_cards_html(prep_dict, revealed=False, counts=None, top4=None, my_picks=None):
    """15개 예비가격 카드 그리드 HTML 생성 (들여쓰기 제거)"""
    counts = counts or {}
    top4 = set(top4 or [])
    my_picks = set(my_picks or [])

    cards = []
    for num in range(1, 16):
        is_top = num in top4
        is_mine = num in my_picks
        cnt = counts.get(num, 0)

        if revealed and is_top:
            bg = "#FFF8DC"
            border = "2px solid #F59E0B"
            badge = "<span style='color:#D97706;font-weight:bold;'>🏆 당첨</span>"
        elif is_mine:
            bg = "#EFF6FF"
            border = "2px solid #3B82F6"
            badge = "<span style='color:#2563EB;font-weight:bold;'>🙋 내 선택</span>"
        else:
            bg = "#F9FAFB"
            border = "1px solid #D1D5DB"
            badge = ""

        if revealed and num in prep_dict:
            price_str = f"<b>{prep_dict[num]['price']:,}원</b><br><span style='font-size:12px;color:#4B5563;'>({prep_dict[num]['rate']:.4f}%)</span>"
        else:
            price_str = "<span style='color:#9CA3AF;font-size:14px;'>🔒 비공개</span>"

        cnt_str = f"<div style='font-size:12px;color:#6B7280;margin-top:4px;'>추첨 {cnt}회</div>" if counts else ""

        card = (
            f'<div style="background:{bg};border:{border};border-radius:10px;padding:10px 8px;text-align:center;min-height:86px;box-sizing:border-box;">'
            f'<div style="font-size:13px;font-weight:700;color:#111827;margin-bottom:4px;">{num}번 {badge}</div>'
            f'<div style="font-size:13px;">{price_str}</div>'
            f'{cnt_str}'
            f'</div>'
        )
        cards.append(card)

    grid_html = (
        '<div style="display:grid;grid-template-columns:repeat(5, 1fr);gap:8px;margin:8px 0 14px 0;">'
        + "".join(cards)
        + '</div>'
    )
    return grid_html

# ==========================================
# 차세대 나라장터 API 호출 함수
# ==========================================
BID_BASE_URL = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService02"
SCS_BASE_URL = "https://apis.data.go.kr/1230000/as/ScsbidInfoService"

def call_g2b_api(url, params):
    try:
        res = requests.get(url, params=params, timeout=15)
        if res.status_code != 200:
            return [], f"HTTP 오류 ({res.status_code}): {res.text[:150]}"
        try:
            data = res.json()
        except Exception:
            return [], f"API 응답이 JSON이 아닙니다 (인증키 또는 서비스 오류 가능): {res.text[:200]}"

        header = data.get("response", {}).get("header", {})
        if header.get("resultCode") not in (None, "00"):
            return [], f"API 오류 [{header.get('resultCode')}]: {header.get('resultMsg')}"

        body = data.get("response", {}).get("body", {})
        items = body.get("items", [])
        if isinstance(items, dict):
            items = items.get("item", [items])
        if isinstance(items, dict):
            items = [items]
        return (items or []), None
    except Exception as e:
        return [], f"네트워크/호출 오류: {e}"

def fetch_new_cnstwk_bids(api_key, start_dt, end_dt, region_keyword="경기", local_city="평택"):
    """조경식재·시설물공사업(4993/0023/0049) 전용 신규 공고 조회"""
    url = f"{BID_BASE_URL}/getBidPblancListInfoCnstwkPPSSrch02"
    key = clean_api_key(api_key)
    all_items = []
    errors = []
    cur = start_dt

    progress = st.progress(0.0, text="조경식재·시설물 신규 공고를 불러오는 중...")
    total_days = max((end_dt - start_dt).days + 1, 1)

    while cur <= end_dt:
        chunk_end = min(cur + timedelta(days=6), end_dt)
        for ind_cd in FIXED_INDUSTRY_CODES:
            params = {
                "serviceKey": key,
                "numOfRows": 200,
                "pageNo": 1,
                "type": "json",
                "inqryDiv": 1,
                "inqryBgnDt": cur.strftime("%Y%m%d0000"),
                "inqryEndDt": chunk_end.strftime("%Y%m%d2359"),
                "indstrytyCd": ind_cd,
            }
            items, err = call_g2b_api(url, params)
            if err:
                errors.append(f"{cur.strftime('%Y-%m-%d')}~{chunk_end.strftime('%Y-%m-%d')} (코드 {ind_cd}): {err}")
                break
            all_items.extend(items)
        if errors:
            break
        done_days = min((chunk_end - start_dt).days + 1, total_days)
        progress.progress(done_days / total_days, text=f"조회 중... ({cur.strftime('%Y-%m-%d')} ~ {chunk_end.strftime('%Y-%m-%d')}, 누적 {len(all_items)}건)")
        cur = chunk_end + timedelta(days=1)

    progress.empty()
    if errors:
        return pd.DataFrame(), 0, errors[0]

    if not all_items:
        return pd.DataFrame(), 0, None

    df = pd.DataFrame(all_items)
    if "bidNtceNo" in df.columns:
        df = df.drop_duplicates(subset=["bidNtceNo"]).copy()

    raw_count = len(df)

    def match_region(row):
        region_text = " ".join([
            str(row.get("cnstrtsiteRgnNm", "")),
            str(row.get("ntceInsttNm", "")),
            str(row.get("dminsttNm", "")),
            str(row.get("bidNtceNm", "")),
        ])
        return (region_keyword in region_text) if region_keyword else True

    filtered = df[df.apply(match_region, axis=1)].copy()
    if filtered.empty:
        return filtered, raw_count, None

    def tag_region(row):
        text = " ".join([
            str(row.get("cnstrtsiteRgnNm", "")),
            str(row.get("ntceInsttNm", "")),
            str(row.get("dminsttNm", "")),
            str(row.get("bidNtceNm", "")),
        ])
        if local_city and local_city in text:
            return f"⭐ {local_city}관내"
        return region_keyword or "전국"

    filtered["지역표시"] = filtered.apply(tag_region, axis=1)
    filtered["추정가격"] = filtered.get("presmptPrce", pd.Series(0, index=filtered.index)).apply(safe_int)
    filtered["배정예산"] = filtered.get("bdgtAmt", pd.Series(0, index=filtered.index)).apply(safe_int)
    filtered["비교기준금액(추정금액)"] = filtered.apply(
        lambda r: r["배정예산"] if r["배정예산"] > 0 else int(r["추정가격"] * 1.1), axis=1
    )
    filtered["낙찰하한율"] = filtered.get("sucsfbidLwltRate", pd.Series(89.745, index=filtered.index)).apply(
        lambda x: safe_float(x, 89.745)
    )
    # 관내 공고 우선 정렬
    filtered["_sort_local"] = filtered["지역표시"].apply(lambda x: 0 if "⭐" in x else 1)
    filtered = filtered.sort_values(by=["_sort_local", "bidClseDt"], ascending=[True, True]).drop(columns=["_sort_local"])
    return filtered, raw_count, None

def fetch_bid_detail_by_no(api_key, bid_ntce_no, bid_ntce_ord="000"):
    key = clean_api_key(api_key)
    bsis_url = f"{BID_BASE_URL}/getBidPblancListInfoCnstwkBsisAmount02"
    a_url = f"{BID_BASE_URL}/getBidPblancListBidPrceCalclAInfo02"
    prep_url = f"{SCS_BASE_URL}/getOpengResultListInfoCnstwkPreparPcDetail"

    common = {"serviceKey": key, "numOfRows": 20, "pageNo": 1, "type": "json", "inqryDiv": 2, "bidNtceNo": bid_ntce_no}
    result = {"base_price": 0, "a_val": 0, "plnprc": 0}

    items1, _ = call_g2b_api(bsis_url, common)
    if items1:
        result["base_price"] = safe_int(items1[0].get("bssamt", 0))

    items2, _ = call_g2b_api(a_url, common)
    if items2:
        a_fields = ["sftyMngcst", "sftyChckMngcst", "rtrfundNon", "mrfnHealthInsrprm", "npnInsrprm", "odsnLngtrmrcprInsrprm", "qltyMngcst"]
        result["a_val"] = sum(safe_int(items2[0].get(f, 0)) for f in a_fields)

    items3, _ = call_g2b_api(prep_url, {
        "serviceKey": key, "numOfRows": 20, "pageNo": 1, "type": "json",
        "inqryDiv": 2, "bidNtceNo": bid_ntce_no, "bidNtceOrd": bid_ntce_ord
    })
    if items3:
        result["plnprc"] = safe_int(items3[0].get("plnprc", 0))
        if result["base_price"] == 0:
            result["base_price"] = safe_int(items3[0].get("bssamt", 0))

    return result

def auto_collect_my_recent_bids(api_key, biz_no, days_back=730, target_count=10, filter_keywords=None, filter_region="경기", default_lower=89.745):
    key = clean_api_key(api_key)
    target_biz = biz_no.replace("-", "").strip()

    openg_list_url = f"{SCS_BASE_URL}/getOpengResultListInfoCnstwk"
    openg_compt_url = f"{SCS_BASE_URL}/getOpengResultListInfoOpengCompt"

    end_dt = datetime.today()
    start_dt = end_dt - timedelta(days=days_back)

    found_rows = []
    scanned_bids = 0
    cur_end = end_dt
    status_box = st.empty()
    pbar = st.progress(0.0, text="최근 개찰 공고를 역순으로 탐색하며 내 투찰 내역을 찾는 중...")

    while cur_end >= start_dt and len(found_rows) < target_count:
        cur_start = max(cur_end - timedelta(days=6), start_dt)
        params = {
            "serviceKey": key,
            "numOfRows": 500,
            "pageNo": 1,
            "type": "json",
            "inqryDiv": 1,
            "inqryBgnDt": cur_start.strftime("%Y%m%d0000"),
            "inqryEndDt": cur_end.strftime("%Y%m%d2359"),
        }
        items, err = call_g2b_api(openg_list_url, params)
        if err:
            pbar.empty()
            return pd.DataFrame(), err

        items.sort(key=lambda x: str(x.get("opengDt", "")), reverse=True)
        for it in items:
            if len(found_rows) >= target_count:
                break
            if "개찰완료" not in str(it.get("progrsDivCdNm", "개찰완료")) and str(it.get("progrsDivCdNm", "")) != "":
                continue
            text = " ".join([str(it.get("bidNtceNm", "")), str(it.get("dminsttNm", "")), str(it.get("ntceInsttNm", ""))])
            if filter_region and filter_region not in text:
                continue
            if filter_keywords and not any(kw in text for kw in filter_keywords):
                continue

            bid_no = str(it.get("bidNtceNo", "")).strip()
            bid_ord = str(it.get("bidNtceOrd", "000")).strip() or "000"
            if not bid_no:
                continue

            scanned_bids += 1
            compt_items, err2 = call_g2b_api(openg_compt_url, {
                "serviceKey": key, "numOfRows": 999, "pageNo": 1, "type": "json",
                "bidNtceNo": bid_no, "bidNtceOrd": bid_ord
            })
            if err2:
                pbar.empty()
                return pd.DataFrame(), f"참여업체 조회 중 API 오류 발생: {err2}"
            if not compt_items:
                continue

            my_row = next((x for x in compt_items if str(x.get("prcbdrBizno", "")).replace("-", "").strip() == target_biz), None)
            if my_row:
                detail = fetch_bid_detail_by_no(key, bid_no, bid_ord)
                base_p = detail["base_price"]
                a_val = detail["a_val"]
                plnprc = detail["plnprc"]
                bid_amt = safe_int(my_row.get("bidprcAmt", 0))

                if base_p > 0:
                    my_rate = calc_my_rate(bid_amt, base_p, a_val, default_lower)
                    if plnprc > 0:
                        win_rate = round((plnprc / base_p) * 100.0, 5)
                    else:
                        win_row = next((x for x in compt_items if str(x.get("opengRank", "")) == "1"), None)
                        win_amt = safe_int(win_row.get("bidprcAmt", 0)) if win_row else bid_amt
                        win_rate = calc_my_rate(win_amt, base_p, a_val, default_lower)

                    openg_dt_str = str(it.get("opengDt", ""))[:10].replace("-", ".")
                    found_rows.append({
                        "date": openg_dt_str[2:] if len(openg_dt_str) == 10 else openg_dt_str,
                        "bid_no": bid_no,
                        "name": it.get("bidNtceNm", bid_no),
                        "base_price": base_p,
                        "a_val": a_val,
                        "rank": safe_int(my_row.get("opengRank", 0)),
                        "my_rate": my_rate,
                        "win_rate": win_rate,
                    })
                    status_box.info(f"✅ 발견 ({len(found_rows)}/{target_count}): {it.get('bidNtceNm', bid_no)}")

        elapsed_days = (end_dt - cur_start).days
        prog = min(elapsed_days / max(days_back, 1), 1.0)
        pbar.progress(prog, text=f"탐색 중 ({cur_start.strftime('%Y-%m-%d')}~) | 공고 {scanned_bids}건 확인 | 발견 {len(found_rows)}/{target_count}건")
        cur_end = cur_start - timedelta(days=1)

    pbar.empty()
    status_box.empty()

    if not found_rows:
        return pd.DataFrame(), f"최근 {days_back}일간 탐색한 개찰 공고 {scanned_bids}건 중 사업자번호({target_biz})의 투찰 내역을 찾지 못했습니다."

    found_rows.reverse()
    return pd.DataFrame(found_rows), None

# ==========================================
# 사이드바: 기본 설정 및 우리 회사 면허·입찰 기준
# ==========================================
with st.sidebar:
    st.header("⚙️ 기본 설정")
    api_key = st.text_input("공공데이터포털 일반 인증키", value=config["api_key"], type="password")
    biz_no = st.text_input("사업자등록번호 (숫자만)", value=config["biz_no"])

    st.divider()
    st.header("🏢 우리 회사 면허·입찰 기준")
    st.success(f"🌿 고정 업종: **{FIXED_INDUSTRY_LABEL}**")
    default_region = st.text_input("기본 지역 제한", value=config["region"])
    local_city = st.text_input("관내 시·군 (강조 표시)", value=config["local_city"])
    capacity_limit_k = st.number_input(
        "시공능력평가액 한도 (천원 단위)",
        min_value=0,
        value=int(config["capacity_limit_k"]),
        step=10000,
        help="등록수첩/확인서에 적힌 숫자(천원 단위)를 그대로 입력하세요. 예: 1063896"
    )
    capacity_limit = capacity_limit_k * 1000
    st.caption(f"👉 실제 한도: **{format_krw_short(capacity_limit)}** ({capacity_limit:,}원)")

    if st.button("💾 현재 설정 저장하기", use_container_width=True):
        ok = save_config({
            "api_key": api_key,
            "biz_no": biz_no,
            "region": default_region,
            "local_city": local_city,
            "capacity_limit_k": int(capacity_limit_k),
        })
        if ok:
            st.success("저장 완료!")
        else:
            st.info("클라우드 환경에서는 현재 접속 중에만 설정이 유지됩니다.")

# ==========================================
# 메인 탭 구성
# ==========================================
tab1, tab2 = st.tabs(["📈 1. 나의 투찰 성향 & 사정률 분석", "🌿 2. 경기 조경식재·시설물 신규 공고 & 투찰 계산"])

# ------------------------------------------
# [탭 1] 사업자번호 기반 최근 10건 자동 수집 & 분석
# ------------------------------------------
with tab1:
    st.subheader(f"사업자번호 [{biz_no}] 최근 투찰 성향 자동 분석")

    c_set1, c_set2, c_set3, c_set4 = st.columns([1.2, 1, 1.8, 1])
    with c_set1:
        scan_days = st.selectbox(
            "최대 과거 탐색 한도",
            [30, 90, 180, 365, 730],
            index=4,
            format_func=lambda x: f"최대 {x // 30}개월 ({x}일)" if x >= 60 else f"최근 {x}일"
        )
    with c_set2:
        target_cnt = st.number_input("수집 목표 건수", min_value=3, max_value=20, value=10)
    with c_set3:
        scan_kws = st.text_input("탐색 공고명 키워드 (조경식재·시설물 관련)", value="조경, 식재, 시설물, 공원, 놀이터, 녹지, 산림, 수목, 정원, 잔디")
    with c_set4:
        default_lower = st.number_input("기본 낙찰하한율 (%)", value=89.745, format="%.3f")

    use_region_scan = st.checkbox(f"'{default_region}' 지역 공고만 탐색 (타 지역 투찰 건도 찾으려면 체크 해제)", value=True)

    if st.button("🚀 사업자번호로 최근 투찰 10건 자동 수집 & 분석 시작", type="primary"):
        if not api_key:
            st.error("왼쪽 사이드바에 공공데이터포털 일반 인증키를 먼저 입력해 주세요!")
        else:
            kw_list = [k.strip() for k in scan_kws.split(",") if k.strip()]
            df_res, err_msg = auto_collect_my_recent_bids(
                api_key=api_key,
                biz_no=biz_no,
                days_back=scan_days,
                target_count=int(target_cnt),
                filter_keywords=kw_list,
                filter_region=default_region if use_region_scan else "",
                default_lower=default_lower,
            )
            if err_msg:
                st.error(err_msg)
            else:
                st.session_state["my_bid_df"] = df_res
                st.success(f"총 {len(df_res)}건의 실제 투찰 내역을 수집했습니다!")

    df_analysis = st.session_state.get("my_bid_df", pd.DataFrame())

    if not df_analysis.empty:
        df_analysis = df_analysis.copy()
        df_analysis["diff"] = (df_analysis["my_rate"] - df_analysis["win_rate"]).round(5)
        df_analysis["valid_range"] = df_analysis["diff"].apply(get_weather_grade)
        df_analysis["same_dir"] = (
            ((df_analysis["my_rate"] >= 100) & (df_analysis["win_rate"] >= 100)) |
            ((df_analysis["my_rate"] < 100) & (df_analysis["win_rate"] < 100))
        )
        df_analysis["idx"] = range(len(df_analysis))

        hover_texts = [
            f"<b>공사명</b> : {r['name']}<br>"
            f"<b>개찰일</b> : {r['date']}<br>"
            f"<b>기초금액</b> : {r['base_price']:,}원<br>"
            f"<b>A값</b> : {r['a_val']:,}원<br>"
            f"<b>나의순위</b> : {r['rank']}<br>"
            f"<span style='color:blue;'><b>나의사정률</b> : {r['my_rate']:.5f}%</span><br>"
            f"<span style='color:red;'><b>낙찰사정률</b> : {r['win_rate']:.5f}%</span><br>"
            f"<b>편차사정률</b> : {r['diff']:.5f}%"
            for _, r in df_analysis.iterrows()
        ]

        fig = go.Figure()
        fig.add_hline(y=100, line_width=2, line_color="gold")
        fig.add_trace(go.Scatter(
            x=df_analysis["idx"], y=df_analysis["my_rate"],
            mode="lines+markers+text", name="나의사정률",
            line=dict(color="blue", width=2), marker=dict(size=8),
            text=df_analysis["my_rate"].map(lambda v: f"{v:.5f}"), textposition="top center",
            hovertext=hover_texts, hoverinfo="text"
        ))
        fig.add_trace(go.Scatter(
            x=df_analysis["idx"], y=df_analysis["win_rate"],
            mode="lines+markers+text", name="발주처 낙찰률",
            line=dict(color="red", width=2), marker=dict(size=8),
            text=df_analysis["win_rate"].map(lambda v: f"{v:.5f}"), textposition="bottom center",
            hoverinfo="skip"
        ))
        fig.update_layout(
            yaxis=dict(title="사정률 %", range=[97.5, 103], dtick=1, gridcolor="lightgray"),
            xaxis=dict(
                tickmode="array", tickvals=df_analysis["idx"], ticktext=df_analysis["date"],
                showspikes=True, spikemode="across", spikesnap="cursor",
                spikecolor="red", spikethickness=1.5, spikedash="solid"
            ),
            hovermode="x",
            hoverlabel=dict(bgcolor="white", bordercolor="gray", font_size=12, align="left"),
            height=450, margin=dict(t=30, b=30)
        )
        st.plotly_chart(fig, use_container_width=True)

        display_df = df_analysis[["date", "name", "base_price", "a_val", "rank", "my_rate", "win_rate", "diff", "valid_range"]].rename(
            columns={
                "date": "개찰일", "name": "공사명", "base_price": "기초금액", "a_val": "A값",
                "rank": "순위", "my_rate": "나의사정률", "win_rate": "낙찰사정률",
                "diff": "사정률편차", "valid_range": "유효범위"
            }
        )
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        st.download_button(
            label="📥 분석 결과 엑셀(.xlsx) 다운로드",
            data=to_excel_bytes(display_df),
            file_name=f"투찰분석_{biz_no}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        st.divider()
        st.subheader("🧭 자동 투찰 코칭 피드백")
        same_ratio = df_analysis["same_dir"].mean() * 100
        valid_score = (df_analysis["diff"].abs() < 0.3).mean() * 100
        avg_diff = df_analysis["diff"].mean()

        c1, c2, c3 = st.columns([1.2, 1, 1.5])
        with c1:
            pie_fig = go.Figure(data=[go.Pie(
                labels=["동일성향", "반대성향"],
                values=[same_ratio, 100 - same_ratio],
                marker_colors=["#4ca3a3", "#4b4b9c"],
                hole=0.35
            )])
            pie_fig.update_layout(height=250, margin=dict(t=10, b=10, l=10, r=10))
            st.plotly_chart(pie_fig, use_container_width=True)
        with c2:
            st.metric("사정률 성향 도달점수", f"{same_ratio:.0f}점")
            st.metric("유효범위(±0.3% 이내) 점수", f"{valid_score:.0f}점")
            st.metric("평균 편차", f"{avg_diff:+.4f}%")
        with c3:
            st.markdown("#### 💡 개략적 피드백")
            if same_ratio <= 50:
                st.info(f"• **방향성 보완 필요**: 나의 사정률이 발주처 낙찰률과 반대 방향(100% 기준)인 경우가 **{100-same_ratio:.0f}%**입니다.")
            else:
                st.success(f"• **방향성 양호**: 100% 기준 동일성향 비율이 **{same_ratio:.0f}%**로 양호합니다.")
            if valid_score < 30:
                st.warning(f"• **유효범위 이탈 주의**: ±0.3% 이내 진입률이 **{valid_score:.0f}%**입니다. 사정률 예측 폭을 조금 더 좁혀보세요.")
            else:
                st.success(f"• **정밀도 우수**: 유효범위 진입률이 **{valid_score:.0f}%**로 낙찰권에 근접하고 있습니다.")
    else:
        st.info("위 **[🚀 사업자번호로 최근 투찰 10건 자동 수집 & 분석 시작]** 버튼을 누르면 실제 투찰 데이터를 수집해 그래프와 코칭 결과를 표시합니다.")

# ------------------------------------------
# [탭 2] 경기지역 조경식재·시설물 신규 공고 + 모의 입찰 시뮬레이션 게임
# ------------------------------------------
with tab2:
    st.subheader(f"🌿 {default_region} 지역 [조경식재·시설물공사업] 신규 공고 조회")
    st.info(f"📌 적용 면허: **{FIXED_INDUSTRY_LABEL}** | 시공능력평가액 한도: **{capacity_limit_k:,}천원** ({format_krw_short(capacity_limit)})")

    f1, f2, f3 = st.columns([1, 1, 1.5])
    with f1:
        start_date = st.date_input("조회 시작일 (최근 7~14일 권장)", value=datetime.today() - timedelta(days=7))
    with f2:
        end_date = st.date_input("조회 종료일", value=datetime.today())
    with f3:
        compare_basis = st.selectbox("시공능력평가액 비교 기준", ["배정예산(추정금액) 기준", "추정가격 기준"])

    chk1, chk2 = st.columns(2)
    with chk1:
        filter_by_capacity = st.checkbox("✅ 시공능력평가액 한도 내 공고만 보기", value=True)
    with chk2:
        only_open_bids = st.checkbox("⏰ 입찰 마감 전(진행 중) 공고만 보기", value=True)

    if st.button("🔎 조경식재·시설물 신규 공고 불러오기 (API)", type="primary"):
        if not api_key:
            st.error("왼쪽 사이드바에 공공데이터포털 일반 인증키를 입력해 주세요!")
        else:
            df_new, raw_cnt, err_msg = fetch_new_cnstwk_bids(api_key, start_date, end_date, region_keyword=default_region, local_city=local_city)
            if err_msg:
                st.error(f"API 호출 실패: {err_msg}")
            else:
                st.session_state["new_bids_raw"] = df_new
                if df_new.empty:
                    st.warning(f"업종코드 일치 공고 {raw_cnt:,}건 중 [{default_region}] 지역 공고가 0건입니다.")
                else:
                    st.success(f"경기 지역 조경식재·시설물 공고 **{len(df_new)}건** 추출 완료!")

    if "new_bids_raw" in st.session_state and not st.session_state["new_bids_raw"].empty:
        df_view = st.session_state["new_bids_raw"].copy()
        basis_col = "비교기준금액(추정금액)" if compare_basis == "배정예산(추정금액) 기준" else "추정가격"
        df_view["시공능력_충족"] = df_view[basis_col].apply(
            lambda amt: "✅ 가능" if (capacity_limit == 0 or amt <= capacity_limit) else "❌ 한도초과"
        )

        if only_open_bids and "bidClseDt" in df_view.columns:
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
            df_view = df_view[df_view["bidClseDt"].astype(str) >= now_str]

        total_cnt = len(df_view)
        eligible_cnt = (df_view["시공능력_충족"] == "✅ 가능").sum()

        if filter_by_capacity and capacity_limit > 0:
            df_view = df_view[df_view["시공능력_충족"] == "✅ 가능"]

        m1, m2, m3 = st.columns(3)
        m1.metric(f"{default_region} 조경식재·시설물 공고", f"{total_cnt}건")
        m2.metric("시공능력 한도 내 가능 공고", f"{eligible_cnt}건")
        m3.metric("한도 초과 제외 공고", f"{total_cnt - eligible_cnt}건")

        if not df_view.empty:
            show_cols = [
                ("지역표시", "지역"),
                ("시공능력_충족", "자격여부"),
                ("bidNtceNo", "공고번호"),
                ("bidNtceNm", "공사명"),
                ("mainCnsttyNm", "주공종"),
                ("ntceInsttNm", "공고기관"),
                ("bidClseDt", "입찰마감일시"),
                ("추정가격", "추정가격(원)"),
                ("배정예산", "배정예산(원)"),
                ("낙찰하한율", "낙찰하한율(%)"),
            ]
            available_cols = [c[0] for c in show_cols if c[0] in df_view.columns]
            rename_map = {c[0]: c[1] for c in show_cols if c[0] in df_view.columns}
            table_df = df_view[available_cols].rename(columns=rename_map)

            st.dataframe(table_df, use_container_width=True, hide_index=True)

            st.download_button(
                label="📥 필터링된 신규 공고 엑셀(.xlsx) 다운로드",
                data=to_excel_bytes(table_df, sheet_name="신규공고"),
                file_name=f"신규공고_{default_region}_조경식재시설물.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.markdown("##### 🔗 공고 선택 (아래 투찰 계산기 & 모의 입찰 게임 자동 연동)")
            options = [f"{r['bidNtceNo']} | {r['bidNtceNm']}" for _, r in df_view.iterrows()]
            selected_opt = st.selectbox("분석 및 모의입찰할 공고 선택", options)
            if st.button("⬇️ 선택 공고 기초금액·A값 자동 불러오기 & 게임 세팅", type="primary"):
                sel_no = selected_opt.split(" | ")[0].strip()
                sel_row = df_view[df_view["bidNtceNo"] == sel_no].iloc[0]
                with st.spinner("기초금액과 A값을 조회 중입니다..."):
                    detail = fetch_bid_detail_by_no(api_key, sel_no)
                base_val = detail["base_price"] if detail["base_price"] > 0 else int(sel_row["비교기준금액(추정금액)"])
                a_val = detail["a_val"]
                lower_val = float(sel_row["낙찰하한율"]) if sel_row["낙찰하한율"] > 0 else 89.745

                st.session_state["sim_name"] = str(sel_row["bidNtceNm"])
                st.session_state["sim_no"] = sel_no
                st.session_state["sim_base"] = base_val
                st.session_state["sim_a"] = a_val
                st.session_state["sim_lower"] = lower_val

                # 모의 입찰 게임 새 판 자동 생성 (가림처리)
                spread = st.session_state.get("game_spread", 3.0)
                st.session_state["game_prep"] = generate_15_prep_prices(base_val, spread)
                st.session_state["game_result"] = None
                st.session_state["game_my_bid_price"] = calc_bid_price(base_val, 100.0, lower_val, a_val)
                st.success(f"불러오기 완료! [{sel_row['bidNtceNm']}] 기초금액: {base_val:,}원 / A값: {a_val:,}원")

    # ==========================================
    # 🎮 모의 입찰 시뮬레이션 게임
    # ==========================================
    st.divider()
    st.subheader("🎮 나라장터 모의 입찰 시뮬레이션 게임")

    game_name = st.session_state.get("sim_name", "직접 입력 / 테스트 공고")
    game_base = st.session_state.get("sim_base", 80223000)
    game_a = st.session_state.get("sim_a", 3866486)
    game_lower = st.session_state.get("sim_lower", 89.745)

    st.caption(f"🎯 현재 게임 대상 공고: **{game_name}** | 기초금액 **{game_base:,}원** | A값 **{game_a:,}원** | 낙찰하한율 **{game_lower:.3f}%**")

    # 1단계: 발주처 모의 15개 예비가격 생성 및 가림처리
    st.markdown("#### 1️⃣ 발주처 모의 복수예비가격 (15개 — 개찰 전 비공개)")
    g_top1, g_top2, g_top3 = st.columns([1.2, 1.2, 2])
    with g_top1:
        spread_opt = st.selectbox("예가 변동폭", [3.0, 2.0], index=0, format_func=lambda x: f"±{x:.0f}% (기초금액 기준)", key="game_spread")
    with g_top2:
        num_competitors = st.slider("2️⃣ 모의 경쟁업체 수 (개사)", min_value=10, max_value=300, value=50, step=10)
    with g_top3:
        st.write("")
        if st.button("🃏 새 모의 예비가격 15개 만들기 (판 초기화)", use_container_width=True):
            st.session_state["game_prep"] = generate_15_prep_prices(game_base, spread_opt)
            st.session_state["game_result"] = None
            st.rerun()

    # 예비가격이 아직 없으면 자동 생성
    if "game_prep" not in st.session_state or not st.session_state["game_prep"]:
        st.session_state["game_prep"] = generate_15_prep_prices(game_base, spread_opt)

    # 3단계: 내 추첨번호 2개 뽑기
    st.markdown("#### 3️⃣ 나의 추첨번호 2개 뽑기 (1~15번 중 선택)")
    if "game_my_picks" not in st.session_state:
        st.session_state["game_my_picks"] = [3, 11]

    p_col1, p_col2 = st.columns([3, 1])
    with p_col1:
        my_picks = st.multiselect(
            "추첨번호 2개를 선택하세요 (경쟁업체들은 개찰 시 랜덤 2개씩 자동 추첨)",
            options=list(range(1, 16)),
            default=st.session_state["game_my_picks"],
            max_selections=2,
            format_func=lambda x: f"{x}번",
        )
        st.session_state["game_my_picks"] = my_picks
    with p_col2:
        st.write("")
        if st.button("🎲 랜덤 2개 뽑기", use_container_width=True):
            st.session_state["game_my_picks"] = sorted(random.sample(range(1, 16), 2))
            st.rerun()

    # 15개 카드 표시 영역 (애니메이션 업데이트용 placeholder)
    board_placeholder = st.empty()
    saved_result = st.session_state.get("game_result")

    if saved_result:
        board_placeholder.markdown(
            render_prep_cards_html(
                st.session_state["game_prep"],
                revealed=True,
                counts=saved_result["counts"],
                top4=saved_result["top4"],
                my_picks=saved_result["my_picks"],
            ),
            unsafe_allow_html=True,
        )
    else:
        board_placeholder.markdown(
            render_prep_cards_html(
                st.session_state["game_prep"],
                revealed=False,
                my_picks=my_picks,
            ),
            unsafe_allow_html=True,
        )

    # 4단계: 투찰금액 작성 + 1번 탭 결과 기반 맞춤 피드백
    st.markdown("#### 4️⃣ 나의 투찰금액 작성")

    my_hist_df = st.session_state.get("my_bid_df", pd.DataFrame())
    if not my_hist_df.empty and "win_rate" in my_hist_df.columns and "my_rate" in my_hist_df.columns:
        avg_win_rate = float(my_hist_df["win_rate"].mean())
        avg_my_rate = float(my_hist_df["my_rate"].mean())
        avg_bias = avg_my_rate - avg_win_rate  # 양수면 평소 높게, 음수면 평소 낮게 씀
        # 발주처 평균 낙찰률에 미세 안전마진(+0.02%)을 더한 제안 사정률
        rec_rate = round(avg_win_rate + 0.02, 4)
        rec_bid_amt = calc_bid_price(game_base, rec_rate, game_lower, game_a)

        bias_text = f"평균 **+{avg_bias:.3f}% 높게**" if avg_bias >= 0 else f"평균 **{avg_bias:.3f}% 낮게**"
        fb_col1, fb_col2 = st.columns([3, 1])
        with fb_col1:
            st.success(
                f"🧠 **[1번 탭 분석 결과 연동 피드백]** 최근 {len(my_hist_df)}건 분석 결과, 평소 발주처 낙찰률({avg_win_rate:.3f}%) 대비 {bias_text} 투찰하는 경향이 있습니다.\n\n"
                f"👉 이를 보정한 **추천 예상 사정률: `{rec_rate:.4f}%`** | **추천 투찰금액: `{rec_bid_amt:,}원`**"
            )
        with fb_col2:
            st.write("")
            if st.button("✨ 추천 금액 바로 입력", use_container_width=True):
                st.session_state["game_my_bid_price"] = rec_bid_amt
                st.rerun()
    else:
        st.info(
            "💡 **[1. 나의 투찰 성향 & 사정률 분석]** 탭에서 먼저 최근 투찰 내역을 분석하시면, "
            "우리 회사의 평소 사정률 편차와 발주처 추세를 반영한 **맞춤 추천 투찰금액 피드백**을 이곳에서 제안해 드립니다!"
        )

    if "game_my_bid_price" not in st.session_state:
        st.session_state["game_my_bid_price"] = calc_bid_price(game_base, 100.0, game_lower, game_a)

    b_col1, b_col2 = st.columns(2)
    with b_col1:
        my_bid_price = st.number_input(
            "나의 투찰금액 (원)",
            min_value=0,
            value=int(st.session_state["game_my_bid_price"]),
            step=10000,
            key="game_bid_input"
        )
        st.session_state["game_my_bid_price"] = my_bid_price
    with b_col2:
        my_implied_rate = calc_my_rate(my_bid_price, game_base, game_a, game_lower) or 0.0
        st.metric("입력 금액 기준 나의 예상 사정률", f"{my_implied_rate:.5f}%", delta=f"{my_implied_rate - 100.0:+.4f}% (100% 기준)")

    # 5단계: 추첨(개찰) 실행 + 애니메이션
    st.markdown("#### 5️⃣ 모의 개찰 & 추첨")
    anim_status = st.empty()

    if st.button("🎰 추첨 및 개찰 시작!", type="primary", use_container_width=True):
        if len(my_picks) != 2:
            st.error("추첨번호를 정확히 2개 선택해 주세요!")
        elif game_base <= 0 or my_bid_price <= 0:
            st.error("기초금액과 투찰금액을 올바르게 입력해 주세요!")
        else:
            prep_dict = st.session_state["game_prep"]
            # 경쟁업체 추첨번호 및 투찰금액 생성
            comp_picks_list = [random.sample(range(1, 16), 2) for _ in range(num_competitors)]
            comp_bids = []
            for idx in range(num_competitors):
                # 현실적인 사정률 분포 (평균 100%, 표준편차 0.65%)
                c_rate = random.gauss(100.0, 0.65)
                c_rate = max(100.0 - spread_opt, min(100.0 + spread_opt, c_rate))
                c_price = calc_bid_price(game_base, c_rate, game_lower, game_a)
                comp_bids.append({
                    "업체명": f"경쟁사 #{idx+1:03d}",
                    "투찰금액": c_price,
                    "사정률": calc_my_rate(c_price, game_base, game_a, game_lower),
                    "is_me": False
                })

            # [애니메이션 1] 경쟁업체 추첨 카운트 실시간 집계 연출
            counts = {n: 0 for n in range(1, 16)}
            for p in my_picks:
                counts[p] += 1

            steps = 8
            chunk_size = max(1, len(comp_picks_list) // steps)
            for s in range(steps):
                sub = comp_picks_list[s * chunk_size : (s + 1) * chunk_size if s < steps - 1 else len(comp_picks_list)]
                for pair in sub:
                    counts[pair[0]] += 1
                    counts[pair[1]] += 1
                anim_status.info(f"🎲 개찰 진행 중... 참여업체 추첨번호 집계 중 ({min((s+1)*chunk_size, num_competitors)}/{num_competitors}개사 완료)")
                board_placeholder.markdown(
                    render_prep_cards_html(prep_dict, revealed=False, counts=counts, my_picks=my_picks),
                    unsafe_allow_html=True,
                )
                time.sleep(0.18)

            # 최다 추첨 상위 4개 번호 선정 (동률 시 무작위)
            sorted_nums = sorted(counts.keys(), key=lambda n: (counts[n], random.random()), reverse=True)
            top4 = sorted(sorted_nums[:4])

            # [애니메이션 2] 15개 예비가격 봉인 해제 및 상위 4개 확정
            anim_status.warning("🔓 15개 복수예비가격 봉인 해제! 최다 추첨 상위 4개 평균 산출 중...")
            board_placeholder.markdown(
                render_prep_cards_html(prep_dict, revealed=True, counts=counts, top4=top4, my_picks=my_picks),
                unsafe_allow_html=True,
            )
            time.sleep(0.5)
            anim_status.empty()

            # 예정가격, 확정 사정률, 낙찰하한선 계산
            plnprc = round(sum(prep_dict[n]["price"] for n in top4) / 4.0)
            final_rate = round((plnprc / game_base) * 100.0, 5)
            lower_limit_price = math.ceil((plnprc - game_a) * (game_lower / 100.0) + game_a)

            # 전체 참여업체(나 포함) 순위 판정
            all_entries = comp_bids + [{
                "업체명": "⭐ 우리 회사 (나)",
                "투찰금액": my_bid_price,
                "사정률": my_implied_rate,
                "is_me": True
            }]

            valid_entries = sorted([e for e in all_entries if e["투찰금액"] >= lower_limit_price], key=lambda x: x["투찰금액"])
            fail_entries = sorted([e for e in all_entries if e["투찰금액"] < lower_limit_price], key=lambda x: x["투찰금액"], reverse=True)

            my_rank = None
            ranked_rows = []
            for i, e in enumerate(valid_entries, start=1):
                e["순위"] = i
                e["판정"] = "🏆 1순위 낙찰" if i == 1 else f"{i}순위"
                e["하한선차이(원)"] = e["투찰금액"] - lower_limit_price
                if e["is_me"]:
                    my_rank = i
                ranked_rows.append(e)

            for i, e in enumerate(fail_entries, start=1):
                e["순위"] = -i
                e["판정"] = "❌ 하한선 미달"
                e["하한선차이(원)"] = e["투찰금액"] - lower_limit_price
                if e["is_me"]:
                    my_rank = -i
                ranked_rows.append(e)

            st.session_state["game_result"] = {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "name": game_name,
                "base_price": game_base,
                "competitors": num_competitors,
                "my_picks": list(my_picks),
                "counts": counts,
                "top4": top4,
                "plnprc": plnprc,
                "final_rate": final_rate,
                "lower_limit_price": lower_limit_price,
                "my_bid_price": my_bid_price,
                "my_rate": my_implied_rate,
                "diff_rate": round(my_implied_rate - final_rate, 5),
                "my_rank": my_rank,
                "ranked_df": pd.DataFrame(ranked_rows),
                "saved": False,
            }
            st.rerun()

    # 개찰 결과 출력 및 6단계(다시 해보기 / 결과 저장)
    res = st.session_state.get("game_result")
    if res:
        st.divider()
        st.markdown("### 🏁 모의 개찰 결과 발표")

        if res["my_rank"] == 1:
            st.balloons()
            st.success(f"🎉 **축하합니다! 총 {res['competitors'] + 1}개사 중 1순위 낙찰에 성공했습니다!** (낙찰하한선 대비 +{res['my_bid_price'] - res['lower_limit_price']:,}원)")
        elif res["my_rank"] > 1:
            st.info(f"👏 **통과! 총 {res['competitors'] + 1}개사 중 {res['my_rank']}순위입니다.** (하한선 대비 +{res['my_bid_price'] - res['lower_limit_price']:,}원 / 편차 {res['diff_rate']:+.4f}%)")
        else:
            st.error(f"💥 **아쉽습니다! 낙찰하한선 미달 탈락 ({res['my_rank']}순위)** — 하한선보다 **{abs(res['my_bid_price'] - res['lower_limit_price']):,}원** 낮게 쓰셨습니다. (편차 {res['diff_rate']:+.4f}%)")

        rm1, rm2, rm3, rm4 = st.columns(4)
        rm1.metric("당첨 예비가격 4개", ", ".join(f"{n}번" for n in res["top4"]))
        rm2.metric("확정 예정가격 (사정률)", f"{res['plnprc']:,}원", f"사정률 {res['final_rate']:.4f}%")
        rm3.metric("낙찰하한선", f"{res['lower_limit_price']:,}원")
        rm4.metric("나의 최종 순위", f"{res['my_rank']}위", f"편차 {res['diff_rate']:+.4f}%")

        # 상위 10개사 + 우리 회사 표 표시
        rdf = res["ranked_df"]
        top_part = rdf.head(10)
        my_part = rdf[rdf["is_me"] == True]
        show_rdf = pd.concat([top_part, my_part]).drop_duplicates(subset=["업체명"])
        st.dataframe(
            show_rdf[["순위", "판정", "업체명", "투찰금액", "사정률", "하한선차이(원)"]],
            use_container_width=True,
            hide_index=True
        )

        # 6단계: 다시 해보기 or 결과 저장
        st.markdown("#### 6️⃣ 다음 작업 선택")
        a1, a2 = st.columns(2)
        with a1:
            if st.button("🔄 다시 해보기 (새 예비가격으로 재도전)", use_container_width=True):
                st.session_state["game_prep"] = generate_15_prep_prices(game_base, spread_opt)
                st.session_state["game_result"] = None
                st.rerun()
        with a2:
            if st.button("💾 이번 모의입찰 결과 저장", type="primary", use_container_width=True, disabled=res.get("saved", False)):
                if "game_history" not in st.session_state:
                    st.session_state["game_history"] = []
                st.session_state["game_history"].append({
                    "실행시각": res["timestamp"],
                    "공사명": res["name"],
                    "경쟁사수": res["competitors"],
                    "내추첨번호": ", ".join(f"{n}번" for n in res["my_picks"]),
                    "당첨4개번호": ", ".join(f"{n}번" for n in res["top4"]),
                    "기초금액": res["base_price"],
                    "확정예정가격": res["plnprc"],
                    "확정사정률(%)": res["final_rate"],
                    "낙찰하한선": res["lower_limit_price"],
                    "내투찰금액": res["my_bid_price"],
                    "내사정률(%)": res["my_rate"],
                    "사정률편차(%)": res["diff_rate"],
                    "최종순위": res["my_rank"],
                })
                st.session_state["game_result"]["saved"] = True
                st.toast("모의입찰 결과가 저장되었습니다!", icon="💾")
                st.rerun()

    # 저장된 모의입찰 누적 기록
    if st.session_state.get("game_history"):
        st.divider()
        st.markdown("#### 📋 저장된 모의입찰 전적 기록")
        hist_df = pd.DataFrame(st.session_state["game_history"])
        win_cnt = int((hist_df["최종순위"] == 1).sum())
        pass_cnt = int((hist_df["최종순위"] > 0).sum())
        hm1, hm2, hm3 = st.columns(3)
        hm1.metric("총 저장 게임 수", f"{len(hist_df)}회")
        hm2.metric("1순위 낙찰 / 하한선 통과", f"{win_cnt}회 / {pass_cnt}회")
        hm3.metric("평균 사정률 편차", f"{hist_df['사정률편차(%)'].mean():+.4f}%")

        st.dataframe(hist_df, use_container_width=True, hide_index=True)
        st.download_button(
            label="📥 모의입찰 기록 엑셀(.xlsx) 다운로드",
            data=to_excel_bytes(hist_df, sheet_name="모의입찰기록"),
            file_name=f"모의입찰기록_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    # ==========================================
    # 기존 투찰금액 빠른 계산표 (유지)
    # ==========================================
    st.divider()
    with st.expander("🧮 사정률 구간별 빠른 투찰금액 계산표 보기", expanded=False):
        s1, s2, s3, s4 = st.columns(4)
        with s1:
            sim_base = st.number_input("기초금액 (원)", min_value=0, value=int(game_base), step=100000)
        with s2:
            sim_a = st.number_input("A값 (원)", min_value=0, value=int(game_a), step=10000)
        with s3:
            sim_lower = st.number_input("낙찰하한율 (%)", min_value=50.0, max_value=100.0, value=float(game_lower), format="%.3f")
        with s4:
            sim_rate = st.number_input("목표 예상 사정률 (%)", min_value=95.0, max_value=105.0, value=99.850, step=0.05, format="%.3f")

        rec_price = calc_bid_price(sim_base, sim_rate, sim_lower, sim_a)
        st.success(f"💰 목표 사정률 **{sim_rate:.3f}%** 기준 추천 투찰금액: **{rec_price:,}원** (소수점 올림 적용)")

        sim_rates = [round(sim_rate + step, 3) for step in [-0.3, -0.2, -0.1, 0.0, 0.1, 0.2, 0.3]]
        sim_table = pd.DataFrame([
            {
                "예상 사정률(%)": f"{r:.3f}%",
                "예상 예정가격(원)": f"{round(sim_base * r / 100):,}",
                "추천 투찰금액(원)": f"{calc_bid_price(sim_base, r, sim_lower, sim_a):,}",
                "기초대비 투찰률(%)": f"{(calc_bid_price(sim_base, r, sim_lower, sim_a) / sim_base * 100):.4f}%" if sim_base else "-"
            }
            for r in sim_rates
        ])
        st.table(sim_table)
