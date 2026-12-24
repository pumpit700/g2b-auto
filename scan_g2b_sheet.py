import os
import re
import json
import time
import datetime
import requests
import pandas as pd
import google.generativeai as genai
import gspread
from google.oauth2.service_account import Credentials
from concurrent.futures import ThreadPoolExecutor, as_completed

# ==========================================
# [설정] GitHub Secrets에서 자동으로 불러옵니다
# ==========================================
DATA_GO_KR_KEY = os.environ["DATA_GO_KR_KEY"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
GCP_SA_KEY_JSON = os.environ["GCP_SA_KEY"]
SPREADSHEET_ID = "1lPcUBQDdwrdaZKpRlFSV0x3jdPCjlgNk3AX6om5SCUI"
# ==========================================

t_start_all = time.time()
genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-2.5-flash")

# 한국 시간(KST) 기준 계산
KST = datetime.timezone(datetime.timedelta(hours=9))
today = datetime.datetime.now(KST)
cutoff_date = (today - datetime.timedelta(days=5)).date()
start_dt = (today - datetime.timedelta(days=5)).strftime("%Y%m%d0000")
end_dt = today.strftime("%Y%m%d2359")
start_ym = (today - datetime.timedelta(days=5)).strftime("%Y%m")
end_ym = (today + datetime.timedelta(days=180)).strftime("%Y%m")

# HTTP 연결 재사용 세션
HTTP_SESSION = requests.Session()
adapter = requests.adapters.HTTPAdapter(pool_connections=12, pool_maxsize=12)
HTTP_SESSION.mount("https://", adapter)

UNQUOTED_KEY = requests.utils.unquote(DATA_GO_KR_KEY)

def fetch_g2b_api(base_url, api_path, category_name, extra_params=None):
    url = f"{base_url}/{api_path}"
    params = {
        "serviceKey": UNQUOTED_KEY,
        "numOfRows": "999",
        "pageNo": "1",
        "inqryDiv": "1",
        "inqryBgnDt": start_dt,
        "inqryEndDt": end_dt,
        "type": "json"
    }
    if extra_params:
        params.update(extra_params)
    try:
        res = HTTP_SESSION.get(url, params=params, timeout=10)
        data = res.json()
        header = data.get("response", {}).get("header", {})
        if header.get("resultCode") != "00":
            return []
        items = data.get("response", {}).get("body", {}).get("items", [])
        if isinstance(items, dict):
            items = [items]
        for item in items:
            item["업무구분"] = category_name
        return items
    except Exception as e:
        print(f"   [{category_name}] 수집 지연/생략: {e}")
        return []

keywords = (
    "방송", "음향", "영상", "ICT", "네트워크", "서버", "인프라", "장비", "기자재", "구축",
    "ODA", "코이카", "KOICA", "수출입은행", "EDCF", "무상원조", "대외경제협력기금", "개도국", "해외조달", "한국국제협력단",
    "시스템", "스튜디오", "강의실", "실험"
)
exclude_keywords = ("유지보수", "감리")

def match_keywords(title, org=""):
    title_upper = str(title).upper()
    if any(ex in title_upper for ex in exclude_keywords):
        return False
    combined = f"{title} {org}".upper()
    return any(k.upper() in combined for k in keywords)

def fallback_classify(title, org=""):
    t = f"{title} {org}".upper()
    if any(k in t for k in exclude_keywords):
        return {"사업분야": "제외", "세부분류": ""}
    if any(k in t for k in ("ODA", "코이카", "KOICA", "수출입은행", "EDCF", "무상원조", "대외경제협력기금", "개도국", "해외조달", "한국국제협력단")):
        return {"사업분야": "ODA사업", "세부분류": "ODA조달"}
    if any(k in t for k in ("서버", "GPU", "스토리지")):
        return {"사업분야": "ICT·인프라", "세부분류": "서버"}
    if any(k in t for k in ("네트워크", "스위치", "방화벽", "통신", "ICT")):
        return {"사업분야": "ICT·인프라", "세부분류": "네트워크"}
    if any(k in t for k in ("방송", "음향", "영상", "스튜디오", "전광판", "LED")):
        return {"사업분야": "방송·영상·음향", "세부분류": "방송·음향"}
    if any(k in t for k in ("실험", "실습", "현미경", "분석기", "측정", "기자재", "강의실", "시뮬레이션")):
        return {"사업분야": "교육·연구장비", "세부분류": "실험·교육장비"}
    if any(k in t for k in ("의료", "검사", "진단", "병원", "X선")):
        return {"사업분야": "교육·연구장비", "세부분류": "의료·검사장비"}
    if any(k in t for k in ("시스템", "플랫폼", "인프라", "구축")):
        return {"사업분야": "ICT·인프라", "세부분류": "통합시스템"}
    return {"사업분야": "확인필요", "세부분류": "기타장비"}

def _classify_batch(batch_texts):
    prompt = f"""
    공공조달 입찰 분석 전문가로서 아래 목록을 타겟 사업으로 분류하세요.
    [타겟] 방송·영상·음향 / ICT·인프라 / 교육·연구장비 / ODA사업
    [제외] 단순 유지보수 용역, 감리 사업은 반드시 "제외"
    JSON 배열로만 답변: [{{"index": 0, "사업분야": "ICT·인프라", "세부분류": "서버"}}]
    [목록]
    {json.dumps(list(enumerate(batch_texts)), ensure_ascii=False)}
    """
    try:
        response = model.generate_content(prompt)
        text = response.text.strip()
        if "```" in text:
            text = text.split("```")[1]
            if text.startswith("json"):
                text = text[4:]
        parsed = json.loads(text.strip())
        return {
            batch_texts[item["index"]]: {
                "사업분야": item.get("사업분야", "확인필요"),
                "세부분류": item.get("세부분류", "")
            }
            for item in parsed
            if item.get("index") is not None and 0 <= item["index"] < len(batch_texts)
        }
    except Exception:
        return {}

# ==========================================
# 1. 나라장터 전체 API 병렬 동시 수집
# ==========================================
print("1. 나라장터 API 동시 수집 중...")
plan_base = "https://apis.data.go.kr/1230000/ao/OrderPlanSttusService"
plan_extra = {"orderBgnYm": start_ym, "orderEndYm": end_ym}
prespec_base = "https://apis.data.go.kr/1230000/ao/HrcspSsstndrdInfoService"
bid_base = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService02"

tasks = {
    "plan_thng": (plan_base, "getOrderPlanSttusListThng", "물품", plan_extra),
    "plan_servc": (plan_base, "getOrderPlanSttusListServc", "용역", plan_extra),
    "plan_frgcpt": (plan_base, "getOrderPlanSttusListFrgcpt", "외자", plan_extra),
    "pre_thng": (prespec_base, "getPublicPrcureThngInfoThng", "물품", None),
    "pre_servc": (prespec_base, "getPublicPrcureThngInfoServc", "용역", None),
    "pre_frgcpt": (prespec_base, "getPublicPrcureThngInfoFrgcpt", "외자", None),
    "bid_thng": (bid_base, "getBidPblancListInfoThng02", "물품", None),
    "bid_servc": (bid_base, "getBidPblancListInfoServc02", "용역", None),
    "bid_frgcpt": (bid_base, "getBidPblancListInfoFrgcpt02", "외자", None),
}

results_map = {}
with ThreadPoolExecutor(max_workers=9) as executor:
    future_to_key = {executor.submit(fetch_g2b_api, *args): key for key, args in tasks.items()}
    for future in as_completed(future_to_key):
        key = future_to_key[future]
        try:
            results_map[key] = future.result()
        except Exception:
            results_map[key] = []

raw_plans = results_map.get("plan_thng", []) + results_map.get("plan_servc", []) + results_map.get("plan_frgcpt", [])
raw_prespec = results_map.get("pre_thng", []) + results_map.get("pre_servc", []) + results_map.get("pre_frgcpt", [])
raw_bids = results_map.get("bid_thng", []) + results_map.get("bid_servc", []) + results_map.get("bid_frgcpt", [])

# ==========================================
# 2. 타겟 사업 분류
# ==========================================
print("2. 타겟 사업 분류 중...")
filtered_plans = [p for p in raw_plans if match_keywords(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""), p.get("orderInsttNm", "") or p.get("dminsttNm", ""))]
filtered_prespec = [p for p in raw_prespec if match_keywords(p.get("prdctClsfcNoNm", "") or p.get("bizNm", ""), p.get("orderInsttNm", ""))]
filtered_bids = [b for b in raw_bids if match_keywords(b.get("bidNtceNm", ""), b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))]

plan_texts = [f"{p.get('bizNm', '') or p.get('prdctClsfcNoNm', '')} (기관: {p.get('orderInsttNm', '') or p.get('dminsttNm', '')})" for p in filtered_plans]
pre_texts = [f"{p.get('prdctClsfcNoNm', '') or p.get('bizNm', '')} (기관: {p.get('orderInsttNm', '')})" for p in filtered_prespec]
bid_texts = [f"{b.get('bidNtceNm', '')} (기관: {b.get('ntceInsttNm', '') or b.get('dminsttNm', '')})" for b in filtered_bids]

ai_cache = {}
all_texts = list(set(plan_texts + pre_texts + bid_texts))
if all_texts:
    batches = [all_texts[i:i+200] for i in range(0, len(all_texts), 200)]
    with ThreadPoolExecutor(max_workers=min(4, len(batches))) as ex:
        for res in ex.map(_classify_batch, batches):
            ai_cache.update(res)

plan_results = []
for p, txt in zip(filtered_plans, plan_texts):
    title = p.get("bizNm", "") or p.get("prdctClsfcNoNm", "")
    org = p.get("orderInsttNm", "") or p.get("dminsttNm", "")
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        plan_results.append({
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": p.get("업무구분", ""),
            "발주계획번호": p.get("orderPlanNo", "") or p.get("orderPlanUntyNo", ""),
            "사업명": title,
            "수요기관": org,
            "담당자": p.get("ofclNm", ""),
            "진행일자": str(p.get("nticeDt", "") or p.get("rgstDt", "")).strip(),
            "발주시기": f"{p.get('orderYear', '')}/{p.get('orderMnth', '')}".strip("/"),
            "예산금액": str(p.get("sumOrderAmt", "") or p.get("asignBdgtAmt", "")).strip()
        })
plan_results.sort(key=lambda x: x.get("진행일자", ""), reverse=True)

prespec_results = []
for p, txt in zip(filtered_prespec, pre_texts):
    title = p.get("prdctClsfcNoNm", "") or p.get("bizNm", "")
    org = p.get("orderInsttNm", "")
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        prespec_results.append({
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": p.get("업무구분", ""),
            "사전규격등록번호": str(p.get("bfSpecRgstNo", "")).strip(),
            "품명/사업명": title,
            "발주기관": org,
            "배정예산액": str(p.get("asignBdgtAmt", "")).strip(),
            "규격공개일시": str(p.get("rgstDt", "")).strip(),
            "의견등록마감일": str(p.get("opninRgstClseDt", "")).strip(),
            "규격서링크1": str(p.get("specDocFileUrl1", "")).strip()
        })
prespec_results.sort(key=lambda x: x.get("규격공개일시", ""), reverse=True)

bid_results = []
for b, txt in zip(filtered_bids, bid_texts):
    title = str(b.get("bidNtceNm", ""))
    org = str(b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        bid_results.append({
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": b.get("업무구분", ""),
            "공고번호": f"{b.get('bidNtceNo', '')}-{b.get('bidNtceOrd', '')}",
            "공고명": title,
            "발주/수요기관": org,
            "추정가격": str(b.get("presmptPrce", "") or b.get("asignBdgtAmt", "")).strip(),
            "공고일시": str(b.get("bidNtceDt", "")).strip(),
            "마감일시": str(b.get("bidClseDt", "")).strip(),
            "공고링크": str(b.get("bidNtceUrl", "")).strip(),
            "규격서링크1": str(b.get("ntceSpecDocUrl1", "")).strip()
        })
bid_results.sort(key=lambda x: x.get("공고일시", ""), reverse=True)

# ==========================================
# 3. 구글 시트 업데이트
# ==========================================
print("3. 구글 시트 업데이트 중...")
sa_info = json.loads(GCP_SA_KEY_JSON)
scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
creds = Credentials.from_service_account_info(sa_info, scopes=scopes)
gc = gspread.authorize(creds)
sh = gc.open_by_key(SPREADSHEET_ID)

def update_sheet_tab(tab_name, data_list):
    try:
        ws = sh.worksheet(tab_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=tab_name, rows="100", cols="20")
    ws.clear()
    if data_list:
        df = pd.DataFrame(data_list).fillna("")
        rows = [df.columns.tolist()] + df.astype(str).values.tolist()
        ws.update(rows)
    else:
        ws.update([["안내"], [f"최근 5일 이내 수집된 항목 없음 (업데이트: {today.strftime('%Y-%m-%d %H:%M')})"]])

update_sheet_tab("1. 발주계획", plan_results)
update_sheet_tab("2. 사전규격", prespec_results)
update_sheet_tab("3. 본규격", bid_results)

print(f"전체 완료! ({time.time() - t_start_all:.1f}초) - 최종 업데이트: {today.strftime('%Y-%m-%d %H:%M KST')}")
