import os
import re
import io
import json
import time
import base64
import hashlib
import logging
import datetime as dt
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# ==============================================================================
# 1. 환경 변수 및 기본 설정 (실제 GitHub Secrets 이름 반영)
# ==============================================================================
logging.basicConfig(level=logging.INFO, format="[%(asctime)s] %(levelname)s: %(message)s")
logger = logging.getLogger("g2b_auto")

KST = dt.timezone(dt.timedelta(hours=9))
NOW_KST = dt.datetime.now(KST)
TODAY_STR = NOW_KST.strftime("%Y-%m-%d")
ONE_YEAR_AGO_STR = (NOW_KST - dt.timedelta(days=365)).strftime("%Y-%m-%d")
UPDATED_AT_STR = NOW_KST.strftime("%Y-%m-%d %H:%M")

# GitHub Secrets 호환 매칭
G2B_API_KEY = (
    os.environ.get("DATA_GO_KR_KEY")
    or os.environ.get("G2B_API_KEY")
    or ""
).strip()
GOOGLE_SHEET_ID = (
    os.environ.get("GOOGLE_SHEET_ID")
    or os.environ.get("SHEET_ID")
    or os.environ.get("SPREADSHEET_ID")
    or ""
).strip()
GOOGLE_DRIVE_FOLDER_ID = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "").strip()
GOOGLE_SA_JSON = (
    os.environ.get("GCP_SA_KEY")
    or os.environ.get("GOOGLE_SA_JSON")
    or ""
).strip()

ADMIN_SHEET_URL = f"https://docs.google.com/spreadsheets/d/{GOOGLE_SHEET_ID}/edit" if GOOGLE_SHEET_ID else "#"
OUTPUT_HTML_PATH = "index.html"

# API 안정화 설정
HTTP_TIMEOUT = 30
MAX_RETRIES = 3
MAX_WORKERS = 4
AWARD_RETENTION_DAYS = 365  # 무조건 현재 날짜 기준 1년

# 시트 이름 정의
SHEET_ORDER = "1. 발주계획"
SHEET_PRE = "2. 사전규격"
SHEET_BID = "3. 본규격"
SHEET_INTEREST = "4. 관심키워드"
SHEET_FAV = "5. 찜한공고"
SHEET_AWARD = "6. 낙찰결과"
SHEET_EXCLUDE = "제외키워드"

DEFAULT_INTEREST_KEYWORDS = ["KOICA", "EDCF", "ODA", "기자재", "서버", "네트워크", "방송", "스위치", "스토리지", "교육장비"]
DEFAULT_EXCLUDE_KEYWORDS = [
    "유지보수", "감리", "청소", "경비", "식자재", "급식", "간식", "폐기물", "시설관리",
    "도로공사", "조경", "약품", "의약품", "진료", "인쇄", "배관망", "제조시설", "막걸리",
    "위탁운영", "돌봄교실", "방과후", "소독", "세탁", "피복", "우유", "과일", "쌀"
]

# 정밀 분류 규칙 (유치원 간식 등 오분류 방지를 위해 '교육', '연구' 단독 매칭 금지)
CATEGORY_RULES = [
    ("ODA사업", ["koica", "edcf", "oda", "국제협력", "공적개발", "해외원조", "개도국", "베트남", "우즈베크", "르완다", "튀니지", "캄보디아", "인도네시아", "필리핀", "라오스", "네팔", "몽골"]),
    ("ICT·인프라", ["서버", "네트워크", "스위치", "라우터", "방화벽", "스토리지", "클라우드", "가상화", "정보시스템", "전산", "소프트웨어", "플랫폼", "데이터센터", "보안장비", "무선랜", "통신장비", "교환기", "전산장비", "솔루션"]),
    ("교육·연구장비", ["교육장비", "교육기자재", "연구장비", "실습장비", "실험장비", "실험기구", "분석기", "측정기", "현미경", "전자칠판", "기자재", "시뮬레이터", "아나토마지", "vr", "ar", "실습실", "강의실 구축", "기자재 구입"]),
    ("방송·영상·음향", ["방송장비", "영상장비", "음향장비", "방송", "영상", "음향", "카메라", "스튜디오", "led전광판", "프로젝터", "오디오", "마이크", "믹서", "송출", "중계"]),
]

# ==============================================================================
# 2. HTTP / Google Sheets / Google Drive 헬퍼
# ==============================================================================
def make_session():
    s = requests.Session()
    s.headers.update({"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) G2BMonitor/2.3"})
    return s


def http_get_json(session, url, params=None, retries=MAX_RETRIES):
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            resp = session.get(url, params=params, timeout=HTTP_TIMEOUT)
            resp.raise_for_status()
            return resp.json()
        except Exception as e:
            last_err = e
            logger.warning(f"API 요청 실패 ({attempt}/{retries}): {url} -> {e}")
            if attempt < retries:
                time.sleep(1.5 * attempt)
    logger.error(f"최종 API 요청 실패: {url} -> {last_err}")
    return None


def get_google_creds():
    if not GOOGLE_SA_JSON:
        logger.warning("GCP_SA_KEY가 비어 있습니다.")
        return None
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    raw = GOOGLE_SA_JSON.strip()
    info = json.loads(raw) if raw.startswith("{") else json.loads(base64.b64decode(raw).decode("utf-8"))
    return Credentials.from_service_account_info(info, scopes=scopes)


def get_gspread_client(creds):
    return gspread.authorize(creds) if creds else None


def get_drive_service(creds):
    if not creds or not GOOGLE_DRIVE_FOLDER_ID:
        return None
    try:
        return build("drive", "v3", credentials=creds, cache_discovery=False)
    except Exception as e:
        logger.warning(f"Google Drive 서비스 초기화 실패: {e}")
        return None


def upload_spec_to_drive(drive_svc, session, file_url, filename, cache_map):
    if not drive_svc or not GOOGLE_DRIVE_FOLDER_ID or not file_url:
        return file_url
    key = hashlib.md5(file_url.encode("utf-8")).hexdigest()[:12]
    if key in cache_map:
        return cache_map[key]

    try:
        resp = session.get(file_url, timeout=HTTP_TIMEOUT, stream=True)
        resp.raise_for_status()
        content = resp.content
        if len(content) == 0 or len(content) > 25 * 1024 * 1024:
            return file_url

        safe_name = re.sub(r'[\\/*?:"<>|]', "_", filename or f"spec_{key}.pdf")
        if "." not in safe_name:
            safe_name += ".pdf"

        q = f"'{GOOGLE_DRIVE_FOLDER_ID}' in parents and name = '{safe_name}' and trashed = false"
        existing = drive_svc.files().list(q=q, fields="files(id, webViewLink)", pageSize=1).execute().get("files", [])
        if existing:
            link = existing[0].get("webViewLink", file_url)
            cache_map[key] = link
            return link

        media = MediaIoBaseUpload(io.BytesIO(content), mimetype=resp.headers.get("Content-Type", "application/octet-stream"), resumable=False)
        meta = {"name": safe_name, "parents": [GOOGLE_DRIVE_FOLDER_ID]}
        created = drive_svc.files().create(body=meta, media_body=media, fields="id, webViewLink").execute()
        fid = created.get("id")
        try:
            drive_svc.permissions().create(fileId=fid, body={"type": "anyone", "role": "reader"}).execute()
        except Exception:
            pass
        link = created.get("webViewLink", f"https://drive.google.com/file/d/{fid}/view")
        cache_map[key] = link
        return link
    except Exception as e:
        logger.warning(f"규격서 드라이브 업로드 실패 ({filename}): {e}")
        return file_url


def ensure_worksheet(ss, title, headers):
    try:
        ws = ss.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = ss.add_worksheet(title=title, rows=200, cols=max(len(headers), 10))
        ws.update([headers])
    return ws


def read_keyword_sheet(ss, title, defaults):
    try:
        ws = ss.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = ss.add_worksheet(title=title, rows=100, cols=2)
        ws.update([["키워드"]] + [[k] for k in defaults])
        return defaults
    vals = ws.col_values(1)
    kws = [v.strip() for v in vals[1:] if v.strip()]
    return kws if kws else defaults


def safe_read_df(ss, title):
    try:
        ws = ss.worksheet(title)
        records = ws.get_all_records()
        return pd.DataFrame(records) if records else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


def safe_write_df(ss, title, df, headers):
    ws = ensure_worksheet(ss, title, headers)
    if df is None or df.empty:
        logger.info(f"[{title}] 데이터가 0건이므로 기존 시트를 덮어쓰지 않고 유지합니다.")
        return
    out = df.copy()
    for h in headers:
        if h not in out.columns:
            out[h] = ""
    out = out[headers].fillna("").astype(str)
    rows = [headers] + out.values.tolist()
    ws.clear()
    ws.update(rows, value_input_option="USER_ENTERED")


# ==============================================================================
# 3. 텍스트/숫자 정규화 및 정밀 분류 유틸
# ==============================================================================
def to_int(val):
    try:
        s = re.sub(r"[^\d.-]", "", str(val or ""))
        return int(float(s)) if s else 0
    except Exception:
        return 0


def to_float(val):
    try:
        s = re.sub(r"[^\d.-]", "", str(val or ""))
        return float(s) if s else None
    except Exception:
        return None


def norm_title(title):
    t = str(title or "").lower()
    t = re.sub(r"\[.*?\]|\(.*?\)", " ", t)
    t = re.sub(r"(구매|설치|구축|용역|사업|입찰|재공고|긴급|사전규격|공개|납품|위탁|제작|조달)", " ", t)
    t = re.sub(r"[^가-힣a-z0-9]", "", t)
    return t


def classify_category(title, agency=""):
    text = f"{title} {agency}".lower()
    for cat, words in CATEGORY_RULES:
        if any(w in text for w in words):
            return cat
    return "확인필요"


def is_excluded(title, exclude_kws):
    low = str(title or "").lower()
    combined = set([k.lower() for k in DEFAULT_EXCLUDE_KEYWORDS] + [k.lower() for k in (exclude_kws or []) if k.strip()])
    return any(k in low for k in combined)


def match_interest(title, agency, interest_kws):
    if not interest_kws:
        return ""
    text = f"{title} {agency}".lower()
    matched = [k for k in interest_kws if k.strip() and k.lower() in text]
    return ", ".join(matched)


def parse_date_only(s):
    s = str(s or "").strip()
    m = re.search(r"(\d{4})[-./]?(\d{2})[-./]?(\d{2})", s)
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}" if m else ""


# ==============================================================================
# 4. 나라장터(G2B) API 수집 로직 (실패·0건 원인 로깅 강화)
# ==============================================================================
def fetch_g2b_list(session, label, url, extra_params, num_rows=100):
    params = {
        "ServiceKey": G2B_API_KEY,
        "pageNo": 1,
        "numOfRows": num_rows,
        "type": "json",
    }
    params.update(extra_params)
    data = http_get_json(session, url, params=params)
    if not data:
        logger.warning(f"[{label}] 응답이 비어 있습니다.")
        return []
    header = data.get("response", {}).get("header", {})
    if header.get("resultCode") not in (None, "00"):
        logger.warning(f"[{label}] API 오류: {header.get('resultCode')} - {header.get('resultMsg')}")
        return []
    body = data.get("response", {}).get("body", {})
    items = body.get("items", [])
    if isinstance(items, dict):
        items = items.get("item", [])
    if isinstance(items, dict):
        items = [items]
    result = items if isinstance(items, list) else []
    logger.info(f"[{label}] 수집 완료: {len(result)}건")
    return result


def collect_all_g2b(session, interest_kws, exclude_kws, drive_svc):
    if not G2B_API_KEY:
        logger.warning("DATA_GO_KR_KEY가 없어 API 수집을 건너뜁니다.")
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    bgn_dt = (NOW_KST - dt.timedelta(days=7)).strftime("%Y%m%d0000")
    end_dt = NOW_KST.strftime("%Y%m%d2359")
    bgn_ym = (NOW_KST - dt.timedelta(days=30)).strftime("%Y%m")
    end_ym = (NOW_KST + dt.timedelta(days=60)).strftime("%Y%m")
    drive_cache = {}

    tasks = {
        "order_thng": ("https://apis.data.go.kr/1230000/ao/OrderPlanSttusService/getOrderPlanSttusListThng", {"inqryDiv": "1", "orderBgnYm": bgn_ym, "orderEndYm": end_ym}),
        "order_servc": ("https://apis.data.go.kr/1230000/ao/OrderPlanSttusService/getOrderPlanSttusListServc", {"inqryDiv": "1", "orderBgnYm": bgn_ym, "orderEndYm": end_ym}),
        "pre_thng": ("https://apis.data.go.kr/1230000/ao/HrcspSsstndrdInfoService/getPublicPrcureThngInfoThng", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
        "pre_servc": ("https://apis.data.go.kr/1230000/ao/HrcspSsstndrdInfoService/getPublicPrcureThngInfoServc", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
        "bid_thng": ("https://apis.data.go.kr/1230000/ad/BidPublicInfoService/getBidPblancListInfoThng", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
        "bid_servc": ("https://apis.data.go.kr/1230000/ad/BidPublicInfoService/getBidPblancListInfoServc", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
        "bid_frgcpt": ("https://apis.data.go.kr/1230000/ad/BidPublicInfoService/getBidPblancListInfoFrgcpt", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
        "award_thng": ("https://apis.data.go.kr/1230000/as/ScsbidInfoService/getScsbidListSttusThng", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
        "award_servc": ("https://apis.data.go.kr/1230000/as/ScsbidInfoService/getScsbidListSttusServc", {"inqryDiv": "1", "inqryBgnDt": bgn_dt, "inqryEndDt": end_dt}),
    }

    raw = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        fut_map = {ex.submit(fetch_g2b_list, session, key, url, params, 100): key for key, (url, params) in tasks.items()}
        for fut in as_completed(fut_map):
            key = fut_map[fut]
            try:
                raw[key] = fut.result()
            except Exception as e:
                logger.warning(f"수집 작업 실패 [{key}]: {e}")
                raw[key] = []

    def should_keep(title, agency, interest_kws):
        if not title or is_excluded(title, exclude_kws):
            return False
        # 관심키워드에 매칭되거나, 4대 핵심 사업분야로 분류된 경우만 수집
        if match_interest(title, agency, interest_kws):
            return True
        return classify_category(title, agency) != "확인필요"

    order_rows = []
    for k, biz_type in [("order_thng", "물품"), ("order_servc", "용역")]:
        for it in raw.get(k, []):
            title = str(it.get("bizNm", "")).strip()
            agency = str(it.get("orderInsttNm", "")).strip()
            if not should_keep(title, agency, interest_kws):
                continue
            budget = to_int(it.get("sumOrderAmt"))
            ym = f"{it.get('orderYear', '')}-{str(it.get('orderMnth', '')).zfill(2)}" if it.get("orderYear") else ""
            no = str(it.get("orderPlanUntyNo", ""))
            order_rows.append({
                "찜": "FALSE",
                "업무구분": biz_type,
                "사업분야": classify_category(title, agency),
                "관심키워드": match_interest(title, agency, interest_kws),
                "사업명": title,
                "수요기관": agency,
                "배정예산": budget,
                "발주시기": ym,
                "등록일시": str(it.get("nticeDt", ""))[:16],
                "공고번호": no,
                "링크": f"https://www.g2b.go.kr/link/PNPE027_01/single/?orderPlanUntyNo={no}" if no else "https://www.g2b.go.kr/",
            })

    pre_rows = []
    for k, biz_type in [("pre_thng", "물품"), ("pre_servc", "용역")]:
        for it in raw.get(k, []):
            title = str(it.get("prdctClsfcNoNm") or it.get("bsnsNm") or it.get("bizNm") or "").strip()
            agency = str(it.get("rlDminsttNm") or it.get("orderInsttNm") or "").strip()
            if not should_keep(title, agency, interest_kws):
                continue
            no = str(it.get("bfSpecRgstNo", ""))
            specs = []
            for idx in (1, 2, 3):
                s_url = str(it.get(f"specDocFileUrl{idx}", "") or "").strip()
                if s_url.startswith("http"):
                    final_url = upload_spec_to_drive(drive_svc, session, s_url, f"{title[:25]}_규격서{idx}", drive_cache)
                    specs.append(final_url)
                else:
                    specs.append("")
            pre_rows.append({
                "찜": "FALSE",
                "업무구분": biz_type,
                "사업분야": classify_category(title, agency),
                "관심키워드": match_interest(title, agency, interest_kws),
                "사업명": title,
                "수요기관": agency,
                "배정예산": to_int(it.get("asignBdgtAmt")),
                "규격공개일시": str(it.get("rcptDt", ""))[:16],
                "의견등록마감": str(it.get("opninRgstClseDt", ""))[:16],
                "규격서1": specs[0],
                "규격서2": specs[1],
                "규격서3": specs[2],
                "공고번호": no,
                "링크": f"https://www.g2b.go.kr/link/BFSP010_01/single/?bfSpecRgstNo={no}" if no else "https://www.g2b.go.kr/",
            })

    bid_rows = []
    for k, biz_type in [("bid_thng", "물품"), ("bid_servc", "용역"), ("bid_frgcpt", "외자")]:
        for it in raw.get(k, []):
            title = str(it.get("bidNtceNm", "")).strip()
            agency = str(it.get("dminsttNm") or it.get("ntceInsttNm") or "").strip()
            if not should_keep(title, agency, interest_kws):
                continue
            no = str(it.get("bidNtceNo", ""))
            ord_no = str(it.get("bidNtceOrd", "00"))
            specs = []
            for idx in (1, 2, 3):
                s_url = str(it.get(f"ntceSpecDocUrl{idx}", "") or "").strip()
                s_nm = str(it.get(f"ntceSpecFileNm{idx}", "") or f"{title[:25]}_규격서{idx}").strip()
                if s_url.startswith("http"):
                    final_url = upload_spec_to_drive(drive_svc, session, s_url, s_nm, drive_cache)
                    specs.append(final_url)
                else:
                    specs.append("")
            bid_rows.append({
                "찜": "FALSE",
                "업무구분": biz_type,
                "사업분야": classify_category(title, agency),
                "관심키워드": match_interest(title, agency, interest_kws),
                "사업명": title,
                "수요기관": agency,
                "배정예산": to_int(it.get("bdgtAmt") or it.get("presmptPrce")),
                "입찰마감일시": str(it.get("bidClseDt", ""))[:16],
                "개찰일시": str(it.get("opengDt", ""))[:16],
                "규격서1": specs[0],
                "규격서2": specs[1],
                "규격서3": specs[2],
                "공고번호": f"{no}-{ord_no}" if no else "",
                "링크": str(it.get("bidNtceDtlUrl") or "https://www.g2b.go.kr/"),
            })

    award_rows = []
    for k, biz_type in [("award_thng", "물품"), ("award_servc", "용역")]:
        for it in raw.get(k, []):
            title = str(it.get("bidNtceNm", "")).strip()
            agency = str(it.get("dminsttNm", "")).strip()
            if not should_keep(title, agency, interest_kws):
                continue
            no = str(it.get("bidNtceNo", ""))
            ord_no = str(it.get("bidNtceOrd", "00"))
            award_rows.append({
                "업무구분": biz_type,
                "사업분야": classify_category(title, agency),
                "사업명": title,
                "수요기관": agency,
                "개찰일": parse_date_only(it.get("rlOpengDt") or it.get("opengDt")),
                "낙찰업체": str(it.get("bidwinnrNm", "")).strip(),
                "낙찰금액": to_int(it.get("sucsfbidAmt")),
                "투찰률": to_float(it.get("sucsfbidRate")),
                "참가업체수": to_int(it.get("prtcptCnum")),
                "공고번호": f"{no}-{ord_no}" if no else "",
                "링크": "https://www.g2b.go.kr/",
            })

    df_order = pd.DataFrame(order_rows).drop_duplicates(subset=["공고번호", "사업명"]) if order_rows else pd.DataFrame()
    df_pre = pd.DataFrame(pre_rows).drop_duplicates(subset=["공고번호", "사업명"]) if pre_rows else pd.DataFrame()
    df_bid = pd.DataFrame(bid_rows).drop_duplicates(subset=["공고번호", "사업명"]) if bid_rows else pd.DataFrame()
    df_award = pd.DataFrame(award_rows).drop_duplicates(subset=["공고번호", "낙찰업체"]) if award_rows else pd.DataFrame()
    return df_order, df_pre, df_bid, df_award


# ==============================================================================
# 5. 양방향 찜하기 동기화 & 낙찰 누적 DB(1년) 병합
# ==============================================================================
def sync_favorites(ss, df_order, df_pre, df_bid):
    fav_headers = ["상태", "단계", "사업분야", "사업명", "수요기관", "금액", "마감/시기", "담당자", "소싱처", "내부메모", "공고번호", "링크"]
    old_fav = safe_read_df(ss, SHEET_FAV)
    old_order = safe_read_df(ss, SHEET_ORDER)
    old_pre = safe_read_df(ss, SHEET_PRE)
    old_bid = safe_read_df(ss, SHEET_BID)

    kept_in_fav = {}
    if not old_fav.empty and "공고번호" in old_fav.columns:
        for _, r in old_fav.iterrows():
            star = str(r.get("상태", "")).strip()
            no = str(r.get("공고번호", "")).strip()
            if no and star in ("★", "TRUE", "true", "찜"):
                kept_in_fav[no] = {
                    "담당자": str(r.get("담당자", "")),
                    "소싱처": str(r.get("소싱처", "")),
                    "내부메모": str(r.get("내부메모", "")),
                }

    checked_in_sheets, unchecked_in_sheets = set(), set()
    for df_old in (old_order, old_pre, old_bid):
        if not df_old.empty and "공고번호" in df_old.columns and "찜" in df_old.columns:
            for _, r in df_old.iterrows():
                no = str(r.get("공고번호", "")).strip()
                val = str(r.get("찜", "")).strip().upper()
                if no:
                    if val in ("TRUE", "★", "1"):
                        checked_in_sheets.add(no)
                    else:
                        unchecked_in_sheets.add(no)

    active_fav_nos = (set(kept_in_fav.keys()) | checked_in_sheets) - unchecked_in_sheets
    if not old_fav.empty:
        removed_from_fav = {
            str(r.get("공고번호", "")).strip()
            for _, r in old_fav.iterrows()
            if str(r.get("공고번호", "")).strip() and str(r.get("상태", "")).strip() not in ("★", "TRUE", "true", "찜")
        }
        active_fav_nos -= removed_from_fav

    fav_rows = []
    for stage, df_cur in [("발주계획", df_order), ("사전규격", df_pre), ("본규격", df_bid)]:
        if df_cur.empty:
            continue
        df_cur["찜"] = df_cur["공고번호"].astype(str).apply(lambda x: "TRUE" if x in active_fav_nos else "FALSE")
        for _, r in df_cur[df_cur["찜"] == "TRUE"].iterrows():
            no = str(r.get("공고번호", ""))
            memo_info = kept_in_fav.get(no, {"담당자": "", "소싱처": "", "내부메모": ""})
            dt_col = "발주시기" if stage == "발주계획" else ("의견등록마감" if stage == "사전규격" else "입찰마감일시")
            fav_rows.append({
                "상태": "★",
                "단계": stage,
                "사업분야": r.get("사업분야", ""),
                "사업명": r.get("사업명", ""),
                "수요기관": r.get("수요기관", ""),
                "금액": r.get("배정예산", 0),
                "마감/시기": r.get(dt_col, ""),
                "담당자": memo_info["담당자"],
                "소싱처": memo_info["소싱처"],
                "내부메모": memo_info["내부메모"],
                "공고번호": no,
                "링크": r.get("링크", ""),
            })

    df_fav = pd.DataFrame(fav_rows) if fav_rows else pd.DataFrame(columns=fav_headers)
    return df_fav, fav_headers


def merge_awards(old_df, new_df):
    award_headers = ["업무구분", "사업분야", "사업명", "수요기관", "개찰일", "낙찰업체", "낙찰금액", "투찰률", "참가업체수", "공고번호", "링크"]
    frames = []
    for f in (old_df, new_df):
        if f is not None and not f.empty:
            c = f.copy()
            for drop_col in ["기초/추정금액", "기초금액", "추정금액"]:
                if drop_col in c.columns:
                    c = c.drop(columns=[drop_col])
            frames.append(c)
    if not frames:
        return pd.DataFrame(columns=award_headers), award_headers

    merged = pd.concat(frames, ignore_index=True)
    for h in award_headers:
        if h not in merged.columns:
            merged[h] = ""
    merged = merged[award_headers]
    merged["개찰일"] = merged["개찰일"].apply(parse_date_only)
    merged["낙찰금액"] = merged["낙찰금액"].apply(to_int)
    merged["투찰률"] = merged["투찰률"].apply(to_float)
    merged["참가업체수"] = merged["참가업체수"].apply(to_int)

    merged = merged[(merged["개찰일"] == "") | (merged["개찰일"] >= ONE_YEAR_AGO_STR)]
    merged = merged.drop_duplicates(subset=["공고번호", "낙찰업체"], keep="last")
    merged = merged.sort_values("개찰일", ascending=False).reset_index(drop=True)
    return merged, award_headers


# ==============================================================================
# 6. 단계 연결 매핑 & 낙찰 통계
# ==============================================================================
def build_stage_chains(df_order, df_pre, df_bid):
    chains = {}

    def add_items(df, stage, dt_col):
        if df is None or df.empty:
            return
        for _, r in df.iterrows():
            key = norm_title(r.get("사업명", ""))
            if len(key) < 4:
                continue
            chains.setdefault(key, []).append({
                "stage": stage,
                "title": str(r.get("사업명", "")),
                "agency": str(r.get("수요기관", "")),
                "budget": to_int(r.get("배정예산", 0)),
                "date": str(r.get(dt_col, "")),
                "link": str(r.get("링크", "")),
            })

    add_items(df_order, "발주계획", "발주시기")
    add_items(df_pre, "사전규격", "규격공개일시")
    add_items(df_bid, "본규격", "입찰마감일시")

    linked = {}
    for k, items in chains.items():
        if len({it["stage"] for it in items}) >= 2:
            order_map = {"발주계획": 1, "사전규격": 2, "본규격": 3}
            linked[k] = sorted(items, key=lambda x: order_map.get(x["stage"], 9))
    return linked


def build_award_stats(df_award):
    if df_award is None or df_award.empty:
        return {
            "total_count": 0, "period_start": ONE_YEAR_AGO_STR, "period_end": TODAY_STR,
            "top_bidders": [], "by_category": [], "top_agencies": [],
            "rate_bins": [], "bidder_records": {}, "agency_records": {},
        }

    df = df_award.copy()
    bidder_records, agency_records = {}, {}
    for _, r in df.iterrows():
        rec = {
            "title": str(r.get("사업명", "")),
            "agency": str(r.get("수요기관", "")),
            "bidder": str(r.get("낙찰업체", "")),
            "date": str(r.get("개찰일", "")),
            "amount": to_int(r.get("낙찰금액", 0)),
            "rate": round(float(r["투찰률"]), 2) if pd.notna(r["투찰률"]) and r["투찰률"] is not None else None,
            "participants": to_int(r.get("참가업체수", 0)),
            "link": str(r.get("링크", "")),
        }
        if rec["bidder"]:
            bidder_records.setdefault(rec["bidder"], []).append(rec)
        if rec["agency"]:
            agency_records.setdefault(rec["agency"], []).append(rec)

    top_bidders = []
    for name, g in df[df["낙찰업체"].astype(str).str.strip() != ""].groupby("낙찰업체"):
        rates = [float(x) for x in g["투찰률"].dropna().tolist() if x > 0]
        top_bidders.append({
            "name": name, "count": int(len(g)),
            "total_amount": int(g["낙찰금액"].sum()),
            "avg_rate": round(sum(rates) / len(rates), 2) if rates else None,
        })
    top_bidders = sorted(top_bidders, key=lambda x: (x["total_amount"], x["count"]), reverse=True)[:10]

    by_category = []
    for cat, g in df.groupby("사업분야"):
        rates = [float(x) for x in g["투찰률"].dropna().tolist() if x > 0]
        parts = [int(x) for x in g["참가업체수"].dropna().tolist() if x > 0]
        by_category.append({
            "category": cat, "count": int(len(g)),
            "avg_rate": round(sum(rates) / len(rates), 2) if rates else None,
            "avg_participants": round(sum(parts) / len(parts), 1) if parts else None,
        })
    by_category = sorted(by_category, key=lambda x: x["count"], reverse=True)

    top_agencies = []
    for name, g in df[df["수요기관"].astype(str).str.strip() != ""].groupby("수요기관"):
        rates = [float(x) for x in g["투찰률"].dropna().tolist() if x > 0]
        top_agencies.append({
            "name": name, "count": int(len(g)),
            "total_amount": int(g["낙찰금액"].sum()),
            "avg_rate": round(sum(rates) / len(rates), 2) if rates else None,
        })
    top_agencies = sorted(top_agencies, key=lambda x: (x["count"], x["total_amount"]), reverse=True)[:10]

    bins = [("85% 미만", 0, 85), ("85~90%", 85, 90), ("90~95%", 90, 95), ("95~99%", 95, 99), ("99% 이상", 99, 200)]
    valid_rates = [float(x) for x in df["투찰률"].dropna().tolist() if x > 0]
    rate_bins = []
    for label, lo, hi in bins:
        cnt = sum(1 for v in valid_rates if lo <= v < hi)
        pct = round(cnt * 100 / len(valid_rates), 1) if valid_rates else 0
        rate_bins.append({"label": label, "count": cnt, "pct": pct})

    return {
        "total_count": int(len(df)),
        "period_start": ONE_YEAR_AGO_STR,
        "period_end": TODAY_STR,
        "top_bidders": top_bidders, "by_category": by_category,
        "top_agencies": top_agencies, "rate_bins": rate_bins,
        "bidder_records": bidder_records, "agency_records": agency_records,
    }


# ==============================================================================
# 7. macOS 스타일 HTML 생성 (접힘형 사이드바 + 이모지 제거 + 하단 관리자시트·달/해 아이콘)
# ==============================================================================
def df_to_records(df, stage_name, dt_col, linked_chains):
    if df is None or df.empty:
        return []
    recs = []
    for _, r in df.iterrows():
        title = str(r.get("사업명", ""))
        key = norm_title(title)
        chain = linked_chains.get(key, []) if key else []
        specs = []
        for idx in (1, 2, 3):
            u = str(r.get(f"규격서{idx}", "") or "").strip()
            if u.startswith("http"):
                specs.append({"label": f"규격서{idx}", "url": u})
        recs.append({
            "id": str(r.get("공고번호", "") or hashlib.md5(title.encode("utf-8")).hexdigest()[:10]),
            "stage": stage_name,
            "fav": str(r.get("찜", "")).upper() in ("TRUE", "★", "1"),
            "bizType": str(r.get("업무구분", "")),
            "category": str(r.get("사업분야", "확인필요")),
            "keyword": str(r.get("관심키워드", "")),
            "title": title,
            "agency": str(r.get("수요기관", "")),
            "budget": to_int(r.get("배정예산", r.get("금액", 0))),
            "date": str(r.get(dt_col, "")),
            "specs": specs,
            "link": str(r.get("링크", "#")),
            "chain": chain,
            "manager": str(r.get("담당자", "")),
            "sourcing": str(r.get("소싱처", "")),
            "memo": str(r.get("내부메모", "")),
        })
    return recs


def generate_html(df_order, df_pre, df_bid, df_fav, df_award):
    total_rows = sum(0 if d is None else len(d) for d in (df_order, df_pre, df_bid, df_award))
    if total_rows == 0 and os.path.exists(OUTPUT_HTML_PATH):
        logger.warning("수집·조회된 전체 데이터가 0건이므로 기존 index.html을 덮어쓰지 않고 보호합니다.")
        return

    linked_chains = build_stage_chains(df_order, df_pre, df_bid)
    order_recs = df_to_records(df_order, "발주계획", "발주시기", linked_chains)
    pre_recs = df_to_records(df_pre, "사전규격", "의견등록마감", linked_chains)
    bid_recs = df_to_records(df_bid, "본규격", "입찰마감일시", linked_chains)
    fav_recs = df_to_records(df_fav, "찜한공고", "마감/시기", linked_chains)

    interest_recs = [r for r in (order_recs + pre_recs) if r["keyword"]]
    interest_recs.sort(key=lambda x: x["date"], reverse=True)

    award_recs = []
    if df_award is not None and not df_award.empty:
        for _, r in df_award.iterrows():
            award_recs.append({
                "id": str(r.get("공고번호", "")),
                "bizType": str(r.get("업무구분", "")),
                "category": str(r.get("사업분야", "확인필요")),
                "title": str(r.get("사업명", "")),
                "agency": str(r.get("수요기관", "")),
                "date": str(r.get("개찰일", "")),
                "bidder": str(r.get("낙찰업체", "")),
                "amount": to_int(r.get("낙찰금액", 0)),
                "rate": round(float(r["투찰률"]), 2) if pd.notna(r["투찰률"]) and r["투찰률"] is not None else None,
                "participants": to_int(r.get("참가업체수", 0)),
                "link": str(r.get("링크", "#")),
            })

    stats = build_award_stats(df_award)

    cat_breakdown = {}
    for stage, recs in [("발주계획", order_recs), ("사전규격", pre_recs), ("본규격", bid_recs)]:
        for r in recs:
            c = r["category"] or "확인필요"
            cat_breakdown.setdefault(c, {"발주계획": 0, "사전규격": 0, "본규격": 0})
            cat_breakdown[c][stage] += 1

    payload = {
        "updatedAt": UPDATED_AT_STR,
        "today": TODAY_STR,
        "oneYearAgo": ONE_YEAR_AGO_STR,
        "adminSheetUrl": ADMIN_SHEET_URL,
        "order": order_recs,
        "pre": pre_recs,
        "bid": bid_recs,
        "interest": interest_recs,
        "fav": fav_recs,
        "award": award_recs,
        "stats": stats,
        "catBreakdown": cat_breakdown,
    }
    data_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0" />
<title>나라장터 공고 모니터링</title>
<style>
:root {{
  --bg: #f5f5f7;
  --surface: rgba(255, 255, 255, 0.88);
  --surface-solid: #ffffff;
  --sidebar-bg: rgba(246, 246, 248, 0.96);
  --border: rgba(0, 0, 0, 0.09);
  --text: #1d1d1f;
  --text-sub: #6e6e73;
  --accent: #007aff;
  --accent-soft: rgba(0, 122, 255, 0.11);
  --green: #34c759;
  --purple: #af52de;
  --shadow: 0 12px 36px rgba(0, 0, 0, 0.14);
  --shadow-sm: 0 2px 10px rgba(0, 0, 0, 0.05);
  --radius: 14px;
}}
[data-theme="dark"] {{
  --bg: #1c1c1e;
  --surface: rgba(44, 44, 46, 0.88);
  --surface-solid: #2c2c2e;
  --sidebar-bg: rgba(32, 32, 34, 0.96);
  --border: rgba(255, 255, 255, 0.12);
  --text: #f5f5f7;
  --text-sub: #a1a1a6;
  --accent: #0a84ff;
  --accent-soft: rgba(10, 132, 255, 0.22);
  --shadow: 0 14px 40px rgba(0, 0, 0, 0.45);
}}
* {{ box-sizing: border-box; -webkit-tap-highlight-color: transparent; }}
html, body {{
  margin: 0; padding: 0;
  font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Apple SD Gothic Neo", "Pretendard", "Malgun Gothic", sans-serif;
  background: var(--bg); color: var(--text); overflow-x: hidden;
}}

/* 접힘형(토글) 오버레이 사이드바 - PC/모바일 공통 */
.drawer-backdrop {{
  display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.32);
  z-index: 45; backdrop-filter: blur(2px);
}}
.drawer-backdrop.open {{ display: block; }}
.sidebar {{
  position: fixed; left: 0; top: 0; bottom: 0; width: 260px;
  background: var(--sidebar-bg);
  backdrop-filter: blur(24px); -webkit-backdrop-filter: blur(24px);
  border-right: 1px solid var(--border);
  box-shadow: var(--shadow);
  display: flex; flex-direction: column;
  transform: translateX(-100%); transition: transform .22s ease;
  z-index: 50;
}}
.sidebar.open {{ transform: translateX(0); }}
.sidebar-head {{
  display: flex; align-items: center; justify-content: space-between;
  padding: 16px 16px 12px; border-bottom: 1px solid var(--border);
}}
.sidebar-title {{ font-size: 14px; font-weight: 700; color: var(--text); }}
.close-drawer {{
  border: 0; background: transparent; color: var(--text-sub);
  font-size: 20px; cursor: pointer; padding: 0 6px; border-radius: 6px; line-height: 1.2;
}}
.close-drawer:hover {{ background: rgba(128,128,128,0.14); color: var(--text); }}
.sidebar-nav {{
  flex: 1; overflow-y: auto; padding: 10px 12px;
}}
.nav-group-label {{
  font-size: 11px; font-weight: 700; color: var(--text-sub);
  padding: 10px 10px 4px; letter-spacing: .04em;
}}
.nav-item {{
  display: flex; align-items: center; justify-content: space-between;
  width: 100%; border: 0; background: transparent; color: var(--text);
  padding: 9px 10px; border-radius: 9px; cursor: pointer;
  font-size: 14px; font-weight: 600; text-align: left; margin-bottom: 2px;
}}
.nav-item:hover {{ background: rgba(128,128,128,0.12); }}
.nav-item.active {{ background: var(--accent); color: #fff; }}
.nav-badge {{
  font-size: 11px; font-weight: 700; padding: 2px 7px; border-radius: 999px;
  background: rgba(128,128,128,0.15); color: var(--text-sub);
}}
.nav-item.active .nav-badge {{ background: rgba(255,255,255,0.28); color: #fff; }}

/* 사이드바 하단 고정 바 (관리자시트 열기 + 다크모드 아이콘) */
.sidebar-footer {{
  flex-shrink: 0;
  padding: 12px;
  border-top: 1px solid var(--border);
  display: flex; align-items: center; gap: 8px;
  background: var(--sidebar-bg);
}}
.admin-btn {{
  flex: 1; display: inline-flex; align-items: center; justify-content: center;
  height: 38px; padding: 0 10px; border-radius: 9px;
  border: 1px solid var(--border); background: var(--surface-solid);
  color: var(--text); font-size: 13.5px; font-weight: 600;
  text-decoration: none; white-space: nowrap;
}}
.admin-btn:hover {{ border-color: var(--accent); color: var(--accent); }}
.theme-icon-btn {{
  width: 38px; height: 38px; flex-shrink: 0;
  display: inline-flex; align-items: center; justify-content: center;
  border-radius: 9px; border: 1px solid var(--border);
  background: var(--surface-solid); color: var(--text); cursor: pointer;
}}
.theme-icon-btn:hover {{ border-color: var(--accent); color: var(--accent); }}

/* 메인 상단 */
.topbar {{
  position: sticky; top: 0; z-index: 30;
  background: var(--surface); backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
  border-bottom: 1px solid var(--border);
  padding: 14px 24px 10px;
}}
.topbar-inner {{ max-width: 1440px; margin: 0 auto; }}
.topbar-row {{ display: flex; align-items: center; justify-content: space-between; gap: 14px; flex-wrap: wrap; }}
.title-wrap {{ display: flex; align-items: center; gap: 12px; }}
.menu-toggle {{
  display: inline-flex; align-items: center; justify-content: center;
  border: 1px solid var(--border); background: var(--surface-solid);
  color: var(--text); border-radius: 10px; width: 38px; height: 38px;
  font-size: 18px; cursor: pointer; box-shadow: var(--shadow-sm);
}}
.menu-toggle:hover {{ border-color: var(--accent); color: var(--accent); }}
header h1 {{
  margin: 0; font-size: 26px; font-weight: 800; letter-spacing: -0.025em; line-height: 1.2;
}}
.update-info {{ margin: 4px 0 0; font-size: 12px; color: var(--text-sub); }}

.search-box {{ position: relative; width: 290px; max-width: 100%; }}
.search-box input {{
  width: 100%; height: 36px; padding: 0 56px 0 14px;
  border-radius: 999px; border: 1px solid var(--border);
  background: var(--surface-solid); color: var(--text); font-size: 13.5px; outline: none;
}}
.search-box input:focus {{ border-color: var(--accent); box-shadow: 0 0 0 3px var(--accent-soft); }}
.kbd-hint {{
  position: absolute; right: 10px; top: 50%; transform: translateY(-50%);
  font-size: 11px; color: var(--text-sub); border: 1px solid var(--border);
  border-radius: 5px; padding: 1px 5px; background: var(--bg);
}}

/* 세그먼티드 컨트롤 탭 */
.tabs-wrap {{
  margin-top: 12px; display: flex; gap: 4px; overflow-x: auto;
  background: rgba(128,128,128,0.11); padding: 4px; border-radius: 11px;
  scrollbar-width: none;
}}
.tabs-wrap::-webkit-scrollbar {{ display: none; }}
.tab-btn {{
  border: 0; background: transparent; color: var(--text-sub);
  padding: 8px 14px; border-radius: 8px; cursor: pointer;
  font-size: 14px; font-weight: 600; white-space: nowrap;
  display: inline-flex; align-items: center; gap: 6px; transition: all .15s;
}}
.tab-btn .cnt {{
  font-size: 11.5px; font-weight: 700; padding: 1px 7px; border-radius: 999px;
  background: rgba(128,128,128,0.16); color: var(--text-sub);
}}
.tab-btn.active {{
  background: var(--surface-solid); color: var(--text);
  box-shadow: 0 2px 8px rgba(0,0,0,0.11);
}}
.tab-btn.active .cnt {{ background: var(--accent-soft); color: var(--accent); }}
.tab-caption {{ margin-top: 7px; font-size: 12px; color: var(--text-sub); }}

/* 본문 */
.content {{ padding: 20px 24px 48px; max-width: 1440px; width: 100%; margin: 0 auto; }}
.card {{
  background: var(--surface-solid); border: 1px solid var(--border);
  border-radius: var(--radius); padding: 18px; box-shadow: var(--shadow-sm);
  margin-bottom: 16px;
}}
.card h2 {{ margin: 0 0 12px; font-size: 16px; font-weight: 700; }}

/* 홈 5개 KPI 카드 (이모지 없는 미니멀 카드) */
.kpi-grid {{
  display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 12px; margin-bottom: 16px;
}}
.kpi-card {{
  background: var(--surface-solid); border: 1px solid var(--border);
  border-radius: var(--radius); padding: 16px 18px; cursor: pointer;
  box-shadow: var(--shadow-sm); transition: transform .15s, border-color .15s;
  display: flex; flex-direction: column; gap: 6px;
}}
.kpi-card:hover {{ transform: translateY(-2px); border-color: var(--accent); }}
.kpi-lbl {{ font-size: 13px; font-weight: 600; color: var(--text-sub); }}
.kpi-val {{ font-size: 28px; font-weight: 800; letter-spacing: -0.025em; color: var(--text); }}
.kpi-sub {{ font-size: 12px; color: var(--accent); font-weight: 600; }}

.grid-2 {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; }}
.banner {{
  background: var(--accent-soft); border: 1px solid rgba(0,122,255,0.22);
  color: var(--text); border-radius: 12px; padding: 11px 14px;
  font-size: 13px; font-weight: 600; margin-bottom: 16px;
}}

/* 테이블 */
.table-wrap {{ overflow-x: auto; }}
table {{ width: 100%; border-collapse: collapse; font-size: 13.5px; }}
th, td {{ padding: 10px 11px; border-bottom: 1px solid var(--border); text-align: left; vertical-align: middle; }}
th {{ background: rgba(128,128,128,0.06); font-weight: 700; color: var(--text-sub); white-space: nowrap; font-size: 12.5px; }}
tr:last-child td {{ border-bottom: 0; }}
tr.is-read .item-title {{ opacity: 0.54; }}
.read-dot {{
  display: inline-block; width: 7px; height: 7px; border-radius: 50%;
  background: var(--green); margin-right: 5px; vertical-align: middle;
}}
.item-title {{ color: var(--text); font-weight: 600; text-decoration: none; cursor: pointer; }}
.item-title:hover {{ color: var(--accent); text-decoration: underline; }}

.badge {{
  display: inline-flex; align-items: center;
  font-size: 11.5px; font-weight: 700; padding: 2px 7px; border-radius: 6px;
  background: rgba(128,128,128,0.13); color: var(--text); white-space: nowrap;
}}
.badge.chain {{ background: rgba(175,82,222,0.14); color: var(--purple); cursor: pointer; border: 0; }}
.badge.kw {{ background: rgba(255,149,0,0.16); color: #b25e00; }}
[data-theme="dark"] .badge.kw {{ color: #ffb340; }}
.btn-xs {{
  border: 1px solid var(--border); background: var(--surface-solid); color: var(--text);
  font-size: 11.5px; font-weight: 600; padding: 3px 8px; border-radius: 6px;
  cursor: pointer; text-decoration: none; white-space: nowrap; display: inline-flex; align-items: center;
}}
.btn-xs:hover {{ border-color: var(--accent); color: var(--accent); }}
.link-btn {{
  border: 0; background: transparent; color: var(--accent);
  font-weight: 700; cursor: pointer; padding: 0; font-size: 13.5px; text-align: left;
}}
.link-btn:hover {{ text-decoration: underline; }}

/* 캘린더 */
.cal-layout {{ display: grid; grid-template-columns: 1.6fr 1fr; gap: 16px; }}
.cal-head {{ display: flex; align-items: center; justify-content: space-between; margin-bottom: 12px; }}
.cal-grid {{ display: grid; grid-template-columns: repeat(7, 1fr); gap: 6px; }}
.cal-dow {{ text-align: center; font-size: 12px; font-weight: 700; color: var(--text-sub); padding: 4px 0; }}
.cal-day {{
  min-height: 78px; border: 1px solid var(--border); border-radius: 10px;
  padding: 6px; font-size: 12px; background: var(--surface-solid);
  display: flex; flex-direction: column; justify-content: space-between;
}}
.cal-day.today {{ border-color: var(--accent); background: var(--accent-soft); }}
.cal-day .dot-cnt {{
  align-self: flex-start; font-size: 11px; font-weight: 700;
  padding: 1px 6px; border-radius: 999px; background: var(--accent); color: #fff;
}}

/* 투찰률 분포 막대 */
.bar-row {{ display: grid; grid-template-columns: 76px 1fr 88px; gap: 10px; align-items: center; margin-bottom: 10px; font-size: 13px; }}
.bar-track {{ height: 18px; background: rgba(128,128,128,0.14); border-radius: 6px; overflow: hidden; }}
.bar-fill {{ height: 100%; background: linear-gradient(90deg, #007aff, #5ac8fa); border-radius: 6px; }}

/* 모달 (전체 건수 스크롤 보장) & 토스트 */
.modal-bg {{
  display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.45);
  z-index: 100; align-items: center; justify-content: center; padding: 16px;
}}
.modal-bg.open {{ display: flex; }}
.modal {{
  width: min(880px, 100%); max-height: 86vh; overflow: hidden;
  background: var(--surface-solid); border-radius: 16px; box-shadow: 0 20px 60px rgba(0,0,0,0.3);
  display: flex; flex-direction: column; border: 1px solid var(--border);
}}
.modal-head {{
  flex-shrink: 0;
  padding: 14px 18px; border-bottom: 1px solid var(--border);
  display: flex; align-items: center; justify-content: space-between;
}}
.modal-body {{
  flex: 1; padding: 16px 18px; overflow-y: auto; -webkit-overflow-scrolling: touch;
}}
.toast {{
  position: fixed; bottom: 22px; left: 50%; transform: translateX(-50%);
  background: #1d1d1f; color: #fff; padding: 10px 18px; border-radius: 999px;
  font-size: 13px; font-weight: 600; z-index: 200; opacity: 0; pointer-events: none; transition: opacity .2s;
}}
.toast.show {{ opacity: 1; }}

@media (max-width: 960px) {{
  .kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
  .grid-2, .cal-layout {{ grid-template-columns: 1fr; }}
  .search-box {{ width: 100%; }}
  .kbd-hint {{ display: none; }}
  header h1 {{ font-size: 21px; }}
  .tab-btn {{ font-size: 13px; padding: 7px 11px; }}
  .topbar {{ padding: 12px 14px 8px; }}
  .content {{ padding: 14px 12px 36px; }}
}}
</style>
</head>
<body>
<div class="drawer-backdrop" id="drawerBackdrop"></div>
<aside class="sidebar" id="sidebar">
  <div class="sidebar-head">
    <span class="sidebar-title">메뉴</span>
    <button class="close-drawer" id="closeDrawer" aria-label="닫기">×</button>
  </div>
  <div class="sidebar-nav">
    <div class="nav-group-label">모니터링</div>
    <button class="nav-item active" data-tab="home">홈</button>
    <button class="nav-item" data-tab="order">1. 발주계획 <span class="nav-badge" id="sb-order">0</span></button>
    <button class="nav-item" data-tab="pre">2. 사전규격 <span class="nav-badge" id="sb-pre">0</span></button>
    <button class="nav-item" data-tab="bid">3. 본규격 <span class="nav-badge" id="sb-bid">0</span></button>
    <button class="nav-item" data-tab="interest">4. 관심키워드 사업 <span class="nav-badge" id="sb-interest">0</span></button>
    <button class="nav-item" data-tab="fav">5. 찜한공고 <span class="nav-badge" id="sb-fav">0</span></button>
    <div class="nav-group-label">데이터 · 분석</div>
    <button class="nav-item" data-tab="award">6. 낙찰결과 <span class="nav-badge" id="sb-award">0</span></button>
    <button class="nav-item" data-tab="stats">낙찰 통계</button>
    <button class="nav-item" data-tab="calendar">캘린더</button>
  </div>
  <div class="sidebar-footer">
    <a class="admin-btn" id="adminSheetLink" href="#" target="_blank" rel="noopener">관리자시트 열기</a>
    <button class="theme-icon-btn" id="themeBtn" aria-label="화면 테마 전환" title="다크모드/라이트모드 전환"></button>
  </div>
</aside>

<header class="topbar">
  <div class="topbar-inner">
    <div class="topbar-row">
      <div>
        <div class="title-wrap">
          <button class="menu-toggle" id="menuToggle" aria-label="메뉴 열기">☰</button>
          <h1>나라장터 공고 모니터링</h1>
        </div>
        <p class="update-info" id="updateInfo"></p>
      </div>
      <div class="search-box">
        <input type="text" id="globalSearch" placeholder="전체 공고·기관·낙찰 검색..." />
        <span class="kbd-hint">Ctrl+K</span>
      </div>
    </div>

    <nav class="tabs-wrap" id="topTabs">
      <button class="tab-btn active" data-tab="home">홈</button>
      <button class="tab-btn" data-tab="order">1. 발주계획 <span class="cnt" id="tb-order">0</span></button>
      <button class="tab-btn" data-tab="pre">2. 사전규격 <span class="cnt" id="tb-pre">0</span></button>
      <button class="tab-btn" data-tab="bid">3. 본규격 <span class="cnt" id="tb-bid">0</span></button>
      <button class="tab-btn" data-tab="interest">4. 관심키워드 사업 <span class="cnt" id="tb-interest">0</span></button>
      <button class="tab-btn" data-tab="fav">5. 찜한공고 <span class="cnt" id="tb-fav">0</span></button>
      <button class="tab-btn" data-tab="award">6. 낙찰결과 <span class="cnt" id="tb-award">0</span></button>
      <button class="tab-btn" data-tab="stats">낙찰 통계</button>
      <button class="tab-btn" data-tab="calendar">캘린더</button>
    </nav>
    <div class="tab-caption" id="tabCaption">현재 보기: 홈</div>
  </div>
</header>

<main class="content" id="appContent"></main>

<div class="modal-bg" id="modalBg">
  <div class="modal">
    <div class="modal-head">
      <strong id="modalTitle">상세 정보</strong>
      <button class="btn-xs" id="modalClose">닫기</button>
    </div>
    <div class="modal-body" id="modalBody"></div>
  </div>
</div>

<div class="toast" id="toast">공고 정보가 복사되었습니다.</div>

<script>
const DATA = {data_json};
const READ_KEY = "g2b_read_ids_v2";
let readIds = new Set(JSON.parse(localStorage.getItem(READ_KEY) || "[]"));
let currentTab = "home";
let searchQuery = "";
let calDate = new Date();

const MOON_SVG = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>';
const SUN_SVG = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="5"/><line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/><line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/></svg>';

const fmtWon = (n) => (n && Number(n) > 0) ? Number(n).toLocaleString("ko-KR") + "원" : "알수없음";
const esc = (s) => String(s || "").replace(/[&<>"']/g, m => ({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[m]));

function showToast(msg) {{
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.classList.add("show");
  setTimeout(() => el.classList.remove("show"), 1800);
}}

function setDrawer(open) {{
  document.getElementById("sidebar").classList.toggle("open", open);
  document.getElementById("drawerBackdrop").classList.toggle("open", open);
}}

function markRead(id) {{
  if (!id) return;
  readIds.add(String(id));
  localStorage.setItem(READ_KEY, JSON.stringify([...readIds].slice(-800)));
  render();
}}

// OS 기본 공유창(Web Share API) 우선 호출 + 미지원 브라우저 클립보드 복사 자동 전환
function shareNotice(title, category, agency, budget, dateStr, link) {{
  const url = link || "https://www.g2b.go.kr/";
  const text = `[${{title}}]\\n- 사업분야: ${{category || "-"}}\\n- 수요기관: ${{agency || "-"}}\\n- 배정예산: ${{fmtWon(budget)}}\\n- 마감/개찰일: ${{dateStr || "-"}}\\n- 링크: ${{url}}`;
  if (navigator.share) {{
    navigator.share({{ title: title, text: text, url: url }}).catch(() => {{}});
  }} else {{
    navigator.clipboard.writeText(text).then(() => showToast("공고 정보가 복사되었습니다."));
  }}
}}

function openModal(title, html) {{
  document.getElementById("modalTitle").textContent = title;
  document.getElementById("modalBody").innerHTML = html;
  document.getElementById("modalBg").classList.add("open");
}}
document.getElementById("modalClose").onclick = () => document.getElementById("modalBg").classList.remove("open");
document.getElementById("modalBg").onclick = (e) => {{ if (e.target.id === "modalBg") e.currentTarget.classList.remove("open"); }};

function openChainModal(encodedChain) {{
  const chain = JSON.parse(decodeURIComponent(encodedChain));
  const rows = chain.map(c => `
    <tr>
      <td><span class="badge">${{esc(c.stage)}}</span></td>
      <td>${{esc(c.title)}}</td>
      <td>${{esc(c.agency)}}</td>
      <td>${{esc(c.date || "-")}}</td>
      <td style="text-align:right"><strong>${{fmtWon(c.budget)}}</strong></td>
    </tr>`).join("");
  openModal("발주 → 사전 → 본규격 단계 연결 이력", `
    <div class="table-wrap"><table>
      <thead><tr><th>단계</th><th>사업명</th><th>수요기관</th><th>일정</th><th>예산/금액</th></tr></thead>
      <tbody>${{rows}}</tbody>
    </table></div>`);
}}

// 8건 제한 없이 전체 건수 출력 + 스크롤
function openHistoryModal(type, name) {{
  const map = type === "bidder" ? DATA.stats.bidder_records : DATA.stats.agency_records;
  const list = (map && map[name]) ? map[name] : [];
  const totalAmt = list.reduce((a, b) => a + (b.amount || 0), 0);
  const rates = list.filter(x => x.rate != null && x.rate > 0).map(x => x.rate);
  const avgRate = rates.length ? (rates.reduce((a,b)=>a+b,0)/rates.length).toFixed(2) + "%" : "알수없음";
  const dates = list.map(x => x.date).filter(Boolean).sort();
  const rangeStr = dates.length ? `${{dates[0]}} ~ ${{dates[dates.length-1]}}` : "-";

  const rows = list.map(r => `
    <tr>
      <td>${{esc(r.title)}}</td>
      <td>${{esc(type === "bidder" ? r.agency : r.bidder)}}</td>
      <td style="white-space:nowrap">${{esc(r.date || "-")}}</td>
      <td style="white-space:nowrap; text-align:right">${{fmtWon(r.amount)}}</td>
      <td style="white-space:nowrap">${{r.rate != null ? r.rate + "%" : "알수없음"}}</td>
    </tr>`).join("");

  const label = type === "bidder" ? `${{name}} 수주 이력 (전체 ${{list.length}}건)` : `${{name}} 발주 이력 (전체 ${{list.length}}건)`;
  const otherCol = type === "bidder" ? "수요기관" : "낙찰업체";
  openModal(label, `
    <div class="banner">기준 기간(1년): ${{DATA.oneYearAgo}} ~ ${{DATA.today}} · 수집된 개찰일 범위: ${{rangeStr}} · 총 ${{list.length}}건 · 총 낙찰금액 ${{fmtWon(totalAmt)}} · 평균 투찰률 ${{avgRate}}</div>
    <div class="table-wrap"><table>
      <thead><tr><th>사업명</th><th>${{otherCol}}</th><th>개찰일</th><th>낙찰금액</th><th>투찰률</th></tr></thead>
      <tbody>${{rows || '<tr><td colspan="5">표시할 이력이 없습니다.</td></tr>'}}</tbody>
    </table></div>`);
}}

function filterByQuery(list) {{
  if (!searchQuery) return list;
  const q = searchQuery.toLowerCase();
  return list.filter(r =>
    `${{r.title}} ${{r.agency}} ${{r.category}} ${{r.keyword || ""}} ${{r.bidder || ""}}`.toLowerCase().includes(q)
  );
}}

function renderNoticeTable(list, showFavCols=false) {{
  const filtered = filterByQuery(list);
  if (!filtered.length) return `<div class="card">표시할 공고가 없습니다.</div>`;
  const rows = filtered.map(r => {{
    const isRead = readIds.has(String(r.id));
    const specsHtml = (r.specs || []).map(s => `<a class="btn-xs" href="${{esc(s.url)}}" target="_blank" rel="noopener">${{esc(s.label)}}</a>`).join(" ");
    const chainBtn = (r.chain && r.chain.length >= 2)
      ? `<button class="badge chain" onclick="openChainModal('${{encodeURIComponent(JSON.stringify(r.chain))}}')">발주→사전→본</button>` : "";
    const kwBadge = r.keyword ? `<span class="badge kw">${{esc(r.keyword)}}</span>` : "";
    const shareArgs = [r.title, r.category, r.agency, r.budget, r.date, r.link]
      .map(x => typeof x === "number" ? x : `'${{esc(x).replace(/'/g,"\\\\'")}}'`).join(",");
    return `<tr class="${{isRead ? 'is-read' : ''}}">
      <td style="white-space:nowrap"><span class="badge">${{esc(r.category)}}</span></td>
      <td>
        ${{isRead ? '<span class="read-dot" title="읽음"></span>' : ''}}
        <a class="item-title" href="${{esc(r.link)}}" target="_blank" rel="noopener" onclick="markRead('${{esc(r.id)}}')">${{esc(r.title)}}</a>
        <div style="margin-top:4px; display:flex; gap:5px; flex-wrap:wrap">${{chainBtn}} ${{kwBadge}} ${{specsHtml}}</div>
      </td>
      <td>${{esc(r.agency)}}</td>
      <td style="white-space:nowrap; text-align:right">${{fmtWon(r.budget)}}</td>
      <td style="white-space:nowrap">${{esc(r.date || "-")}}</td>
      ${{showFavCols ? `<td>${{esc(r.manager || "-")}}</td><td>${{esc(r.sourcing || "-")}}</td><td>${{esc(r.memo || "-")}}</td>` : ""}}
      <td style="white-space:nowrap"><button class="btn-xs" onclick="shareNotice(${{shareArgs}})">공유</button></td>
    </tr>`;
  }}).join("");

  return `<div class="card"><div class="table-wrap"><table>
    <thead><tr>
      <th>사업분야</th><th>사업명 / 규격서</th><th>수요기관</th><th>배정예산</th><th>일정/마감</th>
      ${{showFavCols ? "<th>담당자</th><th>소싱처</th><th>내부메모</th>" : ""}}
      <th>공유</th>
    </tr></thead>
    <tbody>${{rows}}</tbody>
  </table></div></div>`;
}}

function renderHome() {{
  const kpis = [
    {{ tab:"order", label:"1. 발주계획", val:DATA.order.length }},
    {{ tab:"pre", label:"2. 사전규격", val:DATA.pre.length }},
    {{ tab:"bid", label:"3. 본규격", val:DATA.bid.length }},
    {{ tab:"interest", label:"4. 관심키워드 사업", val:DATA.interest.length }},
    {{ tab:"fav", label:"5. 찜한공고", val:DATA.fav.length }},
  ];
  const kpiHtml = kpis.map(k => `
    <div class="kpi-card" onclick="switchTab('${{k.tab}}')">
      <div class="kpi-lbl">${{k.label}}</div>
      <div class="kpi-val">${{k.val.toLocaleString()}}건</div>
      <div class="kpi-sub">목록 보기 →</div>
    </div>`).join("");

  const catRows = Object.entries(DATA.catBreakdown).map(([cat, c]) => `
    <tr>
      <td><strong>${{esc(cat)}}</strong></td>
      <td>${{c["발주계획"]}}건</td><td>${{c["사전규격"]}}건</td><td>${{c["본규격"]}}건</td>
    </tr>`).join("");

  const latestInterest = DATA.interest.slice(0, 8).map(r => `
    <tr>
      <td><span class="badge">${{esc(r.stage)}}</span></td>
      <td><a class="item-title" href="${{esc(r.link)}}" target="_blank" rel="noopener" onclick="markRead('${{esc(r.id)}}')">${{esc(r.title)}}</a></td>
      <td style="white-space:nowrap">${{esc(r.date || "-")}}</td>
    </tr>`).join("");

  return `
    <div class="kpi-grid">${{kpiHtml}}</div>
    <div class="grid-2">
      <div class="card">
        <h2>사업분야별 비중 (3단계 분리)</h2>
        <div class="table-wrap"><table>
          <thead><tr><th>사업분야</th><th>발주계획</th><th>사전규격</th><th>본규격</th></tr></thead>
          <tbody>${{catRows || '<tr><td colspan="4">데이터가 없습니다.</td></tr>'}}</tbody>
        </table></div>
      </div>
      <div class="card">
        <h2>4. 관심키워드 사업 최신 (발주·사전)</h2>
        <div class="table-wrap"><table>
          <thead><tr><th>단계</th><th>사업명</th><th>일정</th></tr></thead>
          <tbody>${{latestInterest || '<tr><td colspan="3">매칭된 관심키워드 사업이 없습니다.</td></tr>'}}</tbody>
        </table></div>
      </div>
    </div>`;
}}

function renderAwards() {{
  const filtered = filterByQuery(DATA.award);
  const rows = filtered.map(r => `
    <tr>
      <td><span class="badge">${{esc(r.category)}}</span></td>
      <td><a class="item-title" href="${{esc(r.link)}}" target="_blank" rel="noopener">${{esc(r.title)}}</a></td>
      <td><button class="link-btn" onclick="openHistoryModal('agency','${{esc(r.agency).replace(/'/g,"\\\\'")}}')">${{esc(r.agency)}}</button></td>
      <td style="white-space:nowrap">${{esc(r.date || "-")}}</td>
      <td><button class="link-btn" onclick="openHistoryModal('bidder','${{esc(r.bidder).replace(/'/g,"\\\\'")}}')">${{esc(r.bidder || "-")}}</button></td>
      <td style="white-space:nowrap; text-align:right">${{fmtWon(r.amount)}}</td>
      <td style="white-space:nowrap">${{r.rate != null ? r.rate + "%" : "알수없음"}}</td>
      <td style="white-space:nowrap">${{r.participants ? r.participants + "개사" : "-"}}</td>
    </tr>`).join("");
  return `<div class="card"><div class="table-wrap"><table>
    <thead><tr><th>사업분야</th><th>사업명</th><th>수요기관</th><th>개찰일</th><th>낙찰업체</th><th>낙찰금액</th><th>투찰률</th><th>참가업체</th></tr></thead>
    <tbody>${{rows || '<tr><td colspan="8">표시할 낙찰결과가 없습니다.</td></tr>'}}</tbody>
  </table></div></div>`;
}}

function renderStats() {{
  const s = DATA.stats;
  const bidderRows = s.top_bidders.map((b, i) => `
    <tr>
      <td>${{i+1}}</td>
      <td><button class="link-btn" onclick="openHistoryModal('bidder','${{esc(b.name).replace(/'/g,"\\\\'")}}')">${{esc(b.name)}}</button></td>
      <td>${{b.count}}건</td>
      <td style="text-align:right"><strong>${{fmtWon(b.total_amount)}}</strong></td>
      <td>${{b.avg_rate != null ? b.avg_rate + "%" : "알수없음"}}</td>
    </tr>`).join("");

  const catRows = s.by_category.map(c => `
    <tr>
      <td><strong>${{esc(c.category)}}</strong></td>
      <td>${{c.count}}건</td>
      <td>${{c.avg_rate != null ? c.avg_rate + "%" : "알수없음"}}</td>
      <td>${{c.avg_participants != null ? c.avg_participants + "개사" : "-"}}</td>
    </tr>`).join("");

  const agencyRows = s.top_agencies.map((a, i) => `
    <tr>
      <td>${{i+1}}</td>
      <td><button class="link-btn" onclick="openHistoryModal('agency','${{esc(a.name).replace(/'/g,"\\\\'")}}')">${{esc(a.name)}}</button></td>
      <td>${{a.count}}건</td>
      <td style="text-align:right">${{fmtWon(a.total_amount)}}</td>
    </tr>`).join("");

  const binRows = s.rate_bins.map(b => `
    <div class="bar-row">
      <span><strong>${{esc(b.label)}}</strong></span>
      <div class="bar-track"><div class="bar-fill" style="width:${{b.pct}}%"></div></div>
      <span style="text-align:right">${{b.count}}건 (${{b.pct}}%)</span>
    </div>`).join("");

  return `
    <div class="banner">집계 기준: 6. 낙찰결과 누적 DB · 기준 기간(1년): ${{s.period_start}} ~ ${{s.period_end}} (총 ${{s.total_count}}건)</div>
    <div class="grid-2">
      <div class="card">
        <h2>1순위 낙찰업체 TOP 10 (총 낙찰금액 순)</h2>
        <div class="table-wrap"><table>
          <thead><tr><th>순위</th><th>업체명 (클릭 시 이력)</th><th>건수</th><th>총 낙찰금액</th><th>평균 투찰률</th></tr></thead>
          <tbody>${{bidderRows || '<tr><td colspan="5">데이터 없음</td></tr>'}}</tbody>
        </table></div>
      </div>
      <div class="card">
        <h2>사업분야별 평균 투찰률 / 참가업체수</h2>
        <div class="table-wrap"><table>
          <thead><tr><th>사업분야</th><th>건수</th><th>평균 투찰률</th><th>평균 참가업체</th></tr></thead>
          <tbody>${{catRows || '<tr><td colspan="4">데이터 없음</td></tr>'}}</tbody>
        </table></div>
      </div>
      <div class="card">
        <h2>주요 발주기관 TOP 10 (클릭 시 이력)</h2>
        <div class="table-wrap"><table>
          <thead><tr><th>순위</th><th>수요기관</th><th>건수</th><th>총 낙찰금액</th></tr></thead>
          <tbody>${{agencyRows || '<tr><td colspan="4">데이터 없음</td></tr>'}}</tbody>
        </table></div>
      </div>
      <div class="card">
        <h2>투찰률 구간별 분포</h2>
        <div style="margin-top:8px">${{binRows}}</div>
      </div>
    </div>`;
}}

function renderCalendar() {{
  const y = calDate.getFullYear(), m = calDate.getMonth();
  const ymStr = `${{y}}-${{String(m+1).padStart(2,"0")}}`;
  const firstDay = new Date(y, m, 1).getDay();
  const lastDate = new Date(y, m+1, 0).getDate();

  const events = [...DATA.pre, ...DATA.bid].filter(r => String(r.date || "").startsWith(ymStr));
  const byDay = {{}};
  events.forEach(e => {{
    const d = parseInt(String(e.date).slice(8, 10), 10);
    if (!isNaN(d)) (byDay[d] = byDay[d] || []).push(e);
  }});

  let cells = ["일","월","화","수","목","금","토"].map(w => `<div class="cal-dow">${{w}}</div>`).join("");
  for (let i = 0; i < firstDay; i++) cells += `<div></div>`;
  for (let d = 1; d <= lastDate; d++) {{
    const ds = `${{ymStr}}-${{String(d).padStart(2,"0")}}`;
    const list = byDay[d] || [];
    cells += `<div class="cal-day ${{ds === DATA.today ? 'today' : ''}}">
      <strong>${{d}}</strong>
      ${{list.length ? `<span class="dot-cnt">${{list.length}}건</span>` : ''}}
    </div>`;
  }}

  const listRows = events.sort((a,b)=>a.date.localeCompare(b.date)).slice(0, 60).map(e => `
    <tr>
      <td style="white-space:nowrap">${{esc(e.date.slice(5,16))}}</td>
      <td><a class="item-title" href="${{esc(e.link)}}" target="_blank" rel="noopener">${{esc(e.title)}}</a></td>
    </tr>`).join("");

  return `
    <div class="cal-layout">
      <div class="card">
        <div class="cal-head">
          <h2 style="margin:0">${{y}}년 ${{m+1}}월 마감 일정</h2>
          <div style="display:flex; gap:6px">
            <button class="btn-xs" onclick="moveMonth(-1)">&lt;</button>
            <button class="btn-xs" onclick="moveMonth(0)">오늘</button>
            <button class="btn-xs" onclick="moveMonth(1)">&gt;</button>
          </div>
        </div>
        <div class="cal-grid">${{cells}}</div>
      </div>
      <div class="card" style="max-height:600px; overflow-y:auto">
        <h2>${{m+1}}월 마감 목록 (${{events.length}}건)</h2>
        <table><tbody>${{listRows || '<tr><td>해당 월 마감 공고가 없습니다.</td></tr>'}}</tbody></table>
      </div>
    </div>`;
}}

function moveMonth(delta) {{
  if (delta === 0) calDate = new Date();
  else calDate = new Date(calDate.getFullYear(), calDate.getMonth() + delta, 1);
  render();
}}

const TAB_LABELS = {{
  home: "홈", order: "1. 발주계획", pre: "2. 사전규격", bid: "3. 본규격",
  interest: "4. 관심키워드 사업", fav: "5. 찜한공고", award: "6. 낙찰결과",
  stats: "낙찰 통계", calendar: "캘린더"
}};

function switchTab(tab) {{
  currentTab = tab;
  document.querySelectorAll("[data-tab]").forEach(el => el.classList.toggle("active", el.dataset.tab === tab));
  document.getElementById("tabCaption").textContent = "현재 보기: " + (TAB_LABELS[tab] || tab);
  setDrawer(false);
  render();
}}

function render() {{
  const out = document.getElementById("appContent");
  if (currentTab === "home") out.innerHTML = renderHome();
  else if (currentTab === "order") out.innerHTML = renderNoticeTable(DATA.order);
  else if (currentTab === "pre") out.innerHTML = renderNoticeTable(DATA.pre);
  else if (currentTab === "bid") out.innerHTML = renderNoticeTable(DATA.bid);
  else if (currentTab === "interest") out.innerHTML = renderNoticeTable(DATA.interest);
  else if (currentTab === "fav") out.innerHTML = renderNoticeTable(DATA.fav, true);
  else if (currentTab === "award") out.innerHTML = renderAwards();
  else if (currentTab === "stats") out.innerHTML = renderStats();
  else if (currentTab === "calendar") out.innerHTML = renderCalendar();
}}

function applyTheme(t) {{
  document.documentElement.setAttribute("data-theme", t);
  localStorage.setItem("g2b_theme", t);
  document.getElementById("themeBtn").innerHTML = t === "dark" ? SUN_SVG : MOON_SVG;
}}

document.getElementById("updateInfo").textContent =
  `최종 갱신: ${{DATA.updatedAt}} · 평일 08:00~23:00 (매시 13·43분) / 주말·공휴일 09:00, 17:00 (하루 2회만 갱신)`;
document.getElementById("adminSheetLink").href = DATA.adminSheetUrl;
["order","pre","bid","interest","fav","award"].forEach(k => {{
  const n = DATA[k].length;
  const sEl = document.getElementById("sb-" + k); if (sEl) sEl.textContent = n;
  const tEl = document.getElementById("tb-" + k); if (tEl) tEl.textContent = n;
}});
document.querySelectorAll("[data-tab]").forEach(el => el.onclick = () => switchTab(el.dataset.tab));
document.getElementById("menuToggle").onclick = () => setDrawer(!document.getElementById("sidebar").classList.contains("open"));
document.getElementById("closeDrawer").onclick = () => setDrawer(false);
document.getElementById("drawerBackdrop").onclick = () => setDrawer(false);
document.getElementById("globalSearch").oninput = (e) => {{
  searchQuery = e.target.value.trim();
  if (currentTab === "home" && searchQuery) switchTab("bid");
  else render();
}};
document.addEventListener("keydown", (e) => {{
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {{
    e.preventDefault();
    document.getElementById("globalSearch").focus();
  }}
}});
applyTheme(localStorage.getItem("g2b_theme") || "light");
document.getElementById("themeBtn").onclick = () => {{
  applyTheme(document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark");
}};
render();
</script>
</body>
</html>"""
    with open(OUTPUT_HTML_PATH, "w", encoding="utf-8") as f:
        f.write(html)
    logger.info(f"HTML 생성 완료: {OUTPUT_HTML_PATH} (총 {total_rows}건)")


# ==============================================================================
# 8. 메인 실행
# ==============================================================================
def main():
    session = make_session()
    creds = get_google_creds()
    gc = get_gspread_client(creds)
    drive_svc = get_drive_service(creds)

    ss = gc.open_by_key(GOOGLE_SHEET_ID) if (gc and GOOGLE_SHEET_ID) else None
    interest_kws = read_keyword_sheet(ss, SHEET_INTEREST, DEFAULT_INTEREST_KEYWORDS) if ss else DEFAULT_INTEREST_KEYWORDS
    exclude_kws = read_keyword_sheet(ss, SHEET_EXCLUDE, DEFAULT_EXCLUDE_KEYWORDS) if ss else DEFAULT_EXCLUDE_KEYWORDS

    df_order, df_pre, df_bid, df_award_new = collect_all_g2b(session, interest_kws, exclude_kws, drive_svc)

    if ss:
        if df_order.empty:
            df_order = safe_read_df(ss, SHEET_ORDER)
        if df_pre.empty:
            df_pre = safe_read_df(ss, SHEET_PRE)
        if df_bid.empty:
            df_bid = safe_read_df(ss, SHEET_BID)

        old_award = safe_read_df(ss, SHEET_AWARD)
        df_award, award_headers = merge_awards(old_award, df_award_new)
        df_fav, fav_headers = sync_favorites(ss, df_order, df_pre, df_bid)

        safe_write_df(ss, SHEET_ORDER, df_order, ["찜","업무구분","사업분야","관심키워드","사업명","수요기관","배정예산","발주시기","등록일시","공고번호","링크"])
        safe_write_df(ss, SHEET_PRE, df_pre, ["찜","업무구분","사업분야","관심키워드","사업명","수요기관","배정예산","규격공개일시","의견등록마감","규격서1","규격서2","규격서3","공고번호","링크"])
        safe_write_df(ss, SHEET_BID, df_bid, ["찜","업무구분","사업분야","관심키워드","사업명","수요기관","배정예산","입찰마감일시","개찰일시","규격서1","규격서2","규격서3","공고번호","링크"])
        safe_write_df(ss, SHEET_FAV, df_fav, fav_headers)
        safe_write_df(ss, SHEET_AWARD, df_award, award_headers)
    else:
        df_award, _ = merge_awards(pd.DataFrame(), df_award_new)
        df_fav = pd.DataFrame()

    generate_html(df_order, df_pre, df_bid, df_fav, df_award)


if __name__ == "__main__":
    main()
