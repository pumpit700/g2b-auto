import os
import re
import json
import time
import datetime
import requests
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
import google.generativeai as genai
from concurrent.futures import ThreadPoolExecutor, as_completed

# ==========================================
# [환경변수] GitHub Secrets에서 자동 로드
# ==========================================
DATA_GO_KR_KEY = os.environ.get("DATA_GO_KR_KEY", "")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")
GCP_SA_KEY = os.environ.get("GCP_SA_KEY", "")
SPREADSHEET_NAME = "나라장터_공고_모니터링"
# ==========================================

t_start_all = time.time()
genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-2.5-flash")

today = datetime.datetime.now()
cutoff_date = (today - datetime.timedelta(days=5)).date()
start_dt = (today - datetime.timedelta(days=5)).strftime("%Y%m%d0000")
end_dt = today.strftime("%Y%m%d2359")
start_ym = (today - datetime.timedelta(days=5)).strftime("%Y%m")
end_ym = (today + datetime.timedelta(days=180)).strftime("%Y%m")

# HTTP 연결 재사용(Keep-Alive) 세션
HTTP_SESSION = requests.Session()
adapter = requests.adapters.HTTPAdapter(pool_connections=12, pool_maxsize=12)
HTTP_SESSION.mount("https://", adapter)

# ==========================================
# 구글 시트 인증 및 연결
# ==========================================
def connect_gsheet():
    creds_dict = json.loads(GCP_SA_KEY)
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    gc = gspread.authorize(creds)
    sh = gc.open(SPREADSHEET_NAME)
    return sh

def get_or_create_clean_ws(sh, title, rows=200, cols=20):
    try:
        ws = sh.worksheet(title)
        return ws
    except gspread.WorksheetNotFound:
        return sh.add_worksheet(title=title, rows=rows, cols=cols)

# ==========================================
# 공통 유틸
# ==========================================
def parse_date_safe(val):
    digits = re.sub(r"[^0-9]", "", str(val or ""))
    if len(digits) >= 8:
        try:
            return datetime.datetime.strptime(digits[:8], "%Y%m%d").date()
        except ValueError:
            return None
    return None

def norm_title_key(text):
    t = re.sub(r"\([^)]*\)", "", str(text or ""))
    t = re.sub(r"\[[^\]]*\]", "", t)
    return re.sub(r"[^\w]", "", t).upper()

def extract_key_from_row(row_dict):
    for no_col in ("공고번호", "사전규격등록번호", "발주계획번호", "공고/등록번호"):
        val = str(row_dict.get(no_col, "") or "").strip()
        if val and val.lower() != "nan":
            return f"NO:{val}"
    for t_col in ("공고명", "품명/사업명", "사업명"):
        val = str(row_dict.get(t_col, "") or "").strip()
        if val and val.lower() != "nan":
            return f"TITLE:{norm_title_key(val)}"
    return ""

def is_favorited(row_key, title, fav_keys, fav_title_keys):
    if row_key and row_key in fav_keys:
        return True
    t_key = norm_title_key(title)
    return bool(t_key and t_key in fav_title_keys)

def clean_val(v):
    if pd.isna(v):
        return ""
    if isinstance(v, (int, float)):
        return v
    return str(v)

# ==========================================
# 구글 시트 기반 영구 찜(★) 동기화 & 관심키워드 로드
# ==========================================
def load_and_sync_favorites_gsheet(sh):
    fav_records = []
    try:
        ws_fav = sh.worksheet("5. 찜한공고")
        existing_rows = ws_fav.get_all_records()
        for r in existing_rows:
            if r.get("사업명") or r.get("공고/등록번호"):
                key = extract_key_from_row(r)
                if key:
                    r["고유키"] = key
                    fav_records.append(r)
    except Exception:
        pass

    existing_keys = {str(r.get("고유키", "")) for r in fav_records if r.get("고유키")}
    newly_added = 0

    for sname in ("1. 발주계획", "2. 사전규격", "3. 본규격"):
        try:
            ws = sh.worksheet(sname)
            rows = ws.get_all_records()
        except Exception:
            continue

        for rd in rows:
            mark = str(rd.get("찜", "") or "").strip()
            if not mark or mark.lower() == "nan":
                continue
            key = extract_key_from_row(rd)
            if not key or key in existing_keys:
                continue
            existing_keys.add(key)
            fav_records.append({
                "찜": "★",
                "찜한일시": today.strftime("%Y-%m-%d %H:%M"),
                "원본시트": sname,
                "사업분야": str(rd.get("사업분야", "") or ""),
                "업무구분": str(rd.get("업무구분", "") or ""),
                "공고/등록번호": str(rd.get("공고번호") or rd.get("사전규격등록번호") or rd.get("발주계획번호") or "").strip(),
                "사업명": str(rd.get("공고명") or rd.get("품명/사업명") or rd.get("사업명") or "").strip(),
                "발주/수요기관": str(rd.get("발주/수요기관") or rd.get("발주기관") or rd.get("수요기관") or "").strip(),
                "예산/추정가격": rd.get("추정가격") or rd.get("배정예산액") or rd.get("예산금액") or "",
                "등록일시": str(rd.get("공고일시") or rd.get("규격공개일시") or rd.get("진행일자") or "").strip(),
                "마감/발주시기": str(rd.get("마감일시") or rd.get("의견등록마감일") or rd.get("발주시기") or "").strip(),
                "링크": str(rd.get("공고링크") or rd.get("규격서링크1") or "").strip(),
                "고유키": key,
            })
            newly_added += 1

    df_fav = pd.DataFrame(fav_records).drop_duplicates(subset=["고유키"], keep="first") if fav_records else pd.DataFrame()
    fav_keys = set(df_fav["고유키"].astype(str).tolist()) if not df_fav.empty else set()
    fav_title_keys = {
        norm_title_key(t)
        for t in (df_fav["사업명"].astype(str).tolist() if not df_fav.empty and "사업명" in df_fav.columns else [])
        if norm_title_key(t)
    }
    print(f"   -> 찜한 공고 동기화 완료 (총 {len(df_fav)}건 / 신규 추가 {newly_added}건)")
    return df_fav, fav_keys, fav_title_keys

def load_watchlist_keywords_gsheet(sh):
    try:
        ws_w = sh.worksheet("관심키워드")
        vals = ws_w.col_values(1)[1:]
        kws = [str(v).strip() for v in vals if str(v).strip()]
        if kws:
            return kws
    except gspread.WorksheetNotFound:
        ws_w = sh.add_worksheet(title="관심키워드", rows=50, cols=3)
        ws_w.update(
            values=[
                ["추적키워드", "비고"],
                ["한국국제협력단", "ODA 사업 추적 예시"],
                ["수출입은행", "EDCF 사업 추적 예시"],
                ["전산업무환경", "관심 사업명 일부 입력 예시 (수정해서 사용)"],
            ],
            range_name="A1",
        )
        return ["한국국제협력단", "수출입은행", "전산업무환경"]
    except Exception:
        pass
    return []

# ==========================================
# 구글 시트 서식 적용 (깔끔한 일반 표 + 찜 열만 드롭다운)
# ==========================================
CENTER_KEYS = ("사업분야", "세부분류", "구분", "번호", "담당자", "일자", "일시", "마감", "발주시기", "단계", "키워드", "투찰률", "업체수", "매칭출처", "원본시트")
MONEY_KEYS = ("예산", "추정가격", "기초/추정금액", "낙찰금액")

def hex_to_rgb(hex_str):
    h = hex_str.lstrip("#")
    return {
        "red": int(h[0:2], 16) / 255.0,
        "green": int(h[2:4], 16) / 255.0,
        "blue": int(h[4:6], 16) / 255.0,
    }

RGB_HEADER = hex_to_rgb("1F4E78")
RGB_WHITE = hex_to_rgb("FFFFFF")
RGB_HIGHLIGHT = hex_to_rgb("FFF2CC")
RGB_FAV = hex_to_rgb("FFE699")
RGB_FAV_TEXT = hex_to_rgb("C00000")
RGB_BORDER = hex_to_rgb("D9D9D9")

def get_col_width_px(col_name):
    if col_name == "찜":
        return 56
    if col_name in ("사업분야", "세부분류"):
        return 145
    if any(k in col_name for k in ("품명", "사업명", "공고명")):
        return 380
    if "비고" in col_name:
        return 300
    if "추적키워드" in col_name:
        return 200
    if any(k in col_name for k in ("기관", "낙찰업체")):
        return 200
    if "번호" in col_name:
        return 160
    if any(k in col_name for k in ("예산", "추정가격", "금액")):
        return 140
    if any(k in col_name for k in ("일자", "일시", "마감", "찜한일시")):
        return 160
    if "링크" in col_name:
        return 135
    return 125

def write_and_style_sheet(sh, sheet_name, df, add_fav_dropdown=False):
    ws = get_or_create_clean_ws(sh, sheet_name, rows=max(len(df) + 10, 50), cols=max(len(df.columns) + 2, 10))
    ws.clear()

    headers = list(df.columns)
    values = [headers]
    for _, row in df.iterrows():
        r_vals = []
        for col in headers:
            v = clean_val(row[col])
            if "링크" in col and isinstance(v, str) and v.startswith("http"):
                label = "공고 바로가기" if "g2b.go.kr/link" in v else "규격서 다운로드"
                r_vals.append(f'=HYPERLINK("{v}", "{label}")')
            else:
                r_vals.append(v)
        values.append(r_vals)

    num_rows = len(values)
    num_cols = len(headers)
    if num_rows == 0 or num_cols == 0:
        return

    ws.resize(rows=max(num_rows, 2), cols=num_cols)
    ws.update(values=values, range_name="A1", value_input_option="USER_ENTERED")

    sid = ws.id
    requests_body = []

    # 1) 1행 틀 고정
    requests_body.append({
        "updateSheetProperties": {
            "properties": {
                "sheetId": sid,
                "gridProperties": {"frozenRowCount": 1},
            },
            "fields": "gridProperties.frozenRowCount",
        }
    })

    # 2) 행 높이 (헤더 36px, 데이터 30px)
    requests_body.append({
        "updateDimensionProperties": {
            "range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 0, "endIndex": 1},
            "properties": {"pixelSize": 36},
            "fields": "pixelSize",
        }
    })
    if num_rows > 1:
        requests_body.append({
            "updateDimensionProperties": {
                "range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 1, "endIndex": num_rows},
                "properties": {"pixelSize": 30},
                "fields": "pixelSize",
            }
        })

    # 3) 열 너비 넉넉하게 자동 설정
    for ci, col_name in enumerate(headers):
        requests_body.append({
            "updateDimensionProperties": {
                "range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": ci, "endIndex": ci + 1},
                "properties": {"pixelSize": get_col_width_px(col_name)},
                "fields": "pixelSize",
            }
        })

    # 4) 헤더 서식
    requests_body.append({
        "repeatCell": {
            "range": {
                "sheetId": sid,
                "startRowIndex": 0,
                "endRowIndex": 1,
                "startColumnIndex": 0,
                "endColumnIndex": num_cols,
            },
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": RGB_HEADER,
                    "horizontalAlignment": "CENTER",
                    "verticalAlignment": "MIDDLE",
                    "wrapStrategy": "WRAP",
                    "textFormat": {
                        "bold": True,
                        "fontSize": 10,
                        "foregroundColor": RGB_WHITE,
                    },
                }
            },
            "fields": "userEnteredFormat(backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat)",
        }
    })

    # 5) 본문 기본 서식
    if num_rows > 1:
        requests_body.append({
            "repeatCell": {
                "range": {
                    "sheetId": sid,
                    "startRowIndex": 1,
                    "endRowIndex": num_rows,
                    "startColumnIndex": 0,
                    "endColumnIndex": num_cols,
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": RGB_WHITE,
                        "verticalAlignment": "MIDDLE",
                        "wrapStrategy": "WRAP",
                        "textFormat": {"fontSize": 10, "bold": False},
                    }
                },
                "fields": "userEnteredFormat(backgroundColor,verticalAlignment,wrapStrategy,textFormat)",
            }
        })

        for ci, col_name in enumerate(headers):
            fmt = {}
            fields = []
            if col_name == "찜" or "링크" in col_name or any(k in col_name for k in CENTER_KEYS):
                fmt["horizontalAlignment"] = "CENTER"
                fields.append("userEnteredFormat.horizontalAlignment")
            elif any(k in col_name for k in MONEY_KEYS):
                fmt["horizontalAlignment"] = "RIGHT"
                fmt["numberFormat"] = {"type": "NUMBER", "pattern": "#,##0"}
                fields.extend(["userEnteredFormat.horizontalAlignment", "userEnteredFormat.numberFormat"])
            else:
                fmt["horizontalAlignment"] = "LEFT"
                fields.append("userEnteredFormat.horizontalAlignment")

            requests_body.append({
                "repeatCell": {
                    "range": {
                        "sheetId": sid,
                        "startRowIndex": 1,
                        "endRowIndex": num_rows,
                        "startColumnIndex": ci,
                        "endColumnIndex": ci + 1,
                    },
                    "cell": {"userEnteredFormat": fmt},
                    "fields": ",".join(fields),
                }
            })

        fav_idx = headers.index("찜") if "찜" in headers else None
        stage_idx = headers.index("현재단계") if "현재단계" in headers else None
        for ri in range(1, num_rows):
            row_vals = values[ri]
            is_fav = bool(fav_idx is not None and str(row_vals[fav_idx]).strip())
            is_main_bid = bool(stage_idx is not None and "본공고" in str(row_vals[stage_idx]))
            if is_fav:
                requests_body.append({
                    "repeatCell": {
                        "range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": 0, "endColumnIndex": num_cols},
                        "cell": {"userEnteredFormat": {"backgroundColor": RGB_FAV}},
                        "fields": "userEnteredFormat.backgroundColor",
                    }
                })
                if fav_idx is not None:
                    requests_body.append({
                        "repeatCell": {
                            "range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": fav_idx, "endColumnIndex": fav_idx + 1},
                            "cell": {"userEnteredFormat": {"textFormat": {"bold": True, "fontSize": 11, "foregroundColor": RGB_FAV_TEXT}}},
                            "fields": "userEnteredFormat.textFormat",
                        }
                    })
            elif is_main_bid:
                requests_body.append({
                    "repeatCell": {
                        "range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": 0, "endColumnIndex": num_cols},
                        "cell": {"userEnteredFormat": {"backgroundColor": RGB_HIGHLIGHT}},
                        "fields": "userEnteredFormat.backgroundColor",
                    }
                })

    # 6) 전체 얇은 테두리
    thin_border = {"style": "SOLID", "color": RGB_BORDER}
    requests_body.append({
        "updateBorders": {
            "range": {
                "sheetId": sid,
                "startRowIndex": 0,
                "endRowIndex": num_rows,
                "startColumnIndex": 0,
                "endColumnIndex": num_cols,
            },
            "top": thin_border,
            "bottom": thin_border,
            "left": thin_border,
            "right": thin_border,
            "innerHorizontal": thin_border,
            "innerVertical": thin_border,
        }
    })

    try:
        sh.batch_update({"requests": requests_body})
    except Exception as e:
        print(f"   [{sheet_name}] 서식 적용 안내: {e}")

    # 7) 찜 열에만 별(★) 드롭다운 별도 적용 (테이블 해제된 시트에서 정상 작동)
    if add_fav_dropdown and "찜" in headers and num_rows > 1:
        fav_idx = headers.index("찜")
        try:
            sh.batch_update({
                "requests": [{
                    "setDataValidation": {
                        "range": {
                            "sheetId": sid,
                            "startRowIndex": 1,
                            "endRowIndex": num_rows,
                            "startColumnIndex": fav_idx,
                            "endColumnIndex": fav_idx + 1,
                        },
                        "rule": {
                            "condition": {
                                "type": "ONE_OF_LIST",
                                "values": [{"userEnteredValue": "★"}],
                            },
                            "showCustomUi": True,
                            "strict": False,
                        },
                    }
                }]
            })
        except Exception as e:
            print(f"   [{sheet_name}] 찜 드롭다운 건너뜀(테이블 해제 필요): {e}")

# ==========================================
# 나라장터 API 호출 (최대 3페이지 수집으로 5일치 누락 방지)
# ==========================================
UNQUOTED_KEY = requests.utils.unquote(DATA_GO_KR_KEY)

def fetch_g2b_api(base_url, api_path, category_name, extra_params=None, max_pages=3):
    url = f"{base_url}/{api_path}"
    all_items = []
    for page in range(1, max_pages + 1):
        params = {
            "serviceKey": UNQUOTED_KEY,
            "numOfRows": "999",
            "pageNo": str(page),
            "inqryDiv": "1",
            "inqryBgnDt": start_dt,
            "inqryEndDt": end_dt,
            "type": "json",
        }
        if extra_params:
            params.update(extra_params)
        try:
            res = HTTP_SESSION.get(url, params=params, timeout=12)
            data = res.json()
            header = data.get("response", {}).get("header", {})
            if header.get("resultCode") != "00":
                break
            body = data.get("response", {}).get("body", {})
            items = body.get("items", [])
            if not items:
                break
            if isinstance(items, dict):
                items = [items]
            for item in items:
                item["업무구분"] = category_name
            all_items.extend(items)
            if len(items) < 999:
                break
        except Exception as e:
            print(f"   [{category_name}] {page}p 수집 지연/생략: {e}")
            break
    return all_items

keywords = (
    "방송", "음향", "영상", "ICT", "네트워크", "서버", "인프라", "장비", "기자재", "구축",
    "ODA", "코이카", "KOICA", "수출입은행", "EDCF", "무상원조", "대외경제협력기금", "개도국", "해외조달", "한국국제협력단",
    "시스템", "스튜디오", "강의실", "실험",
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

ai_cache = {}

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
                "세부분류": item.get("세부분류", ""),
            }
            for item in parsed
            if item.get("index") is not None and 0 <= item["index"] < len(batch_texts)
        }
    except Exception:
        return {}

def populate_ai_cache_parallel(all_texts):
    uncached = list({t for t in all_texts if t and t not in ai_cache})
    if not uncached:
        return
    print(f"   -> AI 분류 {len(uncached)}건 병렬 처리 중...")
    batches = [uncached[i:i + 200] for i in range(0, len(uncached), 200)]
    with ThreadPoolExecutor(max_workers=min(4, len(batches))) as ex:
        for res in ex.map(_classify_batch, batches):
            ai_cache.update(res)

# ==========================================
# 실행 시작
# ==========================================
print("0. 구글 시트 연결 및 찜(★)/관심키워드 동기화 중...")
sh = connect_gsheet()
df_favorites, fav_keys, fav_title_keys = load_and_sync_favorites_gsheet(sh)
watch_keywords = load_watchlist_keywords_gsheet(sh)

t1 = time.time()
print("1. 나라장터 API 동시 수집 중 (다중 페이지)...")
plan_base = "https://apis.data.go.kr/1230000/ao/OrderPlanSttusService"
plan_extra = {"orderBgnYm": start_ym, "orderEndYm": end_ym}
prespec_base = "https://apis.data.go.kr/1230000/ao/HrcspSsstndrdInfoService"
bid_base = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService02"
scs_base = "https://apis.data.go.kr/1230000/as/ScsbidInfoService"

tasks = {
    "plan_thng": (plan_base, "getOrderPlanSttusListThng", "물품", plan_extra, 3),
    "plan_servc": (plan_base, "getOrderPlanSttusListServc", "용역", plan_extra, 3),
    "plan_frgcpt": (plan_base, "getOrderPlanSttusListFrgcpt", "외자", plan_extra, 2),
    "pre_thng": (prespec_base, "getPublicPrcureThngInfoThng", "물품", None, 3),
    "pre_servc": (prespec_base, "getPublicPrcureThngInfoServc", "용역", None, 3),
    "pre_frgcpt": (prespec_base, "getPublicPrcureThngInfoFrgcpt", "외자", None, 2),
    "bid_thng": (bid_base, "getBidPblancListInfoThng02", "물품", None, 3),
    "bid_servc": (bid_base, "getBidPblancListInfoServc02", "용역", None, 3),
    "bid_frgcpt": (bid_base, "getBidPblancListInfoFrgcpt02", "외자", None, 2),
    "scs_thng": (scs_base, "getScsbidListSttusThng", "물품", None, 4),
    "scs_servc": (scs_base, "getScsbidListSttusServc", "용역", None, 4),
    "scs_frgcpt": (scs_base, "getScsbidListSttusFrgcpt", "외자", None, 2),
}

results_map = {}
with ThreadPoolExecutor(max_workers=12) as executor:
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
raw_awards = results_map.get("scs_thng", []) + results_map.get("scs_servc", []) + results_map.get("scs_frgcpt", [])
print(f"   [완료] {time.time() - t1:.1f}초 (발주계획 {len(raw_plans)} / 사전규격 {len(raw_prespec)} / 본공고 {len(raw_bids)} / 낙찰결과 {len(raw_awards)}건)")

# 2. AI 분류
print("2. 타겟 사업 분류 중...")
filtered_plans = [p for p in raw_plans if match_keywords(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""), p.get("orderInsttNm", "") or p.get("dminsttNm", ""))]
filtered_prespec = [p for p in raw_prespec if match_keywords(p.get("prdctClsfcNoNm", "") or p.get("bizNm", ""), p.get("orderInsttNm", ""))]
filtered_bids = [b for b in raw_bids if match_keywords(b.get("bidNtceNm", ""), b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))]

plan_texts = [f"{p.get('bizNm', '') or p.get('prdctClsfcNoNm', '')} (기관: {p.get('orderInsttNm', '') or p.get('dminsttNm', '')})" for p in filtered_plans]
pre_texts = [f"{p.get('prdctClsfcNoNm', '') or p.get('bizNm', '')} (기관: {p.get('orderInsttNm', '')})" for p in filtered_prespec]
bid_texts = [f"{b.get('bidNtceNm', '')} (기관: {b.get('ntceInsttNm', '') or b.get('dminsttNm', '')})" for b in filtered_bids]

populate_ai_cache_parallel(plan_texts + pre_texts + bid_texts)

plan_results = []
for p, txt in zip(filtered_plans, plan_texts):
    title = p.get("bizNm", "") or p.get("prdctClsfcNoNm", "")
    org = p.get("orderInsttNm", "") or p.get("dminsttNm", "")
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        raw_amt = str(p.get("sumOrderAmt", "") or p.get("asignBdgtAmt", "")).replace(",", "").strip()
        amt_val = int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt
        plan_no = p.get("orderPlanNo", "") or p.get("orderPlanUntyNo", "")
        row_key = extract_key_from_row({"발주계획번호": plan_no, "사업명": title})
        plan_results.append({
            "찜": "★" if is_favorited(row_key, title, fav_keys, fav_title_keys) else "",
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": p.get("업무구분", ""),
            "발주계획번호": plan_no,
            "사업명": title,
            "수요기관": org,
            "담당자": p.get("ofclNm", ""),
            "진행일자": str(p.get("nticeDt", "") or p.get("rgstDt", "")).strip(),
            "발주시기": f"{p.get('orderYear', '')}/{p.get('orderMnth', '')}".strip("/"),
            "예산금액": amt_val,
        })
plan_results.sort(key=lambda x: x.get("진행일자", ""), reverse=True)

prespec_results = []
for p, txt in zip(filtered_prespec, pre_texts):
    title = p.get("prdctClsfcNoNm", "") or p.get("bizNm", "")
    org = p.get("orderInsttNm", "")
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        raw_amt = str(p.get("asignBdgtAmt", "")).replace(",", "").strip()
        amt_val = int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt
        reg_no = str(p.get("bfSpecRgstNo", "")).strip()
        row_key = extract_key_from_row({"사전규격등록번호": reg_no, "품명/사업명": title})
        prespec_results.append({
            "찜": "★" if is_favorited(row_key, title, fav_keys, fav_title_keys) else "",
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": p.get("업무구분", ""),
            "사전규격등록번호": reg_no,
            "품명/사업명": title,
            "발주기관": org,
            "배정예산액": amt_val,
            "규격공개일시": str(p.get("rgstDt", "")).strip(),
            "의견등록마감일": str(p.get("opninRgstClseDt", "")).strip(),
            "규격서링크1": str(p.get("specDocFileUrl1", "")).strip(),
            "규격서링크2": str(p.get("specDocFileUrl2", "")).strip(),
            "규격서링크3": str(p.get("specDocFileUrl3", "")).strip(),
        })
prespec_results.sort(key=lambda x: x.get("규격공개일시", ""), reverse=True)

bid_results = []
for b, txt in zip(filtered_bids, bid_texts):
    title = str(b.get("bidNtceNm", ""))
    org = str(b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        raw_amt = str(b.get("presmptPrce", "") or b.get("asignBdgtAmt", "")).replace(",", "").strip()
        amt_val = int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt
        bid_no = f"{b.get('bidNtceNo', '')}-{b.get('bidNtceOrd', '')}"
        row_key = extract_key_from_row({"공고번호": bid_no, "공고명": title})
        bid_results.append({
            "찜": "★" if is_favorited(row_key, title, fav_keys, fav_title_keys) else "",
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": b.get("업무구분", ""),
            "공고번호": bid_no,
            "공고명": title,
            "발주/수요기관": org,
            "추정가격": amt_val,
            "공고일시": str(b.get("bidNtceDt", "")).strip(),
            "마감일시": str(b.get("bidClseDt", "")).strip(),
            "공고링크": str(b.get("bidNtceUrl", "")).strip(),
            "규격서링크1": str(b.get("ntceSpecDocUrl1", "")).strip(),
            "규격서링크2": str(b.get("ntceSpecDocUrl2", "")).strip(),
            "규격서링크3": str(b.get("ntceSpecDocUrl3", "")).strip(),
        })
bid_results.sort(key=lambda x: x.get("공고일시", ""), reverse=True)

# 관심사업 추적
tracking_results = []
if watch_keywords:
    for p in raw_prespec:
        title = str(p.get("prdctClsfcNoNm", "") or p.get("bizNm", ""))
        org = str(p.get("orderInsttNm", ""))
        matched_kw = [kw for kw in watch_keywords if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(p.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "사전규격 공개",
                "업무구분": p.get("업무구분", ""),
                "공고/등록번호": str(p.get("bfSpecRgstNo", "")).strip(),
                "사업명": title,
                "발주/수요기관": org,
                "예산/추정가격": int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt,
                "등록일시": str(p.get("rgstDt", "")).strip(),
                "마감일시": str(p.get("opninRgstClseDt", "")).strip(),
                "바로가기링크": str(p.get("specDocFileUrl1", "")).strip(),
            })
    for b in raw_bids:
        title = str(b.get("bidNtceNm", ""))
        org = str(b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))
        matched_kw = [kw for kw in watch_keywords if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(b.get("presmptPrce", "") or b.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "★본공고 개시★",
                "업무구분": b.get("업무구분", ""),
                "공고/등록번호": f"{b.get('bidNtceNo', '')}-{b.get('bidNtceOrd', '')}",
                "사업명": title,
                "발주/수요기관": org,
                "예산/추정가격": int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt,
                "등록일시": str(b.get("bidNtceDt", "")).strip(),
                "마감일시": str(b.get("bidClseDt", "")).strip(),
                "바로가기링크": str(b.get("bidNtceUrl", "")).strip(),
            })
tracking_results.sort(key=lambda x: x.get("등록일시", ""), reverse=True)

# 3. 낙찰결과 (최근 5일치 + 기존 시트 누적)
bid_no_set = {str(b.get("공고번호", "")).strip() for b in bid_results if b.get("공고번호")}
plan_prespec_keys = (
    {norm_title_key(x.get("사업명", "")) for x in plan_results}
    | {norm_title_key(x.get("품명/사업명", "")) for x in prespec_results}
    | {norm_title_key(x.get("공고명", "")) for x in bid_results}
) - {""}

new_awards = []
for a in raw_awards:
    title = str(a.get("bidNtceNm", ""))
    org = str(a.get("dminsttNm", "") or a.get("ntceInsttNm", ""))
    bid_no = f"{a.get('bidNtceNo', '')}-{a.get('bidNtceOrd', '')}"
    t_key = norm_title_key(title)

    if bid_no in bid_no_set:
        match_source = "본규격일치"
    elif t_key and t_key in plan_prespec_keys:
        match_source = "발주/사전/본일치"
    elif match_keywords(title, org):
        match_source = "키워드"
    else:
        continue

    info = fallback_classify(title, org)
    if match_source == "키워드" and info.get("사업분야") == "제외":
        continue

    raw_suc_amt = str(a.get("sucsfbidAmt", "")).replace(",", "").strip()
    raw_base_amt = str(a.get("bssamt", "") or a.get("presmptPrce", "")).replace(",", "").strip()
    open_dt = str(a.get("rlOpengDt", "") or a.get("opengDt", "") or a.get("fnlSucsfDate", "")).strip()

    d_open = parse_date_safe(open_dt)
    if d_open is not None and d_open < cutoff_date:
        continue

    new_awards.append({
        "공고번호": bid_no,
        "개찰일시": open_dt,
        "매칭출처": match_source,
        "사업분야": info.get("사업분야", ""),
        "업무구분": a.get("업무구분", ""),
        "공고명": title,
        "수요기관": org,
        "기초/추정금액": int(float(raw_base_amt)) if raw_base_amt.replace(".", "", 1).isdigit() else raw_base_amt,
        "1순위낙찰업체": a.get("bidwinnrNm", ""),
        "낙찰금액": int(float(raw_suc_amt)) if raw_suc_amt.replace(".", "", 1).isdigit() else raw_suc_amt,
        "투찰률(%)": a.get("sucsfbidRate", ""),
        "참가업체수": a.get("prtcptCnum", ""),
    })

df_old_awards = pd.DataFrame()
try:
    ws_aw = sh.worksheet("6. 낙찰결과")
    old_rows = ws_aw.get_all_records()
    if old_rows and "공고번호" in old_rows[0]:
        df_old_awards = pd.DataFrame(old_rows)
except Exception:
    pass

df_new_awards = pd.DataFrame(new_awards) if new_awards else pd.DataFrame()
if not df_old_awards.empty and not df_new_awards.empty:
    df_awards = pd.concat([df_old_awards, df_new_awards], ignore_index=True)
elif not df_new_awards.empty:
    df_awards = df_new_awards
else:
    df_awards = df_old_awards

if not df_awards.empty:
    df_awards = df_awards.drop_duplicates(subset=["공고번호"], keep="last")
    if "개찰일시" in df_awards.columns:
        df_awards["_tmp_dt"] = df_awards["개찰일시"].apply(parse_date_safe)
        df_awards = df_awards[df_awards["_tmp_dt"].apply(lambda d: d is None or d >= cutoff_date)].copy()
        df_awards = df_awards.drop(columns=["_tmp_dt"]).sort_values(by="개찰일시", ascending=False)

# ==========================================
# 4. 구글 시트 전체 탭 기록 및 서식 일괄 적용
# ==========================================
print("3. 구글 시트(1~6번 탭) 업데이트 및 서식 적용 중...")

df_plan = pd.DataFrame(plan_results if plan_results else [{"사업분야": "수집된 발주계획 없음"}])
df_pre = pd.DataFrame(prespec_results if prespec_results else [{"사업분야": "수집된 사전규격 없음"}])
df_bid = pd.DataFrame(bid_results if bid_results else [{"사업분야": "수집된 본규격(본공고) 없음"}])
df_track = pd.DataFrame(tracking_results if tracking_results else [{"매칭키워드": "최근 5일 내 매칭된 관심사업 없음"}])
df_fav_out = (
    df_favorites.drop(columns=["고유키"], errors="ignore")
    if not df_favorites.empty
    else pd.DataFrame([{"안내": "1~3번 시트의 '찜' 열에서 ★를 선택해두면 다음 실행 때 여기에 누적됩니다."}])
)
df_aw_out = df_awards if not df_awards.empty else pd.DataFrame([{"공고번호": "최근 5일 내 타겟 낙찰결과 없음"}])

write_and_style_sheet(sh, "1. 발주계획", df_plan, add_fav_dropdown=True)
write_and_style_sheet(sh, "2. 사전규격", df_pre, add_fav_dropdown=True)
write_and_style_sheet(sh, "3. 본규격", df_bid, add_fav_dropdown=True)
write_and_style_sheet(sh, "4. 관심사업", df_track, add_fav_dropdown=False)
write_and_style_sheet(sh, "5. 찜한공고", df_fav_out, add_fav_dropdown=False)
write_and_style_sheet(sh, "6. 낙찰결과", df_aw_out, add_fav_dropdown=False)

print(f"\n전체 완료! 총 소요시간: {time.time() - t_start_all:.1f}초")
