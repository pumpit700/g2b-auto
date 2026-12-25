import os
import re
import json
import time
import html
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
KOICA_EXCEL_PATH = "koica_plan.xlsx"
GITHUB_REPO_URL = "https://github.com/pumpit700/g2b-auto"
# ==========================================

t_start_all = time.time()

# 한국 시간(KST) 기준 계산
KST = datetime.timezone(datetime.timedelta(hours=9))
today = datetime.datetime.now(KST)
today_date = today.date()

# ==========================================
# 주말 및 2027년 대한민국 공휴일/대체공휴일 자동 스킵
# ==========================================
KR_HOLIDAYS_2027 = {
    "2027-01-01",
    "2027-02-06", "2027-02-07", "2027-02-08", "2027-02-09",
    "2027-03-01",
    "2027-05-05",
    "2027-05-13",
    "2027-06-06",
    "2027-08-15", "2027-08-16",
    "2027-09-14", "2027-09-15", "2027-09-16",
    "2027-10-03", "2027-10-04",
    "2027-10-09", "2027-10-11",
    "2027-12-25",
}

today_str = today.strftime("%Y-%m-%d")
is_manual_run = os.environ.get("GITHUB_EVENT_NAME") == "workflow_dispatch"

if not is_manual_run and (today.weekday() >= 5 or today_str in KR_HOLIDAYS_2027):
    print(f"오늘은 주말 또는 공휴일({today_str})이므로 자동 스캔을 건너뜁니다.")
    raise SystemExit(0)

genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-2.5-flash")

cutoff_date = (today - datetime.timedelta(days=5)).date()
start_dt = (today - datetime.timedelta(days=5)).strftime("%Y%m%d0000")
end_dt = today.strftime("%Y%m%d2359")
start_ym = (today - datetime.timedelta(days=5)).strftime("%Y%m")
end_ym = (today + datetime.timedelta(days=180)).strftime("%Y%m")

HTTP_SESSION = requests.Session()
adapter = requests.adapters.HTTPAdapter(pool_connections=12, pool_maxsize=12)
HTTP_SESSION.mount("https://", adapter)

STATUS_OPTIONS = ["확인중", "견적중", "영업보호 걸림", "투찰예정", "보류", "포기"]

def connect_gsheet():
    creds_dict = json.loads(GCP_SA_KEY)
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    gc = gspread.authorize(creds)
    return gc.open(SPREADSHEET_NAME)

def get_or_create_clean_ws(sh, title, rows=200, cols=20):
    try:
        return sh.worksheet(title)
    except gspread.WorksheetNotFound:
        return sh.add_worksheet(title=title, rows=rows, cols=cols)

def parse_date_safe(val):
    digits = re.sub(r"[^0-9]", "", str(val or ""))
    if len(digits) >= 8:
        try:
            return datetime.datetime.strptime(digits[:8], "%Y%m%d").date()
        except ValueError:
            return None
    return None

def parse_num_safe(val):
    s = re.sub(r"[^0-9.]", "", str(val or ""))
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0

def norm_title_key(text):
    t = re.sub(r"\([^)]*\)", "", str(text or ""))
    t = re.sub(r"\[[^\]]*\]", "", t)
    return re.sub(r"[^\w]", "", t).upper()

def stage_rank(stage_text):
    s = str(stage_text or "")
    if "본규격" in s or "본공고" in s:
        return 3
    if "사전규격" in s:
        return 2
    if "발주계획" in s:
        return 1
    return 0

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

def is_checked_fav(val):
    s = str(val if val is not None else "").strip().upper()
    return s in ("TRUE", "★", "1", "Y", "YES", "ㅇ")

def clean_val(v):
    if pd.isna(v):
        return ""
    if isinstance(v, (bool, int, float)):
        return v
    return str(v)

# ==========================================
# 코이카 발주계획 엑셀(koica_plan.xlsx) 로드
# ==========================================
def load_koica_excel():
    if not os.path.exists(KOICA_EXCEL_PATH):
        return pd.DataFrame(), []
    try:
        import openpyxl
        wb = openpyxl.load_workbook(KOICA_EXCEL_PATH, data_only=True)
        ws = wb.active
        headers = [str(cell.value or "").strip() for cell in ws[1]]
        rows = []
        links_matrix = []
        for r_idx in range(2, ws.max_row + 1):
            row_dict = {}
            row_links = {}
            has_val = False
            for c_idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                val = cell.value
                if val is not None and str(val).strip() != "":
                    has_val = True
                row_dict[h] = val
                if cell.hyperlink and cell.hyperlink.target:
                    row_links[h] = cell.hyperlink.target
            if has_val:
                rows.append(row_dict)
                links_matrix.append(row_links)
        return pd.DataFrame(rows), links_matrix
    except Exception as e:
        print(f"   [KOICA] 엑셀 로드 안내: {e}")
        return pd.DataFrame(), []

# ==========================================
# 구글 시트 서식 + 체크박스 + 진행상태 드롭다운
# ==========================================
CENTER_KEYS = ("사업분야", "세부분류", "구분", "번호", "담당자", "일자", "일시", "마감", "발주시기", "단계", "키워드", "투찰률", "업체수", "매칭출처", "원본시트", "수원국", "입찰구분", "계약방법", "발주예정시기", "나라장터상태", "진행상태")
MONEY_KEYS = ("예산", "추정가격", "기초/추정금액", "낙찰금액", "입찰한도액")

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
RGB_LINK = hex_to_rgb("0563C1")
RGB_BORDER = hex_to_rgb("D9D9D9")

def get_col_width_px(col_name):
    if col_name == "찜":
        return 56
    if col_name == "진행상태":
        return 125
    if col_name in ("사업분야", "세부분류"):
        return 145
    if any(k in col_name for k in ("품명", "사업명", "공고명", "발주명")):
        return 380
    if "비고" in col_name:
        return 340
    if "추적키워드" in col_name:
        return 220
    if any(k in col_name for k in ("기관", "낙찰업체")):
        return 200
    if "번호" in col_name:
        return 160
    if any(k in col_name for k in ("예산", "추정가격", "금액", "입찰한도액")):
        return 140
    if any(k in col_name for k in ("일자", "일시", "마감", "찜한일시")):
        return 160
    if "링크" in col_name:
        return 135
    return 125

def write_and_style_sheet(sh, sheet_name, df, min_rows=2, use_checkbox=False, status_dropdown=False):
    ws = get_or_create_clean_ws(sh, sheet_name, rows=max(len(df) + 10, min_rows, 50), cols=max(len(df.columns) + 2, 10))
    ws.clear()

    headers = list(df.columns)
    values = [headers]
    link_cells = []

    for ri, (_, row) in enumerate(df.iterrows(), start=1):
        r_vals = []
        for ci, col in enumerate(headers):
            v = clean_val(row[col])
            if col == "찜" and use_checkbox:
                r_vals.append(is_checked_fav(v))
            elif "링크" in col and isinstance(v, str) and v.startswith("http"):
                label = "공고 바로가기" if "g2b.go.kr/link" in v else "규격서 다운로드"
                r_vals.append(label)
                link_cells.append((ri, ci, v))
            else:
                r_vals.append(v)
        values.append(r_vals)

    data_rows = len(values)
    num_rows = max(data_rows, min_rows)
    num_cols = len(headers)
    if num_cols == 0:
        return

    ws.resize(rows=num_rows, cols=num_cols)
    ws.update(values=values, range_name="A1", value_input_option="USER_ENTERED")

    sid = ws.id
    requests_body = [
        {"updateSheetProperties": {"properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 1}}, "fields": "gridProperties.frozenRowCount"}},
        {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 0, "endIndex": 1}, "properties": {"pixelSize": 36}, "fields": "pixelSize"}},
    ]

    if num_rows > 1:
        requests_body.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 1, "endIndex": num_rows}, "properties": {"pixelSize": 30}, "fields": "pixelSize"}})

    for ci, col_name in enumerate(headers):
        requests_body.append({"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": ci, "endIndex": ci + 1}, "properties": {"pixelSize": get_col_width_px(col_name)}, "fields": "pixelSize"}})

    requests_body.append({
        "repeatCell": {
            "range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": num_cols},
            "cell": {"userEnteredFormat": {"backgroundColor": RGB_HEADER, "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP", "textFormat": {"bold": True, "fontSize": 10, "foregroundColor": RGB_WHITE}}},
            "fields": "userEnteredFormat(backgroundColor,horizontalAlignment,verticalAlignment,wrapStrategy,textFormat)",
        }
    })

    if num_rows > 1:
        requests_body.append({
            "repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": num_rows, "startColumnIndex": 0, "endColumnIndex": num_cols},
                "cell": {"userEnteredFormat": {"backgroundColor": RGB_WHITE, "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP", "textFormat": {"fontSize": 10, "bold": False}}},
                "fields": "userEnteredFormat(backgroundColor,verticalAlignment,wrapStrategy,textFormat)",
            }
        })

        for ci, col_name in enumerate(headers):
            if col_name == "찜" or "링크" in col_name or any(k in col_name for k in CENTER_KEYS):
                requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": num_rows, "startColumnIndex": ci, "endColumnIndex": ci + 1}, "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}}, "fields": "userEnteredFormat.horizontalAlignment"}})
            elif any(k in col_name for k in MONEY_KEYS):
                requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": num_rows, "startColumnIndex": ci, "endColumnIndex": ci + 1}, "cell": {"userEnteredFormat": {"horizontalAlignment": "RIGHT", "numberFormat": {"type": "NUMBER", "pattern": "#,##0"}}}, "fields": "userEnteredFormat(horizontalAlignment,numberFormat)"}})
            else:
                requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": num_rows, "startColumnIndex": ci, "endColumnIndex": ci + 1}, "cell": {"userEnteredFormat": {"horizontalAlignment": "LEFT"}}, "fields": "userEnteredFormat.horizontalAlignment"}})

        fav_idx = headers.index("찜") if "찜" in headers else None
        if use_checkbox and fav_idx is not None and data_rows > 1:
            requests_body.append({
                "setDataValidation": {
                    "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": data_rows, "startColumnIndex": fav_idx, "endColumnIndex": fav_idx + 1},
                    "rule": {"condition": {"type": "BOOLEAN"}, "strict": True, "showCustomUi": True},
                }
            })

        if status_dropdown and "진행상태" in headers:
            st_idx = headers.index("진행상태")
            requests_body.append({
                "setDataValidation": {
                    "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": num_rows, "startColumnIndex": st_idx, "endColumnIndex": st_idx + 1},
                    "rule": {
                        "condition": {
                            "type": "ONE_OF_LIST",
                            "values": [{"userEnteredValue": opt} for opt in STATUS_OPTIONS],
                        },
                        "strict": False,
                        "showCustomUi": True,
                    },
                }
            })

        for ri, ci, url in link_cells:
            requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": ci, "endColumnIndex": ci + 1}, "cell": {"userEnteredFormat": {"textFormat": {"fontSize": 10, "foregroundColor": RGB_LINK, "underline": True, "link": {"uri": url}}}}, "fields": "userEnteredFormat.textFormat"}})

        stage_idx = headers.index("현재단계") if "현재단계" in headers else None
        for ri in range(1, data_rows):
            row_vals = values[ri]
            is_fav = bool(fav_idx is not None and is_checked_fav(row_vals[fav_idx]))
            is_main_bid = bool(stage_idx is not None and str(row_vals[stage_idx]).strip() == "본규격")
            if is_fav:
                requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": 0, "endColumnIndex": num_cols}, "cell": {"userEnteredFormat": {"backgroundColor": RGB_FAV}}, "fields": "userEnteredFormat.backgroundColor"}})
                if fav_idx is not None and not use_checkbox:
                    requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": fav_idx, "endColumnIndex": fav_idx + 1}, "cell": {"userEnteredFormat": {"textFormat": {"bold": True, "fontSize": 11, "foregroundColor": RGB_FAV_TEXT}}}, "fields": "userEnteredFormat.textFormat"}})
            elif is_main_bid:
                requests_body.append({"repeatCell": {"range": {"sheetId": sid, "startRowIndex": ri, "endRowIndex": ri + 1, "startColumnIndex": 0, "endColumnIndex": num_cols}, "cell": {"userEnteredFormat": {"backgroundColor": RGB_HIGHLIGHT}}, "fields": "userEnteredFormat.backgroundColor"}})

    thin_border = {"style": "SOLID", "color": RGB_BORDER}
    requests_body.append({"updateBorders": {"range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": num_rows, "startColumnIndex": 0, "endColumnIndex": num_cols}, "top": thin_border, "bottom": thin_border, "left": thin_border, "right": thin_border, "innerHorizontal": thin_border, "innerVertical": thin_border}})

    try:
        sh.batch_update({"requests": requests_body})
    except Exception as e:
        print(f"   [{sheet_name}] 서식 적용 안내: {e}")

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
                    r.setdefault("진행상태", "")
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
            if not is_checked_fav(rd.get("찜", "")):
                continue
            key = extract_key_from_row(rd)
            if not key or key in existing_keys:
                continue
            existing_keys.add(key)
            fav_records.append({
                "찜": "★",
                "진행상태": "확인중",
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
                "링크": str(rd.get("공고링크") or "").strip(),
                "고유키": key,
            })
            newly_added += 1

    dedup_by_title = {}
    no_title_records = []
    for r in fav_records:
        t_key = norm_title_key(r.get("사업명", ""))
        if not t_key:
            no_title_records.append(r)
            continue
        cur_rank = stage_rank(r.get("원본시트", ""))
        cur_dt = str(r.get("등록일시", "") or "")
        if t_key not in dedup_by_title:
            dedup_by_title[t_key] = r
        else:
            prev = dedup_by_title[t_key]
            prev_rank = stage_rank(prev.get("원본시트", ""))
            prev_dt = str(prev.get("등록일시", "") or "")
            if (cur_rank > prev_rank) or (cur_rank == prev_rank and cur_dt > prev_dt):
                if not str(r.get("진행상태", "")).strip() and str(prev.get("진행상태", "")).strip():
                    r["진행상태"] = prev["진행상태"]
                dedup_by_title[t_key] = r

    merged_favs = list(dedup_by_title.values()) + no_title_records
    df_fav = pd.DataFrame(merged_favs).drop_duplicates(subset=["고유키"], keep="first") if merged_favs else pd.DataFrame()
    fav_keys = set(df_fav["고유키"].astype(str).tolist()) if not df_fav.empty else set()
    fav_title_keys = {
        norm_title_key(t)
        for t in (df_fav["사업명"].astype(str).tolist() if not df_fav.empty and "사업명" in df_fav.columns else [])
        if norm_title_key(t)
    }
    print(f"   -> 찜한 공고 동기화 및 중복 제거 완료 (총 {len(df_fav)}건 / 신규 추가 {newly_added}건)")
    return df_fav, fav_keys, fav_title_keys

def load_and_style_watchlist_keywords_gsheet(sh):
    default_rows = [
        {"추적키워드": "한국국제협력단", "비고": "ODA 사업 추적 예시"},
        {"추적키워드": "수출입은행", "비고": "EDCF 사업 추적 예시"},
        {"추적키워드": "전산업무환경", "비고": "관심 사업명 일부 입력 예시 (수정해서 사용)"},
    ]
    rows_data = []
    try:
        ws_w = sh.worksheet("관심키워드")
        all_vals = ws_w.get_all_values()
        if len(all_vals) > 1:
            for r in all_vals[1:]:
                kw = str(r[0]).strip() if len(r) > 0 else ""
                note = str(r[1]).strip() if len(r) > 1 else ""
                if kw:
                    rows_data.append({"추적키워드": kw, "비고": note})
    except gspread.WorksheetNotFound:
        rows_data = default_rows
    except Exception:
        pass

    if not rows_data:
        rows_data = default_rows

    df_watch = pd.DataFrame(rows_data, columns=["추적키워드", "비고"])
    write_and_style_sheet(sh, "관심키워드", df_watch, min_rows=30)
    return [r["추적키워드"] for r in rows_data if r["추적키워드"]]

# ==========================================
# 나라장터 API 호출 (누락 방지: 최대 10페이지)
# ==========================================
UNQUOTED_KEY = requests.utils.unquote(DATA_GO_KR_KEY)

def fetch_g2b_api(base_url, api_path, category_name, extra_params=None, max_pages=10):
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
            res = HTTP_SESSION.get(url, params=params, timeout=15)
            data = res.json()
            header = data.get("response", {}).get("header", {})
            if header.get("resultCode") != "00":
                print(f"   [{category_name}:{api_path}] 응답코드={header.get('resultCode')} / {header.get('resultMsg', '')}")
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
            print(f"   [{category_name}:{api_path}] {page}p 수집 지연/생략: {e}")
            break
    print(f"   [{category_name}:{api_path}] 수집 {len(all_items)}건")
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
    batches = [uncached[i:i + 200] for i in range(0, len(uncached), 200)]
    print(f"   -> AI 분류 {len(uncached)}건 ({len(batches)}회 분할, 속도 조절 적용) 처리 중...")
    for idx, batch in enumerate(batches):
        res = _classify_batch(batch)
        ai_cache.update(res)
        if idx < len(batches) - 1:
            time.sleep(4.5)

# ==========================================
# 통합 웹 대시보드 ('홈' 좌50/우50 + 뒤로가기 지원)
# ==========================================
def resolve_direct_bid_link(row):
    for key in ("공고링크", "바로가기링크", "링크"):
        val = str(row.get(key, "") or "").strip()
        if val.startswith("http") and "g2b.go.kr/link" in val:
            return val
    return ""

def status_badge_html(val):
    s = str(val or "").strip()
    if not s:
        return ""
    cls_map = {
        "견적중": "st-quote",
        "확인중": "st-check",
        "영업보호 걸림": "st-lock",
        "투찰예정": "st-bid",
        "보류": "st-hold",
        "포기": "st-drop",
    }
    cls = cls_map.get(s, "st-default")
    return f'<span class="st-badge {cls}">{html.escape(s)}</span>'

def dday_badge_html(val):
    d = parse_date_safe(val)
    if d is None:
        return ""
    diff = (d - today_date).days
    if diff < 0:
        return '<span class="dday d-end">마감</span>'
    if diff == 0:
        return '<span class="dday d-urgent">D-Day</span>'
    if diff <= 3:
        return f'<span class="dday d-soon">D-{diff}</span>'
    return f'<span class="dday d-normal">D-{diff}</span>'

def build_awards_stats_html(df_awards):
    if df_awards is None or df_awards.empty:
        return '<div class="info-card"><h2>낙찰 통계</h2><p>집계할 낙찰결과 데이터가 아직 없습니다.</p></div>'

    df = df_awards.copy()
    df["_rate"] = df["투찰률(%)"].apply(parse_num_safe) if "투찰률(%)" in df.columns else 0.0
    df["_cnt"] = df["참가업체수"].apply(parse_num_safe) if "참가업체수" in df.columns else 0.0
    df["_amt"] = df["낙찰금액"].apply(parse_num_safe) if "낙찰금액" in df.columns else 0.0

    top_rows_html = ""
    if "1순위낙찰업체" in df.columns:
        valid_co = df[df["1순위낙찰업체"].astype(str).str.strip() != ""]
        if not valid_co.empty:
            grp = valid_co.groupby("1순위낙찰업체").agg(
                건수=("공고번호", "count"),
                총낙찰금액=("_amt", "sum"),
                평균투찰률=("_rate", "mean"),
            ).sort_values(["건수", "총낙찰금액"], ascending=False).head(10).reset_index()
            for idx, r in grp.iterrows():
                rate_str = f"{r['평균투찰률']:.2f}%" if r['평균투찰률'] > 0 else "-"
                top_rows_html += f'<tr><td class="ctr">{idx+1}</td><td>{html.escape(str(r["1순위낙찰업체"]))}</td><td class="ctr">{int(r["건수"])}건</td><td class="num">{int(r["총낙찰금액"]):,}</td><td class="ctr">{rate_str}</td></tr>'

    cat_rows_html = ""
    if "사업분야" in df.columns:
        grp_c = df.groupby("사업분야").agg(
            건수=("공고번호", "count"),
            평균투찰률=("_rate", lambda s: s[s > 0].mean() if (s > 0).any() else 0),
            평균참가업체=("_cnt", lambda s: s[s > 0].mean() if (s > 0).any() else 0),
        ).sort_values("건수", ascending=False).reset_index()
        for _, r in grp_c.iterrows():
            rate_str = f"{r['평균투찰률']:.2f}%" if r['평균투찰률'] > 0 else "-"
            cnt_str = f"{r['평균참가업체']:.1f}개사" if r['평균참가업체'] > 0 else "-"
            cat_rows_html += f'<tr><td class="ctr">{html.escape(str(r["사업분야"]))}</td><td class="ctr">{int(r["건수"])}건</td><td class="ctr">{rate_str}</td><td class="ctr">{cnt_str}</td></tr>'

    return f'''
    <div class="stat-grid">
      <div class="stat-panel">
        <h3>1순위 낙찰업체 TOP 10 (최근 5일 기준)</h3>
        <div class="table-wrap" style="max-height:none;">
          <table>
            <thead><tr><th>순위</th><th>업체명</th><th>낙찰건수</th><th>총 낙찰금액</th><th>평균 투찰률</th></tr></thead>
            <tbody>{top_rows_html or '<tr><td colspan="5" class="empty">데이터가 없습니다.</td></tr>'}</tbody>
          </table>
        </div>
      </div>
      <div class="stat-panel">
        <h3>사업분야별 평균 투찰률 / 참가업체수</h3>
        <div class="table-wrap" style="max-height:none;">
          <table>
            <thead><tr><th>사업분야</th><th>건수</th><th>평균 투찰률</th><th>평균 참가업체</th></tr></thead>
            <tbody>{cat_rows_html or '<tr><td colspan="4" class="empty">데이터가 없습니다.</td></tr>'}</tbody>
          </table>
        </div>
      </div>
    </div>'''

def generate_html_dashboard(tabs_dict, updated_at, sheet_url="", df_koica=None, koica_links=None):
    def get_row_amount(row):
        for k in ("추정가격", "배정예산액", "예산금액", "예산/추정가격", "기초/추정금액"):
            if k in row and str(row[k]).strip() != "":
                return int(parse_num_safe(row[k]))
        return 0

    def is_row_new(row):
        for k in ("공고일시", "규격공개일시", "진행일자", "등록일시", "개찰일시"):
            if k in row:
                d = parse_date_safe(row[k])
                if d == today_date:
                    return True
        return False

    def fmt_cell(tab_name, row, col, val):
        v = clean_val(val)
        if col == "찜":
            return "★" if is_checked_fav(v) else ""
        if col == "진행상태":
            return status_badge_html(v)
        if col == "현재단계":
            stage_cls = {
                "본규격": "st-quote",
                "사전규격": "st-check",
                "발주계획": "st-hold",
            }.get(str(v).strip(), "st-default")
            return f'<span class="st-badge {stage_cls}">{html.escape(str(v))}</span>'
        if col in ("마감일시", "의견등록마감일", "마감/발주시기"):
            base = html.escape(str(v))
            badge = dday_badge_html(v)
            return f'{base} {badge}' if badge else base
        if col in ("사업명", "품명/사업명", "공고명") and str(v).strip():
            title_str = str(v)
            new_badge = '<span class="new-badge">NEW</span>' if is_row_new(row) else ""
            if tab_name in ("1. 발주계획", "2. 사전규격"):
                escaped_js = html.escape(title_str, quote=True)
                return f'{new_badge}{html.escape(title_str)}<button type="button" class="copy-btn" data-copy="{escaped_js}" onclick="copyText(this)">복사</button>'
            url = resolve_direct_bid_link(row)
            if url:
                return f'{new_badge}<a class="bid-link" href="{html.escape(url)}" target="_blank" rel="noopener">{html.escape(title_str)}<span class="ext-ico" aria-hidden="true">↗</span></a>'
            return f'{new_badge}{html.escape(title_str)}'
        if "링크" in col and isinstance(v, str) and v.startswith("http"):
            label = "공고" if "g2b.go.kr/link" in v else "규격서"
            return f'<a class="dl-btn" href="{html.escape(v)}" target="_blank" rel="noopener">{label}</a>'
        if any(k in col for k in MONEY_KEYS) and isinstance(v, (int, float)):
            return f"{int(v):,}"
        return html.escape(str(v))

    df_plan_tmp = tabs_dict.get("1. 발주계획", pd.DataFrame())
    df_pre_tmp = tabs_dict.get("2. 사전규격", pd.DataFrame())
    df_bid_tmp = tabs_dict.get("3. 본규격", pd.DataFrame())
    df_track_tmp = tabs_dict.get("4. 관심키워드 사업", pd.DataFrame())
    df_fav_tmp = tabs_dict.get("5. 찜한공고", pd.DataFrame())
    df_aw_tmp = tabs_dict.get("6. 낙찰결과", pd.DataFrame())

    today_new_cnt = sum(1 for _, r in df_bid_tmp.iterrows() if is_row_new(r)) + sum(1 for _, r in df_pre_tmp.iterrows() if is_row_new(r))
    urgent_list = []
    if not df_bid_tmp.empty and "마감일시" in df_bid_tmp.columns:
        for _, r in df_bid_tmp.iterrows():
            d = parse_date_safe(r.get("마감일시", ""))
            if d is not None:
                diff = (d - today_date).days
                if diff >= 0:
                    urgent_list.append((diff, str(r.get("공고명", "")), str(r.get("발주/수요기관", "")), str(r.get("마감일시", "")), resolve_direct_bid_link(r)))
    urgent_list.sort(key=lambda x: x[0])
    urgent_cnt = sum(1 for x in urgent_list if x[0] <= 3)

    urgent_html = ""
    for diff, title, org, close_dt, url in urgent_list[:5]:
        badge_cls = "d-urgent" if diff == 0 else ("d-soon" if diff <= 3 else "d-normal")
        badge_txt = "D-Day" if diff == 0 else f"D-{diff}"
        t_html = f'<a class="bid-link" href="{html.escape(url)}" target="_blank" rel="noopener">{html.escape(title)}<span class="ext-ico">↗</span></a>' if url else html.escape(title)
        urgent_html += f'<div class="home-item"><span class="dday {badge_cls}">{badge_txt}</span><div class="home-item-body"><div class="home-item-title">{t_html}</div><div class="home-item-sub">{html.escape(org)} · 마감 {html.escape(close_dt)}</div></div></div>'
    if not urgent_html:
        urgent_html = '<div class="muted" style="padding:12px 0;">마감 임박 공고가 없습니다.</div>'

    track_today_html = ""
    if not df_track_tmp.empty:
        for _, r in df_track_tmp.head(5).iterrows():
            stage = str(r.get("현재단계", "")).strip()
            stage_cls = {"본규격": "st-quote", "사전규격": "st-check", "발주계획": "st-hold"}.get(stage, "st-default")
            title = str(r.get("사업명", ""))
            org = str(r.get("발주/수요기관", ""))
            url = resolve_direct_bid_link(r)
            t_html = f'<a class="bid-link" href="{html.escape(url)}" target="_blank" rel="noopener">{html.escape(title)}<span class="ext-ico">↗</span></a>' if url else html.escape(title)
            track_today_html += f'<div class="home-item"><span class="st-badge {stage_cls}">{html.escape(stage)}</span><div class="home-item-body"><div class="home-item-title">{t_html}</div><div class="home-item-sub">{html.escape(org)} · 키워드: {html.escape(str(r.get("매칭키워드", "")))}</div></div></div>'
    if not track_today_html:
        track_today_html = '<div class="muted" style="padding:12px 0;">매칭된 관심키워드 사업이 없습니다.</div>'

    status_counts = {}
    if not df_fav_tmp.empty and "진행상태" in df_fav_tmp.columns:
        for st in STATUS_OPTIONS:
            status_counts[st] = int((df_fav_tmp["진행상태"].astype(str).str.strip() == st).sum())
    fav_status_html = "".join(
        f'<div class="status-pill-row">{status_badge_html(st)}<span>{cnt}건</span></div>'
        for st, cnt in status_counts.items() if cnt > 0
    ) or '<div class="muted" style="padding:12px 0;">진행 중인 찜한 공고가 없습니다.</div>'
    quote_cnt = status_counts.get("견적중", 0)
    check_cnt = status_counts.get("확인중", 0)

    cat_counts = {}
    for df_tmp in (df_plan_tmp, df_pre_tmp, df_bid_tmp):
        if not df_tmp.empty and "사업분야" in df_tmp.columns:
            for c_val in df_tmp["사업분야"].astype(str):
                if c_val and c_val != "제외":
                    cat_counts[c_val] = cat_counts.get(c_val, 0) + 1
    total_cat = max(sum(cat_counts.values()), 1)
    cat_bar_html = "".join(
        f'<div class="bar-row"><div class="bar-label"><span>{html.escape(c_name)}</span><span>{c_cnt}건 ({c_cnt/total_cat*100:.0f}%)</span></div><div class="bar-track"><div class="bar-fill" style="width:{c_cnt/total_cat*100:.1f}%"></div></div></div>'
        for c_name, c_cnt in sorted(cat_counts.items(), key=lambda x: x[1], reverse=True)
    ) or '<div class="muted">집계할 데이터가 없습니다.</div>'

    amt_buckets = {"1억 미만": 0, "1억 ~ 5억": 0, "5억 ~ 10억": 0, "10억 이상": 0}
    if not df_bid_tmp.empty and "추정가격" in df_bid_tmp.columns:
        for v in df_bid_tmp["추정가격"]:
            n = parse_num_safe(v)
            if n < 100_000_000:
                amt_buckets["1억 미만"] += 1
            elif n < 500_000_000:
                amt_buckets["1억 ~ 5억"] += 1
            elif n < 1_000_000_000:
                amt_buckets["5억 ~ 10억"] += 1
            else:
                amt_buckets["10억 이상"] += 1
    total_amt = max(sum(amt_buckets.values()), 1)
    amt_bar_html = "".join(
        f'<div class="bar-row"><div class="bar-label"><span>{k}</span><span>{v}건 ({v/total_amt*100:.0f}%)</span></div><div class="bar-track"><div class="bar-fill blue" style="width:{v/total_amt*100:.1f}%"></div></div></div>'
        for k, v in amt_buckets.items()
    )

    koica_posted_cnt = 0
    koica_hl_html = ""
    if df_koica is not None and not df_koica.empty:
        if "나라장터상태" in df_koica.columns:
            koica_posted_cnt = int(df_koica["나라장터상태"].astype(str).str.contains("게시").sum())
        posted_rows = df_koica[df_koica["나라장터상태"].astype(str).str.contains("게시")] if "나라장터상태" in df_koica.columns else pd.DataFrame()
        show_df = posted_rows.head(4) if not posted_rows.empty else df_koica.head(4)
        for _, r in show_df.iterrows():
            st_txt = str(r.get("나라장터상태", "대기중"))
            st_cls = "st-bid" if "게시" in st_txt else "st-hold"
            name_col = next((c for c in df_koica.columns if "발주명" in c or "사업명" in c), df_koica.columns[0])
            country_txt = str(r.get("수원국", ""))
            ym_txt = str(r.get("발주예정시기", ""))
            koica_hl_html += f'<div class="home-item"><span class="st-badge {st_cls}">{html.escape(st_txt)}</span><div class="home-item-body"><div class="home-item-title">{html.escape(str(r.get(name_col, "")))}</div><div class="home-item-sub">{html.escape(country_txt)} · 예정 {html.escape(ym_txt)}</div></div></div>'
    if not koica_hl_html:
        koica_hl_html = '<div class="muted" style="padding:12px 0;">koica_plan.xlsx 데이터가 아직 없습니다.</div>'

    weekly_lines = [f"[주간 활동 현황 - {today.strftime('%Y-%m-%d')}]", "", "1. 찜한 공고 진행 현황"]
    if not df_fav_tmp.empty:
        for _, r in df_fav_tmp.head(10).iterrows():
            weekly_lines.append(f"- [{r.get('진행상태', '확인중')}] {r.get('사업명', '')} ({r.get('발주/수요기관', '')})")
    else:
        weekly_lines.append("- 등록된 찜한 공고 없음")
    weekly_lines.extend(["", "2. 주요 관심키워드 사업"])
    if not df_track_tmp.empty:
        for _, r in df_track_tmp.head(10).iterrows():
            weekly_lines.append(f"- [{r.get('현재단계', '')}] {r.get('사업명', '')} ({r.get('발주/수요기관', '')})")
    else:
        weekly_lines.append("- 매칭된 관심키워드 사업 없음")
    weekly_text = "\n".join(weekly_lines)

    home_html = f'''
    <div class="home-search-bar">
      <input type="search" id="homeQuickSearch" placeholder="전체 공고·기관명 빠른 검색 후 Enter..." onkeydown="if(event.key==='Enter') jumpToSearch()">
      <button type="button" onclick="jumpToSearch()">공고 검색</button>
    </div>
    <div class="kpi-grid">
      <div class="kpi-card"><div class="kpi-label">오늘 신규 (본규격·사전규격)</div><div class="kpi-val">{today_new_cnt}<span>건</span></div></div>
      <div class="kpi-card urgent"><div class="kpi-label">본규격 마감 임박 (3일 이내)</div><div class="kpi-val">{urgent_cnt}<span>건</span></div></div>
      <div class="kpi-card blue"><div class="kpi-label">찜한공고 견적중 / 확인중</div><div class="kpi-val">{quote_cnt}<span> / {check_cnt}건</span></div></div>
      <div class="kpi-card green"><div class="kpi-label">관심키워드 사업</div><div class="kpi-val">{len(df_track_tmp)}<span>건</span></div></div>
      <div class="kpi-card amber"><div class="kpi-label">KOICA 발주계획 (공고게시됨)</div><div class="kpi-val">{len(df_koica) if df_koica is not None else 0}<span> ({koica_posted_cnt}건)</span></div></div>
      <div class="kpi-card"><div class="kpi-label">최근 5일 낙찰결과</div><div class="kpi-val">{len(df_aw_tmp)}<span>건</span></div></div>
    </div>

    <div class="home-split">
      <div class="home-col">
        <div class="home-widget">
          <div class="widget-head"><h3>마감 임박 TOP 5 (본규격)</h3><button class="link-btn" onclick="openViewByName('g2b', 2)">전체보기</button></div>
          {urgent_html}
        </div>
        <div class="home-sub-split">
          <div class="home-widget">
            <div class="widget-head"><h3>사업분야별 공고 비중</h3></div>
            {cat_bar_html}
          </div>
          <div class="home-widget">
            <div class="widget-head"><h3>예산 규모 분포 (본규격)</h3></div>
            {amt_bar_html}
          </div>
        </div>
        <div class="home-widget">
          <div class="widget-head"><h3>KOICA 발주계획 주요 현황</h3><button class="link-btn" onclick="openViewByName('koica')">전체보기</button></div>
          {koica_hl_html}
        </div>
      </div>

      <div class="home-col">
        <div class="home-widget">
          <div class="widget-head"><h3>관심키워드 사업</h3><button class="link-btn" onclick="openViewByName('g2b', 3)">전체보기</button></div>
          {track_today_html}
        </div>
        <div class="home-widget">
          <div class="widget-head"><h3>찜한공고 진행상태</h3><button class="link-btn" onclick="openViewByName('g2b', 4)">관리</button></div>
          {fav_status_html}
        </div>
        <div class="home-widget widget-fill">
          <div class="widget-head"><h3>주간 활동 현황</h3><button class="copy-btn big" onclick="copyWeekly()">전체 복사</button></div>
          <textarea id="weeklySummaryBox" readonly>{html.escape(weekly_text)}</textarea>
        </div>
      </div>
    </div>'''

    tab_buttons = []
    tab_panels = []
    HIDE_COLS = {"공고링크", "바로가기링크", "링크"}

    for idx, (tab_name, df) in enumerate(tabs_dict.items()):
        active = "active" if idx == 0 else ""
        cnt = len(df)
        tab_buttons.append(f'<button class="tab-btn {active}" onclick="openTab({idx})">{html.escape(tab_name)} <span class="cnt">{cnt}</span></button>')
        headers = [c for c in df.columns if c not in HIDE_COLS]
        th_html = "".join(f'<th class="sortable" onclick="sortTable(this, {ci})">{html.escape(c)}</th>' for ci, c in enumerate(headers))
        rows_html = []
        for _, row in df.iterrows():
            tds = []
            for c in headers:
                cls = "num" if any(k in c for k in MONEY_KEYS) else ("ctr" if (c in ("찜", "진행상태", "현재단계") or "링크" in c or any(k in c for k in CENTER_KEYS)) else "")
                tds.append(f'<td class="{cls}">{fmt_cell(tab_name, row, c, row[c])}</td>')
            cat = html.escape(str(row.get("사업분야", ""))) if "사업분야" in df.columns else ""
            amt_attr = get_row_amount(row)
            rows_html.append(f'<tr data-cat="{cat}" data-amt="{amt_attr}">{"".join(tds)}</tr>')
        body_html = "".join(rows_html) if rows_html else f'<tr><td colspan="{max(len(headers),1)}" class="empty">표시할 데이터가 없습니다.</td></tr>'
        tab_panels.append(f'''
        <div class="panel {active}" id="panel-{idx}">
          <div class="table-wrap">
            <table>
              <thead><tr>{th_html}</tr></thead>
              <tbody>{body_html}</tbody>
            </table>
          </div>
        </div>''')

    if df_koica is not None and not df_koica.empty:
        k_headers = list(df_koica.columns)
        k_th = "".join(f'<th class="sortable" onclick="sortTable(this, {ci})">{html.escape(c)}</th>' for ci, c in enumerate(k_headers))
        k_rows = []
        for r_i, (_, row) in enumerate(df_koica.iterrows()):
            row_lk = koica_links[r_i] if koica_links and r_i < len(koica_links) else {}
            is_posted = "게시" in str(row.get("나라장터상태", ""))
            tr_cls = ' class="hl-row"' if is_posted else ""
            tds = []
            for c in k_headers:
                v = clean_val(row[c])
                cls = "num" if "입찰한도액" in c else ("ctr" if any(k in c for k in CENTER_KEYS) or "링크" in c else "")
                if c in row_lk:
                    lbl = str(v) if v else "바로가기"
                    cell_html = f'<a class="dl-btn" href="{html.escape(row_lk[c])}" target="_blank" rel="noopener">{html.escape(lbl)}</a>'
                elif "입찰한도액" in c and isinstance(v, (int, float)):
                    cell_html = f"{int(v):,}"
                elif isinstance(v, str) and v.startswith("http"):
                    cell_html = f'<a class="dl-btn" href="{html.escape(v)}" target="_blank" rel="noopener">바로가기</a>'
                else:
                    cell_html = html.escape(str(v))
                tds.append(f'<td class="{cls}">{cell_html}</td>')
            k_rows.append(f'<tr{tr_cls}>{"".join(tds)}</tr>')
        koica_section_html = f'''
        <div class="toolbar">
          <div style="font-weight:700;color:#1F4E78;">KOICA 2027년 기자재·구축 발주계획 (총 {len(df_koica)}건)</div>
          <div class="filters"><input type="search" id="koicaSearch" placeholder="수원국·발주명 검색..." oninput="filterKoica()"></div>
        </div>
        <div class="panel-pad"><div class="table-wrap"><table id="koicaTable"><thead><tr>{k_th}</tr></thead><tbody>{"".join(k_rows)}</tbody></table></div></div>'''
    else:
        koica_section_html = '<div class="info-card"><h2>코이카 발주계획</h2><p>아직 자동 생성된 <code>koica_plan.xlsx</code> 파일이 없습니다.</p></div>'

    stats_html = build_awards_stats_html(df_aw_tmp)

    links_html = '''
    <div class="admin-grid">
      <div class="admin-card"><h3>KOICA 전자조달</h3><p>연간 발주계획 및 입찰공고 직접 조회</p><a class="admin-btn primary" href="https://nebid.koica.go.kr/oep/orpl/orderPlanList.do" target="_blank" rel="noopener">바로가기 ↗</a></div>
      <div class="admin-card"><h3>KOICA ODA 도서관</h3><p>수원국별 기수행 사업 예비조사·종료평가 자료</p><a class="admin-btn primary" href="https://lib.koica.go.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
      <div class="admin-card"><h3>한국수출입은행 (EDCF)</h3><p>대외경제협력기금 사업·입찰 정보 조회</p><a class="admin-btn primary" href="https://www.edcfkorea.go.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
      <div class="admin-card"><h3>NIA (한국지능정보사회진흥원)</h3><p>국내·해외 디지털 정부 및 ICT 사업 입찰</p><a class="admin-btn primary" href="https://www.nia.or.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
      <div class="admin-card"><h3>NIPA (정보통신산업진흥원)</h3><p>SW·AI·디지털 전환 및 글로벌 진출 사업</p><a class="admin-btn primary" href="https://www.nipa.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
      <div class="admin-card"><h3>KIAT (한국산업기술진흥원)</h3><p>산업기술 ODA 및 국제공동기술개발 사업</p><a class="admin-btn primary" href="https://www.kiat.or.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
    </div>'''

    sheet_btn_top = f'<a class="sheet-btn" href="{html.escape(sheet_url)}" target="_blank" rel="noopener">관리자용 구글 시트 열기</a>' if sheet_url else ""
    sheet_admin_btn = f'<a class="admin-btn primary" href="{html.escape(sheet_url)}" target="_blank" rel="noopener">나라장터 구글 시트 열기</a>' if sheet_url else '<span class="muted">구글 시트 URL이 연결되지 않았습니다.</span>'
    g2b_run_url = f"{GITHUB_REPO_URL}/actions/workflows/run_scan.yml"
    koica_run_url = f"{GITHUB_REPO_URL}/actions/workflows/run_koica.yml"

    page = f'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">
<title>입찰 모니터링 통합 대시보드</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Malgun Gothic", sans-serif; background: #f4f6f9; color: #1e293b; min-height: 100vh; -webkit-text-size-adjust: 100%; }}
  .backdrop {{ display: none; position: fixed; inset: 0; background: rgba(15, 23, 42, 0.45); z-index: 90; }}
  .backdrop.open {{ display: block; }}
  .sidebar {{ position: fixed; top: 0; left: 0; height: 100vh; width: 250px; background: #163858; color: #fff; display: flex; flex-direction: column; padding: 14px 0; transform: translateX(-100%); transition: transform 0.22s ease; z-index: 100; box-shadow: 4px 0 18px rgba(0,0,0,0.2); }}
  .sidebar.open {{ transform: translateX(0); }}
  .sidebar-head {{ display: flex; align-items: center; justify-content: space-between; padding: 4px 16px 14px; border-bottom: 1px solid rgba(255,255,255,0.15); margin-bottom: 10px; }}
  .sidebar .brand {{ font-size: 16px; font-weight: 800; }}
  .close-btn {{ border: none; background: transparent; color: #dbeafe; font-size: 22px; cursor: pointer; padding: 2px 8px; border-radius: 4px; }}
  .close-btn:hover {{ background: rgba(255,255,255,0.12); color: #fff; }}
  .nav-btn {{ border: none; background: transparent; color: #dbeafe; text-align: left; padding: 13px 18px; font-size: 14px; font-weight: 600; cursor: pointer; border-left: 4px solid transparent; }}
  .nav-btn:hover {{ background: rgba(255,255,255,0.08); color: #fff; }}
  .nav-btn.active {{ background: rgba(255,255,255,0.14); color: #fff; border-left-color: #60a5fa; }}
  .nav-btn.admin-nav {{ margin-top: auto; color: #fde68a; border-top: 1px solid rgba(255,255,255,0.12); padding-top: 14px; }}
  .main {{ width: 100%; min-width: 0; display: flex; flex-direction: column; }}
  header {{ background: #1F4E78; color: #fff; padding: 10px 18px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; }}
  .header-left {{ display: flex; align-items: center; gap: 12px; }}
  .menu-toggle {{ border: 1px solid rgba(255,255,255,0.35); background: rgba(255,255,255,0.12); color: #fff; font-size: 18px; line-height: 1; padding: 6px 10px; border-radius: 6px; cursor: pointer; }}
  .menu-toggle:hover {{ background: rgba(255,255,255,0.22); }}
  header h1 {{ margin: 0; font-size: 18px; }}
  .header-right {{ display: flex; align-items: center; gap: 14px; flex-wrap: wrap; }}
  header .meta {{ font-size: 11.5px; opacity: 0.94; text-align: right; line-height: 1.2; }}
  .sheet-btn {{ display: inline-block; padding: 6px 12px; background: #fff; color: #1F4E78 !important; text-decoration: none; border-radius: 6px; font-size: 12.5px; font-weight: 700; white-space: nowrap; }}
  .sheet-btn:hover {{ background: #e2e8f0; }}
  .view {{ display: none; }}
  .view.active {{ display: block; }}
  .home-search-bar {{ display: flex; gap: 8px; padding: 16px 20px 4px; }}
  .home-search-bar input {{ flex: 1; padding: 11px 14px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 14px; background: #fff; }}
  .home-search-bar button {{ padding: 0 20px; border: none; border-radius: 8px; background: #1F4E78; color: #fff; font-size: 14px; font-weight: 700; cursor: pointer; white-space: nowrap; }}
  .home-search-bar button:hover {{ background: #163858; }}
  .home-split {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; padding: 0 20px 20px; align-items: stretch; }}
  .home-col {{ display: flex; flex-direction: column; gap: 14px; min-width: 0; }}
  .home-sub-split {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; min-width: 0; }}
  .home-widget {{ background: #fff; border: 1px solid #d9d9d9; border-radius: 10px; padding: 16px; min-width: 0; }}
  .widget-fill {{ flex: 1; display: flex; flex-direction: column; }}
  .widget-head {{ display: flex; align-items: center; justify-content: space-between; margin-bottom: 12px; padding-bottom: 8px; border-bottom: 1px solid #e2e8f0; }}
  .widget-head h3 {{ margin: 0; font-size: 14.5px; color: #1F4E78; }}
  .link-btn {{ border: none; background: transparent; color: #2563eb; font-size: 12px; font-weight: 600; cursor: pointer; padding: 2px 4px; }}
  .link-btn:hover {{ text-decoration: underline; }}
  .home-item {{ display: flex; align-items: flex-start; gap: 8px; padding: 8px 0; border-bottom: 1px solid #f1f5f9; }}
  .home-item:last-child {{ border-bottom: none; }}
  .home-item-body {{ min-width: 0; flex: 1; }}
  .home-item-title {{ font-size: 13px; font-weight: 600; color: #0f172a; line-height: 1.35; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .home-item-sub {{ font-size: 11.5px; color: #64748b; margin-top: 2px; }}
  .bar-row {{ margin-bottom: 10px; }}
  .bar-row:last-child {{ margin-bottom: 0; }}
  .bar-label {{ display: flex; justify-content: space-between; font-size: 12px; color: #334155; margin-bottom: 4px; }}
  .bar-track {{ height: 8px; background: #e2e8f0; border-radius: 999px; overflow: hidden; }}
  .bar-fill {{ height: 100%; background: #1F4E78; border-radius: 999px; }}
  .bar-fill.blue {{ background: #2563eb; }}
  .status-pill-row {{ display: flex; justify-content: space-between; align-items: center; padding: 7px 0; border-bottom: 1px solid #f1f5f9; font-size: 13px; font-weight: 600; }}
  .status-pill-row:last-child {{ border-bottom: none; }}
  #weeklySummaryBox {{ width: 100%; flex: 1; min-height: 190px; padding: 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 12px; line-height: 1.55; font-family: inherit; resize: vertical; background: #f8fafc; }}
  .toolbar {{ background: #fff; padding: 12px 20px; border-bottom: 1px solid #d9d9d9; display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
  .tabs-scroll {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
  .tab-btn {{ border: 1px solid #cbd5e1; background: #f8fafc; color: #334155; padding: 7px 12px; border-radius: 6px; font-size: 13px; cursor: pointer; font-weight: 600; white-space: nowrap; flex-shrink: 0; }}
  .tab-btn.active {{ background: #1F4E78; color: #fff; border-color: #1F4E78; }}
  .tab-btn .cnt {{ font-weight: 400; opacity: 0.85; margin-left: 4px; }}
  .filters {{ margin-left: auto; display: flex; gap: 8px; flex-wrap: wrap; }}
  input[type="search"], select {{ padding: 7px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; background: #fff; }}
  input[type="search"] {{ width: 200px; }}
  .panel {{ display: none; padding: 14px 20px; }}
  .panel.active {{ display: block; }}
  .panel-pad {{ padding: 14px 20px; }}
  .table-wrap {{ background: #fff; border: 1px solid #d9d9d9; border-radius: 8px; overflow: auto; max-height: calc(100vh - 140px); -webkit-overflow-scrolling: touch; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  thead th {{ position: sticky; top: 0; background: #1F4E78; color: #fff; padding: 9px 10px; border: 1px solid #2b5f8f; white-space: nowrap; z-index: 1; }}
  thead th.sortable {{ cursor: pointer; user-select: none; }}
  thead th.sortable:hover {{ background: #265d8f; }}
  tbody td {{ padding: 7px 10px; border: 1px solid #e2e8f0; vertical-align: middle; }}
  tbody tr:nth-child(even) {{ background: #f8fafc; }}
  tbody tr.hl-row {{ background: #FFF2CC !important; }}
  tbody tr:hover {{ background: #eef6ff; }}
  .ctr {{ text-align: center; white-space: nowrap; }}
  .num {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
  .bid-link {{ color: inherit; text-decoration: none; cursor: pointer; display: inline; }}
  .bid-link:visited {{ color: inherit; }}
  .bid-link:hover {{ color: #0563C1; text-decoration: underline; }}
  .ext-ico {{ display: inline-block; margin-left: 4px; font-size: 11px; color: #64748b; font-weight: 700; vertical-align: top; }}
  .bid-link:hover .ext-ico {{ color: #0563C1; }}
  .copy-btn {{ margin-left: 6px; padding: 1px 6px; font-size: 10.5px; border: 1px solid #cbd5e1; background: #f8fafc; color: #475569; border-radius: 4px; cursor: pointer; vertical-align: middle; }}
  .copy-btn:hover {{ background: #e2e8f0; color: #0f172a; }}
  .copy-btn.big {{ padding: 4px 10px; font-size: 11.5px; background: #1F4E78; color: #fff; border-color: #1F4E78; }}
  .new-badge {{ display: inline-block; margin-right: 5px; padding: 1px 5px; font-size: 10px; font-weight: 800; color: #fff; background: #dc2626; border-radius: 4px; vertical-align: middle; }}
  .dday {{ display: inline-block; margin-left: 4px; padding: 1px 6px; border-radius: 4px; font-size: 10.5px; font-weight: 700; flex-shrink: 0; }}
  .d-urgent {{ background: #fee2e2; color: #b91c1c; }}
  .d-soon {{ background: #ffedd5; color: #c2410c; }}
  .d-normal {{ background: #f1f5f9; color: #475569; }}
  .d-end {{ background: #e2e8f0; color: #64748b; }}
  .st-badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11.5px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }}
  .st-quote {{ background: #dbeafe; color: #1d4ed8; }}
  .st-check {{ background: #fef3c7; color: #b45309; }}
  .st-lock {{ background: #fee2e2; color: #b91c1c; }}
  .st-bid {{ background: #dcfce7; color: #15803d; }}
  .st-hold {{ background: #f1f5f9; color: #475569; }}
  .st-drop {{ background: #e2e8f0; color: #64748b; }}
  .st-default {{ background: #e0f2fe; color: #0369a1; }}
  .dl-btn {{ display: inline-block; padding: 4px 9px; background: #0563C1; color: #fff !important; text-decoration: none; border-radius: 4px; font-size: 11.5px; font-weight: 600; white-space: nowrap; }}
  .dl-btn:hover {{ background: #044a91; }}
  .empty {{ text-align: center; padding: 36px; color: #64748b; }}
  .info-card {{ margin: 20px; padding: 22px; background: #fff; border: 1px solid #d9d9d9; border-radius: 10px; line-height: 1.7; }}
  .info-card code {{ background: #f1f5f9; padding: 2px 6px; border-radius: 4px; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 12px; padding: 14px 20px; }}
  .kpi-card {{ background: #fff; border: 1px solid #d9d9d9; border-left: 5px solid #1F4E78; border-radius: 10px; padding: 15px 16px; }}
  .kpi-card.urgent {{ border-left-color: #dc2626; }}
  .kpi-card.blue {{ border-left-color: #2563eb; }}
  .kpi-card.green {{ border-left-color: #16a34a; }}
  .kpi-card.amber {{ border-left-color: #d97706; }}
  .kpi-label {{ font-size: 12px; color: #64748b; font-weight: 600; margin-bottom: 5px; }}
  .kpi-val {{ font-size: 24px; font-weight: 800; color: #0f172a; }}
  .kpi-val span {{ font-size: 13px; font-weight: 600; color: #64748b; margin-left: 2px; }}
  .stat-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(340px, 1fr)); gap: 16px; padding: 20px; }}
  .stat-panel {{ background: #fff; border: 1px solid #d9d9d9; border-radius: 10px; padding: 16px; }}
  .stat-panel h3 {{ margin: 0 0 12px; font-size: 15px; color: #1F4E78; }}
  .admin-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 16px; padding: 20px; }}
  .admin-card {{ background: #fff; border: 1px solid #d9d9d9; border-radius: 10px; padding: 20px; display: flex; flex-direction: column; gap: 10px; }}
  .admin-card h3 {{ margin: 0; font-size: 16px; color: #1F4E78; }}
  .admin-card p {{ margin: 0; font-size: 13px; color: #475569; line-height: 1.55; flex: 1; }}
  .admin-btn {{ display: inline-block; text-align: center; padding: 10px 14px; border-radius: 7px; font-size: 13.5px; font-weight: 700; text-decoration: none; }}
  .admin-btn.primary {{ background: #1F4E78; color: #fff !important; }}
  .admin-btn.primary:hover {{ background: #163858; }}
  .admin-btn.green {{ background: #15803d; color: #fff !important; }}
  .admin-btn.green:hover {{ background: #166534; }}
  .admin-btn.amber {{ background: #b45309; color: #fff !important; }}
  .admin-btn.amber:hover {{ background: #92400e; }}
  .muted {{ color: #64748b; font-size: 13px; }}

  @media (max-width: 900px) {{
    .home-split {{ grid-template-columns: 1fr; }}
    .home-sub-split {{ grid-template-columns: 1fr; }}
  }}
  @media (max-width: 768px) {{
    header {{ padding: 10px 12px; gap: 8px; }}
    header h1 {{ font-size: 16px; }}
    .header-right {{ width: 100%; justify-content: space-between; gap: 8px; }}
    header .meta {{ font-size: 11px; text-align: left; line-height: 1.25; }}
    .sheet-btn {{ padding: 6px 10px; font-size: 12px; }}
    .home-search-bar {{ padding: 12px 12px 0; }}
    .kpi-grid {{ padding: 12px; grid-template-columns: 1fr 1fr; gap: 10px; }}
    .kpi-card {{ padding: 13px; }}
    .kpi-val {{ font-size: 19px; }}
    .home-split {{ padding: 0 12px 12px; gap: 12px; }}
    .home-col {{ gap: 12px; }}
    .home-sub-split {{ gap: 12px; }}
    .toolbar {{ padding: 10px 12px; gap: 10px; flex-direction: column; align-items: stretch; }}
    .tabs-scroll {{ flex-wrap: nowrap; overflow-x: auto; padding-bottom: 4px; -webkit-overflow-scrolling: touch; scrollbar-width: none; }}
    .tabs-scroll::-webkit-scrollbar {{ display: none; }}
    .tab-btn {{ padding: 8px 12px; font-size: 12.5px; }}
    .filters {{ margin-left: 0; width: 100%; flex-wrap: wrap; }}
    select {{ flex: 1; min-width: 105px; font-size: 12.5px; padding: 7px 6px; }}
    input[type="search"] {{ width: 100%; font-size: 13px; padding: 8px 10px; }}
    .panel, .panel-pad {{ padding: 8px 10px; }}
    .table-wrap {{ max-height: calc(100vh - 205px); border-radius: 6px; }}
    table {{ font-size: 12px; }}
    thead th {{ padding: 8px; font-size: 12px; }}
    tbody td {{ padding: 8px; }}
    .dl-btn {{ padding: 5px 10px; font-size: 11.5px; }}
    .stat-grid {{ padding: 12px; grid-template-columns: 1fr; }}
    .info-card {{ margin: 12px; padding: 16px; }}
    .admin-grid {{ padding: 12px; gap: 12px; grid-template-columns: 1fr; }}
  }}
</style>
</head>
<body>
<div id="backdrop" class="backdrop" onclick="toggleMenu(false)"></div>
<nav id="sidebar" class="sidebar">
  <div class="sidebar-head">
    <div class="brand">입찰 통합 대시보드</div>
    <button class="close-btn" onclick="toggleMenu(false)" aria-label="메뉴 닫기">×</button>
  </div>
  <button class="nav-btn active" data-view="home" onclick="openView('home', this)">홈</button>
  <button class="nav-btn" data-view="g2b" onclick="openView('g2b', this)">나라장터 공고 모니터링</button>
  <button class="nav-btn" data-view="koica" onclick="openView('koica', this)">코이카 발주계획</button>
  <button class="nav-btn" data-view="stats" onclick="openView('stats', this)">낙찰 통계</button>
  <button class="nav-btn" data-view="links" onclick="openView('links', this)">유관기관 바로가기</button>
  <button class="nav-btn admin-nav" data-view="admin" onclick="openView('admin', this)">관리자 메뉴</button>
</nav>
<div class="main">
  <header>
    <div class="header-left">
      <button class="menu-toggle" onclick="toggleMenu()" aria-label="메뉴 열기/닫기">☰</button>
      <h1 id="pageTitle">홈</h1>
    </div>
    <div class="header-right">
      {sheet_btn_top}
      <div class="meta">마지막 갱신: {html.escape(updated_at)} (KST)<br>운영시간: 평일 08:00~22:30 (30분마다 갱신)</div>
    </div>
  </header>

  <section id="view-home" class="view active">{home_html}</section>

  <section id="view-g2b" class="view">
    <div class="toolbar">
      <div class="tabs-scroll">{"".join(tab_buttons)}</div>
      <div class="filters">
        <select id="catFilter" onchange="applyFilter()">
          <option value="">전체 분야</option>
          <option value="ICT·인프라">ICT·인프라</option>
          <option value="방송·영상·음향">방송·영상·음향</option>
          <option value="교육·연구장비">교육·연구장비</option>
          <option value="ODA사업">ODA사업</option>
          <option value="확인필요">확인필요</option>
        </select>
        <select id="amtFilter" onchange="applyFilter()">
          <option value="0">전체 금액</option>
          <option value="100000000">1억 이상</option>
          <option value="500000000">5억 이상</option>
          <option value="1000000000">10억 이상</option>
        </select>
        <input type="search" id="searchBox" placeholder="공고명·기관명 검색..." oninput="applyFilter()">
      </div>
    </div>
    {"".join(tab_panels)}
  </section>

  <section id="view-koica" class="view">{koica_section_html}</section>
  <section id="view-stats" class="view">{stats_html}</section>
  <section id="view-links" class="view">{links_html}</section>

  <section id="view-admin" class="view">
    <div class="info-card" style="margin-bottom:0;">
      <h2 style="margin-top:0;">관리자 메뉴</h2>
      <p style="margin-bottom:0;">아래 버튼은 <strong>본인 구글 계정 / GitHub 계정</strong>으로 로그인된 상태에서만 수정·실행할 수 있습니다.</p>
    </div>
    <div class="admin-grid">
      <div class="admin-card"><h3>1. 나라장터 관리자</h3><p>구글 시트에서 <strong>찜 체크박스(☑)</strong> 클릭, <strong>5. 찜한공고 진행상태 드롭다운</strong>, <strong>관심키워드</strong>를 직접 수정합니다.</p>{sheet_admin_btn}</div>
      <div class="admin-card"><h3>2. 나라장터 강제 갱신</h3><p>30분 주기를 기다리지 않고 열린 GitHub 화면에서 <strong>Run workflow</strong>를 눌러 지금 즉시 갱신합니다.</p><a class="admin-btn amber" href="{html.escape(g2b_run_url)}" target="_blank" rel="noopener">나라장터 강제 갱신</a></div>
      <div class="admin-card"><h3>3. 코이카 강제 갱신</h3><p>매일 아침 09:00 자동 실행을 기다리지 않고 지금 즉시 <code>koica_plan.xlsx</code>를 새로 생성합니다.</p><a class="admin-btn green" href="{html.escape(koica_run_url)}" target="_blank" rel="noopener">코이카 강제 갱신</a></div>
    </div>
  </section>
</div>
<script>
  const titles = {{ home: '홈', g2b: '나라장터 공고 모니터링', koica: '코이카 발주계획', stats: '낙찰 통계', links: '유관기관 바로가기', admin: '관리자 메뉴' }};
  let currentTabIdx = 0;

  function toggleMenu(forceState) {{
    const sb = document.getElementById('sidebar');
    const bd = document.getElementById('backdrop');
    const willOpen = (typeof forceState === 'boolean') ? forceState : !sb.classList.contains('open');
    sb.classList.toggle('open', willOpen);
    bd.classList.toggle('open', willOpen);
  }}

  function renderView(name, tabIdx) {{
    if (!titles[name]) name = 'home';
    document.querySelectorAll('.nav-btn').forEach(b => {{
      b.classList.toggle('active', b.getAttribute('data-view') === name);
    }});
    document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
    document.getElementById('view-' + name).classList.add('active');
    document.getElementById('pageTitle').textContent = titles[name] || '';
    if (name === 'g2b' && typeof tabIdx === 'number') {{
      renderTab(tabIdx);
    }}
    toggleMenu(false);
    window.scrollTo(0, 0);
  }}

  function pushViewState(name, tabIdx) {{
    const hash = (name === 'g2b' && typeof tabIdx === 'number') ? `#g2b-${{tabIdx}}` : `#${{name}}`;
    if (location.hash !== hash) {{
      history.pushState({{ view: name, tab: (typeof tabIdx === 'number' ? tabIdx : null) }}, '', hash);
    }}
  }}

  function openView(name, btn) {{
    const tabIdx = (name === 'g2b') ? currentTabIdx : null;
    pushViewState(name, tabIdx);
    renderView(name, tabIdx);
  }}

  function openViewByName(name, tabIdx) {{
    const resolvedTab = (typeof tabIdx === 'number') ? tabIdx : (name === 'g2b' ? currentTabIdx : null);
    pushViewState(name, resolvedTab);
    renderView(name, resolvedTab);
  }}

  function jumpToSearch() {{
    const q = (document.getElementById('homeQuickSearch')?.value || '').trim();
    openViewByName('g2b', 2);
    document.getElementById('searchBox').value = q;
    applyFilter();
  }}

  function renderTab(idx) {{
    currentTabIdx = idx;
    document.querySelectorAll('.tab-btn').forEach((b, i) => b.classList.toggle('active', i === idx));
    document.querySelectorAll('.panel').forEach((p, i) => p.classList.toggle('active', i === idx));
    applyFilter();
  }}

  function openTab(idx) {{
    pushViewState('g2b', idx);
    renderTab(idx);
  }}

  function parseHash(hashStr) {{
    const h = (hashStr || '').replace(/^#/, '');
    if (!h) return {{ view: 'home', tab: null }};
    if (h.startsWith('g2b-')) {{
      const n = parseInt(h.slice(4), 10);
      return {{ view: 'g2b', tab: isNaN(n) ? 0 : n }};
    }}
    return {{ view: titles[h] ? h : 'home', tab: null }};
  }}

  window.addEventListener('popstate', (e) => {{
    const st = e.state || parseHash(location.hash);
    renderView(st.view || 'home', st.tab);
  }});

  window.addEventListener('DOMContentLoaded', () => {{
    const initial = parseHash(location.hash);
    history.replaceState(initial, '', location.hash || '#home');
    renderView(initial.view, initial.tab);
  }});

  function applyFilter() {{
    const q = document.getElementById('searchBox').value.trim().toLowerCase();
    const cat = document.getElementById('catFilter').value;
    const minAmt = parseFloat(document.getElementById('amtFilter').value || '0');
    const panel = document.querySelector('#view-g2b .panel.active');
    if (!panel) return;
    panel.querySelectorAll('tbody tr').forEach(tr => {{
      const txt = tr.innerText.toLowerCase();
      const rowCat = tr.getAttribute('data-cat') || '';
      const rowAmt = parseFloat(tr.getAttribute('data-amt') || '0');
      tr.style.display = ((!q || txt.includes(q)) && (!cat || rowCat === cat) && (minAmt === 0 || rowAmt >= minAmt)) ? '' : 'none';
    }});
  }}
  function filterKoica() {{
    const q = (document.getElementById('koicaSearch')?.value || '').trim().toLowerCase();
    document.querySelectorAll('#koicaTable tbody tr').forEach(tr => {{
      tr.style.display = (!q || tr.innerText.toLowerCase().includes(q)) ? '' : 'none';
    }});
  }}
  function copyText(btn) {{
    const txt = btn.getAttribute('data-copy') || '';
    if (!txt) return;
    navigator.clipboard.writeText(txt).then(() => {{
      const orig = btn.textContent;
      btn.textContent = '복사됨';
      setTimeout(() => {{ btn.textContent = orig; }}, 1200);
    }});
  }}
  function copyWeekly() {{
    const box = document.getElementById('weeklySummaryBox');
    if (!box) return;
    navigator.clipboard.writeText(box.value).then(() => {{
      alert('주간 활동 현황이 복사되었습니다.');
    }});
  }}
  function sortTable(th, colIdx) {{
    const table = th.closest('table');
    const tbody = table.querySelector('tbody');
    const rows = Array.from(tbody.querySelectorAll('tr'));
    if (rows.length <= 1) return;
    const curDir = th.getAttribute('data-sort') === 'asc' ? 'desc' : 'asc';
    table.querySelectorAll('th').forEach(h => h.removeAttribute('data-sort'));
    th.setAttribute('data-sort', curDir);
    rows.sort((a, b) => {{
      const ta = (a.children[colIdx]?.innerText || '').trim();
      const tb = (b.children[colIdx]?.innerText || '').trim();
      const na = parseFloat(ta.replace(/,/g, '').replace(/[^0-9.-]/g, ''));
      const nb = parseFloat(tb.replace(/,/g, '').replace(/[^0-9.-]/g, ''));
      const isNum = !isNaN(na) && !isNaN(nb) && /^[0-9,.\s원%]+$/.test(ta) && /^[0-9,.\s원%]+$/.test(tb);
      if (isNum) return curDir === 'asc' ? na - nb : nb - na;
      return curDir === 'asc' ? ta.localeCompare(tb, 'ko') : tb.localeCompare(ta, 'ko');
    }});
    rows.forEach(r => tbody.appendChild(r));
  }}
</script>
</body>
</html>'''
    with open("index.html", "w", encoding="utf-8") as f:
        f.write(page)
    print("   -> 통합 대시보드 index.html 생성 완료")

# ==========================================
# 실행 시작
# ==========================================
print("0. 구글 시트 연결 및 찜(☑)/진행상태/관심키워드 동기화 중...")
sh = connect_gsheet()
df_favorites, fav_keys, fav_title_keys = load_and_sync_favorites_gsheet(sh)
watch_keywords = load_and_style_watchlist_keywords_gsheet(sh)

t1 = time.time()
print("1. 나라장터 API 동시 수집 중 (최대 10페이지)...")
plan_base = "https://apis.data.go.kr/1230000/ao/OrderPlanSttusService"
plan_extra = {"orderBgnYm": start_ym, "orderEndYm": end_ym}
prespec_base = "https://apis.data.go.kr/1230000/ao/HrcspSsstndrdInfoService"
bid_base = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService02"
scs_base = "https://apis.data.go.kr/1230000/as/ScsbidInfoService"

tasks = {
    "plan_thng": (plan_base, "getOrderPlanSttusListThng", "물품", plan_extra, 10),
    "plan_servc": (plan_base, "getOrderPlanSttusListServc", "용역", plan_extra, 10),
    "plan_frgcpt": (plan_base, "getOrderPlanSttusListFrgcpt", "외자", plan_extra, 10),
    "pre_thng": (prespec_base, "getPublicPrcureThngInfoThng", "물품", None, 10),
    "pre_servc": (prespec_base, "getPublicPrcureThngInfoServc", "용역", None, 10),
    "pre_frgcpt": (prespec_base, "getPublicPrcureThngInfoFrgcpt", "외자", None, 10),
    "bid_thng": (bid_base, "getBidPblancListInfoThng02", "물품", None, 10),
    "bid_servc": (bid_base, "getBidPblancListInfoServc02", "용역", None, 10),
    "bid_frgcpt": (bid_base, "getBidPblancListInfoFrgcpt02", "외자", None, 10),
    "scs_thng": (scs_base, "getScsbidListSttusThng", "물품", None, 10),
    "scs_servc": (scs_base, "getScsbidListSttusServc", "용역", None, 10),
    "scs_frgcpt": (scs_base, "getScsbidListSttusFrgcpt", "외자", None, 10),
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

print("2. 타겟 사업 분류 중...")
filtered_plans = [p for p in raw_plans if match_keywords(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""), p.get("orderInsttNm", "") or p.get("dminsttNm", ""))]
filtered_prespec = [p for p in raw_prespec if match_keywords(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""), p.get("orderInsttNm", ""))]
filtered_bids = [b for b in raw_bids if match_keywords(b.get("bidNtceNm", ""), b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))]

plan_texts = [f"{p.get('bizNm', '') or p.get('prdctClsfcNoNm', '')} (기관: {p.get('orderInsttNm', '') or p.get('dminsttNm', '')})" for p in filtered_plans]
pre_texts = [f"{p.get('bizNm', '') or p.get('prdctClsfcNoNm', '')} (기관: {p.get('orderInsttNm', '')})" for p in filtered_prespec]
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
            "찜": is_favorited(row_key, title, fav_keys, fav_title_keys),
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
    title = p.get("bizNm", "") or p.get("prdctClsfcNoNm", "")
    org = p.get("orderInsttNm", "")
    info = ai_cache.get(txt) or fallback_classify(title, org)
    if info.get("사업분야") != "제외":
        raw_amt = str(p.get("asignBdgtAmt", "")).replace(",", "").strip()
        amt_val = int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt
        reg_no = str(p.get("bfSpecRgstNo", "")).strip()
        row_key = extract_key_from_row({"사전규격등록번호": reg_no, "품명/사업명": title})
        prespec_results.append({
            "찜": is_favorited(row_key, title, fav_keys, fav_title_keys),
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
            "찜": is_favorited(row_key, title, fav_keys, fav_title_keys),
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

tracking_results = []
if watch_keywords:
    for p in raw_plans:
        title = str(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""))
        org = str(p.get("orderInsttNm", "") or p.get("dminsttNm", ""))
        matched_kw = [kw for kw in watch_keywords if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(p.get("sumOrderAmt", "") or p.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "발주계획",
                "업무구분": p.get("업무구분", ""),
                "공고/등록번호": str(p.get("orderPlanNo", "") or p.get("orderPlanUntyNo", "")).strip(),
                "사업명": title,
                "발주/수요기관": org,
                "예산/추정가격": int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt,
                "등록일시": str(p.get("nticeDt", "") or p.get("rgstDt", "")).strip(),
                "마감일시": f"{p.get('orderYear', '')}/{p.get('orderMnth', '')}".strip("/"),
                "바로가기링크": "",
            })

    for p in raw_prespec:
        title = str(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""))
        org = str(p.get("orderInsttNm", ""))
        matched_kw = [kw for kw in watch_keywords if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(p.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "사전규격",
                "업무구분": p.get("업무구분", ""),
                "공고/등록번호": str(p.get("bfSpecRgstNo", "")).strip(),
                "사업명": title,
                "발주/수요기관": org,
                "예산/추정가격": int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt,
                "등록일시": str(p.get("rgstDt", "")).strip(),
                "마감일시": str(p.get("opninRgstClseDt", "")).strip(),
                "바로가기링크": "",
            })

    for b in raw_bids:
        title = str(b.get("bidNtceNm", ""))
        org = str(b.get("ntceInsttNm", "") or b.get("dminsttNm", ""))
        matched_kw = [kw for kw in watch_keywords if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(b.get("presmptPrce", "") or b.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "본규격",
                "업무구분": b.get("업무구분", ""),
                "공고/등록번호": f"{b.get('bidNtceNo', '')}-{b.get('bidNtceOrd', '')}",
                "사업명": title,
                "발주/수요기관": org,
                "예산/추정가격": int(float(raw_amt)) if raw_amt.replace(".", "", 1).isdigit() else raw_amt,
                "등록일시": str(b.get("bidNtceDt", "")).strip(),
                "마감일시": str(b.get("bidClseDt", "")).strip(),
                "바로가기링크": str(b.get("bidNtceUrl", "")).strip(),
            })

dedup_track = {}
no_title_track = []
for item in tracking_results:
    t_key = norm_title_key(item.get("사업명", ""))
    if not t_key:
        no_title_track.append(item)
        continue
    cur_rank = stage_rank(item.get("현재단계", ""))
    cur_dt = str(item.get("등록일시", "") or "")
    if t_key not in dedup_track:
        dedup_track[t_key] = item
    else:
        prev = dedup_track[t_key]
        prev_rank = stage_rank(prev.get("현재단계", ""))
        prev_dt = str(prev.get("등록일시", "") or "")
        if (cur_rank > prev_rank) or (cur_rank == prev_rank and cur_dt > prev_dt):
            dedup_track[t_key] = item

tracking_results = list(dedup_track.values()) + no_title_track
stage_order = {"본규격": 0, "사전규격": 1, "발주계획": 2}
tracking_results.sort(key=lambda x: x.get("등록일시", ""), reverse=True)
tracking_results.sort(key=lambda x: stage_order.get(x.get("현재단계", ""), 9))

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

print("3. 구글 시트(1~6번 탭) 업데이트 및 체크박스/드롭다운/서식 적용 중...")

TRACK_COLS = ["매칭키워드", "현재단계", "업무구분", "공고/등록번호", "사업명", "발주/수요기관", "예산/추정가격", "등록일시", "마감일시", "바로가기링크"]
FAV_COLS = ["찜", "진행상태", "찜한일시", "원본시트", "사업분야", "업무구분", "공고/등록번호", "사업명", "발주/수요기관", "예산/추정가격", "등록일시", "마감/발주시기", "링크"]

df_plan_out = pd.DataFrame(plan_results) if plan_results else pd.DataFrame()
df_pre_out = pd.DataFrame(prespec_results) if prespec_results else pd.DataFrame()
df_bid_out = pd.DataFrame(bid_results) if bid_results else pd.DataFrame()
df_track_out = pd.DataFrame(tracking_results) if tracking_results else pd.DataFrame(columns=TRACK_COLS)

if not df_favorites.empty:
    df_fav_out = df_favorites.drop(columns=["고유키"], errors="ignore")
    for c in FAV_COLS:
        if c not in df_fav_out.columns:
            df_fav_out[c] = ""
    df_fav_out = df_fav_out[FAV_COLS]
else:
    df_fav_out = pd.DataFrame(columns=FAV_COLS)

if plan_results:
    write_and_style_sheet(sh, "1. 발주계획", df_plan_out, use_checkbox=True)
if prespec_results:
    write_and_style_sheet(sh, "2. 사전규격", df_pre_out, use_checkbox=True)
if bid_results:
    write_and_style_sheet(sh, "3. 본규격", df_bid_out, use_checkbox=True)

write_and_style_sheet(sh, "4. 관심키워드 사업", df_track_out, min_rows=30)
write_and_style_sheet(sh, "5. 찜한공고", df_fav_out, min_rows=30, status_dropdown=True)

if not df_awards.empty:
    write_and_style_sheet(sh, "6. 낙찰결과", df_awards)

df_koica, koica_links = load_koica_excel()

generate_html_dashboard(
    {
        "1. 발주계획": df_plan_out,
        "2. 사전규격": df_pre_out,
        "3. 본규격": df_bid_out,
        "4. 관심키워드 사업": df_track_out,
        "5. 찜한공고": df_fav_out,
        "6. 낙찰결과": df_awards if not df_awards.empty else pd.DataFrame(),
    },
    today.strftime("%Y-%m-%d %H:%M"),
    sh.url,
    df_koica,
    koica_links,
)

print(f"\n전체 완료! 총 소요시간: {time.time() - t_start_all:.1f}초")
