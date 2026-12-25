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
EXT_ORGS_EXCEL_PATH = "ext_orgs.xlsx"
GITHUB_REPO_URL = "https://github.com/pumpit700/g2b-auto"
# ==========================================

# 관심키워드 / 제외키워드 (구글 시트 탭을 따로 만들지 않고 코드에서 직접 관리)
WATCH_KEYWORDS = [
    "한국국제협력단",
    "수출입은행",
    "네트워크",
    "전산업무환경",
]
EXCLUDE_KEYWORDS = [
    "유지보수",
    "감리",
]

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
FINAL_SHEET_ORDER = [
    "1. 발주계획",
    "2. 사전규격",
    "3. 본규격",
    "4. 관심키워드 사업",
    "5. 찜한공고",
    "6. 낙찰결과",
]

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

def cleanup_and_reorder_sheets(sh):
    # 불필요한 기존 시트 삭제 및 1~6번 순서 정렬
    remove_targets = {"관심키워드", "4. 관심사업", "제외키워드"}
    existing = {ws.title: ws for ws in sh.worksheets()}
    for t in remove_targets:
        if t in existing and len(existing) > 1:
            try:
                sh.del_worksheet(existing[t])
                del existing[t]
                print(f"   -> 불필요 시트 삭제: {t}")
            except Exception as e:
                print(f"   -> 시트 삭제 안내({t}): {e}")

    ordered_ws = []
    for name in FINAL_SHEET_ORDER:
        if name in existing:
            ordered_ws.append(existing[name])
    if ordered_ws:
        try:
            sh.reorder_worksheets(ordered_ws)
            print("   -> 시트 번호 순서 정렬 완료 (1~6번)")
        except Exception as e:
            print(f"   -> 시트 정렬 안내: {e}")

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
# 엑셀 로드 (코이카 / 유관기관)
# ==========================================
def load_excel_with_links(path):
    if not os.path.exists(path):
        return pd.DataFrame(), []
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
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
        print(f"   [{path}] 엑셀 로드 안내: {e}")
        return pd.DataFrame(), []

# ==========================================
# 구글 시트 서식 + 체크박스 + 진행상태 드롭다운
# ==========================================
CENTER_KEYS = ("사업분야", "세부분류", "적합도", "구분", "번호", "담당자", "일자", "일시", "마감", "발주시기", "단계", "키워드", "투찰률", "업체수", "매칭출처", "원본시트", "수원국", "입찰구분", "계약방법", "발주예정시기", "나라장터상태", "진행상태", "전환여부")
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
    if col_name in ("적합도", "전환여부"):
        return 95
    if col_name == "진행상태":
        return 125
    if col_name in ("사업분야", "세부분류"):
        return 145
    if any(k in col_name for k in ("품명", "사업명", "공고명", "발주명")):
        return 380
    if "비고" in col_name or "핵심키워드" in col_name:
        return 260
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

def load_prev_tracking_stages(sh):
    prev_map = {}
    try:
        ws = sh.worksheet("4. 관심키워드 사업")
        for r in ws.get_all_records():
            tk = norm_title_key(r.get("사업명", ""))
            st = str(r.get("현재단계", "")).strip()
            if tk and st:
                prev_map[tk] = st
    except Exception:
        pass
    return prev_map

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

def match_keywords(title, org=""):
    combined = f"{title} {org}".upper()
    if any(ex.upper() in combined for ex in EXCLUDE_KEYWORDS if ex):
        return False
    return any(k.upper() in combined for k in keywords)

def fallback_classify(title, org=""):
    t = f"{title} {org}".upper()
    if any(k.upper() in t for k in EXCLUDE_KEYWORDS if k):
        return {"사업분야": "제외", "세부분류": "", "적합도": "하", "핵심키워드": ""}
    if any(k in t for k in ("ODA", "코이카", "KOICA", "수출입은행", "EDCF", "무상원조", "대외경제협력기금", "개도국", "해외조달", "한국국제협력단")):
        return {"사업분야": "ODA사업", "세부분류": "ODA조달", "적합도": "상", "핵심키워드": "#ODA #해외조달"}
    if any(k in t for k in ("서버", "GPU", "스토리지")):
        return {"사업분야": "ICT·인프라", "세부분류": "서버", "적합도": "상", "핵심키워드": "#서버 #인프라"}
    if any(k in t for k in ("네트워크", "스위치", "방화벽", "통신", "ICT")):
        return {"사업분야": "ICT·인프라", "세부분류": "네트워크", "적합도": "상", "핵심키워드": "#네트워크 #ICT"}
    if any(k in t for k in ("방송", "음향", "영상", "스튜디오", "전광판", "LED")):
        return {"사업분야": "방송·영상·음향", "세부분류": "방송·음향", "적합도": "중", "핵심키워드": "#방송 #영상"}
    if any(k in t for k in ("실험", "실습", "현미경", "분석기", "측정", "기자재", "강의실", "시뮬레이션")):
        return {"사업분야": "교육·연구장비", "세부분류": "실험·교육장비", "적합도": "중", "핵심키워드": "#기자재 #교육장비"}
    if any(k in t for k in ("의료", "검사", "진단", "병원", "X선")):
        return {"사업분야": "교육·연구장비", "세부분류": "의료·검사장비", "적합도": "중", "핵심키워드": "#의료장비"}
    if any(k in t for k in ("시스템", "플랫폼", "인프라", "구축")):
        return {"사업분야": "ICT·인프라", "세부분류": "통합시스템", "적합도": "중", "핵심키워드": "#시스템 #구축"}
    return {"사업분야": "확인필요", "세부분류": "기타장비", "적합도": "하", "핵심키워드": ""}

ai_cache = {}

def _classify_batch(batch_texts):
    prompt = f"""
    공공조달 입찰 분석 전문가로서 아래 목록을 타겟 사업으로 분류하고 우리 회사(ICT 인프라/기자재/ODA) 적합도와 핵심키워드(2~3개)를 뽑아주세요.
    [타겟] 방송·영상·음향 / ICT·인프라 / 교육·연구장비 / ODA사업
    [제외] 단순 유지보수 용역, 감리 사업은 반드시 "제외"
    JSON 배열로만 답변: [{{"index": 0, "사업분야": "ICT·인프라", "세부분류": "서버", "적합도": "상", "핵심키워드": "#서버 #구축 #ICT"}}]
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
                "적합도": item.get("적합도", "중"),
                "핵심키워드": item.get("핵심키워드", ""),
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
    print(f"   -> AI 분류/적합도 분석 {len(uncached)}건 ({len(batches)}회 분할) 처리 중...")
    for idx, batch in enumerate(batches):
        res = _classify_batch(batch)
        ai_cache.update(res)
        if idx < len(batches) - 1:
            time.sleep(4.5)

# ==========================================
# 통합 웹 대시보드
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

def fit_badge_html(val):
    s = str(val or "").strip()
    cls = {"상": "fit-hi", "중": "fit-mid", "하": "fit-lo"}.get(s, "fit-mid")
    return f'<span class="fit-badge {cls}">{html.escape(s)}</span>' if s else ""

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

def build_org_history_map(df_awards):
    org_map = {}
    if df_awards is None or df_awards.empty or "수요기관" not in df_awards.columns:
        return org_map
    df = df_awards.copy()
    df["_rate"] = df["투찰률(%)"].apply(parse_num_safe) if "투찰률(%)" in df.columns else 0.0
    for org, grp in df.groupby("수요기관"):
        org_s = str(org or "").strip()
        if not org_s:
            continue
        rates = grp["_rate"][grp["_rate"] > 0]
        avg_rate = round(float(rates.mean()), 2) if len(rates) > 0 else 0.0
        top_cos = []
        if "1순위낙찰업체" in grp.columns:
            vc = grp["1순위낙찰업체"].astype(str).str.strip()
            vc = vc[vc != ""].value_counts().head(3)
            top_cos = [f"{name} ({cnt}건)" for name, cnt in vc.items()]
        org_map[org_s] = {
            "count": int(len(grp)),
            "avg_rate": avg_rate,
            "top_cos": top_cos,
        }
    return org_map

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

def build_calendar_html(df_fav):
    import calendar
    cal = calendar.Calendar(firstweekday=6)
    year, month = today_date.year, today_date.month
    events = {}
    if df_fav is not None and not df_fav.empty and "마감/발주시기" in df_fav.columns:
        for _, r in df_fav.iterrows():
            d = parse_date_safe(r.get("마감/발주시기", ""))
            if d and d.year == year and d.month == month:
                events.setdefault(d.day, []).append({
                    "title": str(r.get("사업명", "")),
                    "status": str(r.get("진행상태", "")),
                })

    weeks_html = ""
    for week in cal.monthdayscalendar(year, month):
        tds = ""
        for day in week:
            if day == 0:
                tds += '<td class="cal-empty"></td>'
            else:
                is_today = " cal-today" if day == today_date.day else ""
                ev_html = "".join(
                    f'<div class="cal-ev" title="{html.escape(e["title"])}">[{html.escape(e["status"] or "찜")}] {html.escape(e["title"][:16])}</div>'
                    for e in events.get(day, [])
                )
                tds += f'<td class="cal-cell{is_today}"><div class="cal-day">{day}</div>{ev_html}</td>'
        weeks_html += f'<tr>{tds}</tr>'

    return f'''
    <div class="panel-pad">
      <div class="home-widget">
        <div class="widget-head"><h3>찜한공고 마감 일정 ({year}년 {month}월)</h3><button class="link-btn" onclick="openViewByName('g2b', 4)">찜한공고 목록</button></div>
        <div class="table-wrap" style="max-height:none;">
          <table class="cal-table">
            <thead><tr><th>일</th><th>월</th><th>화</th><th>수</th><th>목</th><th>금</th><th>토</th></tr></thead>
            <tbody>{weeks_html}</tbody>
          </table>
        </div>
      </div>
    </div>'''

def generate_html_dashboard(tabs_dict, updated_at, sheet_url="", df_koica=None, koica_links=None, df_ext=None, ext_links=None):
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

    df_aw_tmp = tabs_dict.get("6. 낙찰결과", pd.DataFrame())
    org_history_map = build_org_history_map(df_aw_tmp)

    def fmt_cell(tab_name, row, col, val):
        v = clean_val(val)
        if col == "찜":
            return "★" if is_checked_fav(v) else ""
        if col == "적합도":
            return fit_badge_html(v)
        if col == "진행상태":
            return status_badge_html(v)
        if col == "전환여부":
            s = str(v or "").strip()
            return f'<span class="st-badge st-bid">{html.escape(s)}</span>' if s else ""
        if col == "현재단계":
            stage_cls = {
                "본규격": "st-quote",
                "사전규격": "st-check",
                "발주계획": "st-hold",
            }.get(str(v).strip(), "st-default")
            return f'<span class="st-badge {stage_cls}">{html.escape(str(v))}</span>'
        if col in ("발주/수요기관", "발주기관", "수요기관"):
            org_s = str(v).strip()
            if org_s in org_history_map:
                return f'{html.escape(org_s)}<button type="button" class="org-btn" data-org="{html.escape(org_s, quote=True)}" onclick="showOrgHist(this)">이력</button>'
            return html.escape(org_s)
        if col in ("마감일시", "의견등록마감일", "마감/발주시기"):
            base = html.escape(str(v))
            badge = dday_badge_html(v)
            return f'{base} {badge}' if badge else base
        if col == "공고번호":
            bid_no_s = str(v).strip()
            ord_match = re.search(r"-(\d{2})$", bid_no_s)
            if ord_match and int(ord_match.group(1)) > 0:
                return f'{html.escape(bid_no_s)} <span class="amend-badge">정정 {ord_match.group(1)}</span>'
            return html.escape(bid_no_s)
        if col == "규격서첨부":
            urls = [str(row.get(k, "") or "").strip() for k in ("규격서링크1", "규격서링크2", "규격서링크3")]
            urls = [u for u in urls if u.startswith("http")]
            if not urls:
                return "-"
            if len(urls) == 1:
                return f'<a class="dl-btn" href="{html.escape(urls[0])}" target="_blank" rel="noopener">규격서 1</a>'
            return " ".join(f'<a class="dl-btn" href="{html.escape(u)}" target="_blank" rel="noopener">#{i+1}</a>' for i, u in enumerate(urls))
        if col in ("사업명", "품명/사업명", "공고명") and str(v).strip():
            title_str = str(v)
            row_id = html.escape(str(extract_key_from_row(row) or title_str), quote=True)
            new_badge = '<span class="new-badge">NEW</span>' if is_row_new(row) else ""
            kw_tag = str(row.get("핵심키워드", "") or "").strip()
            kw_html = f'<div class="kw-sub">{html.escape(kw_tag)}</div>' if kw_tag else ""
            if tab_name in ("1. 발주계획", "2. 사전규격"):
                escaped_js = html.escape(title_str, quote=True)
                return f'{new_badge}<span class="read-target" data-rid="{row_id}">{html.escape(title_str)}</span><button type="button" class="copy-btn" data-copy="{escaped_js}" onclick="copyText(this)">복사</button>{kw_html}'
            url = resolve_direct_bid_link(row)
            if url:
                return f'{new_badge}<a class="bid-link read-target" data-rid="{row_id}" href="{html.escape(url)}" target="_blank" rel="noopener" onclick="markRead(this)">{html.escape(title_str)}<span class="ext-ico" aria-hidden="true">↗</span></a>{kw_html}'
            return f'{new_badge}<span class="read-target" data-rid="{row_id}">{html.escape(title_str)}</span>{kw_html}'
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
            promo = f'<span class="st-badge st-bid">{html.escape(str(r.get("전환여부", "")))}</span>' if str(r.get("전환여부", "")).strip() else ""
            t_html = f'<a class="bid-link" href="{html.escape(url)}" target="_blank" rel="noopener">{html.escape(title)}<span class="ext-ico">↗</span></a>' if url else html.escape(title)
            track_today_html += f'<div class="home-item"><span class="st-badge {stage_cls}">{html.escape(stage)}</span>{promo}<div class="home-item-body"><div class="home-item-title">{t_html}</div><div class="home-item-sub">{html.escape(org)} · 키워드: {html.escape(str(r.get("매칭키워드", "")))}</div></div></div>'
    if not track_today_html:
        track_today_html = '<div class="muted" style="padding:12px 0;">매칭된 관심키워드 사업이 없습니다.</div>'

    day_counts = {}
    for df_tmp in (df_bid_tmp, df_pre_tmp):
        if not df_tmp.empty:
            date_col = "공고일시" if "공고일시" in df_tmp.columns else "규격공개일시"
            for v in df_tmp[date_col]:
                d = parse_date_safe(v)
                if d:
                    day_counts[d] = day_counts.get(d, 0) + 1
    max_dc = max(day_counts.values(), default=1)
    trend_html = ""
    for i in range(4, -1, -1):
        d = today_date - datetime.timedelta(days=i)
        cnt = day_counts.get(d, 0)
        pct = cnt / max_dc * 100
        wk = "월화수목금토일"[d.weekday()]
        trend_html += f'<div class="bar-row"><div class="bar-label"><span>{d.strftime("%m/%d")} ({wk})</span><span>{cnt}건</span></div><div class="bar-track"><div class="bar-fill blue" style="width:{pct:.1f}%"></div></div></div>'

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
      <div class="kpi-card"><div class="kpi-label">오늘 신규 (본·사전)</div><div class="kpi-val">{today_new_cnt}<span>건</span></div></div>
      <div class="kpi-card urgent"><div class="kpi-label">본규격 마감 임박 (3일↓)</div><div class="kpi-val">{urgent_cnt}<span>건</span></div></div>
      <div class="kpi-card blue"><div class="kpi-label">찜 견적중 / 확인중</div><div class="kpi-val">{quote_cnt}<span> / {check_cnt}건</span></div></div>
      <div class="kpi-card green"><div class="kpi-label">관심키워드 사업</div><div class="kpi-val">{len(df_track_tmp)}<span>건</span></div></div>
      <div class="kpi-card amber"><div class="kpi-label">KOICA 발주 (게시)</div><div class="kpi-val">{len(df_koica) if df_koica is not None else 0}<span> ({koica_posted_cnt})</span></div></div>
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
            <div class="widget-head"><h3>사업분야별 비중</h3></div>
            {cat_bar_html}
          </div>
          <div class="home-widget">
            <div class="widget-head"><h3>예산 규모 (본규격)</h3></div>
            {amt_bar_html}
          </div>
        </div>
        <div class="home-widget">
          <div class="widget-head"><h3>최근 5일 공고 추이</h3></div>
          {trend_html}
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
    HIDE_COLS = {"공고링크", "바로가기링크", "링크", "규격서링크1", "규격서링크2", "규격서링크3", "핵심키워드"}

    for idx, (tab_name, df) in enumerate(tabs_dict.items()):
        active = "active" if idx == 0 else ""
        cnt = len(df)
        tab_buttons.append(f'<button class="tab-btn {active}" onclick="openTab({idx})">{html.escape(tab_name)} <span class="cnt">{cnt}</span></button>')

        headers = [c for c in df.columns if c not in HIDE_COLS]
        if any(k in df.columns for k in ("규격서링크1", "규격서링크2", "규격서링크3")) and "규격서첨부" not in headers:
            headers.append("규격서첨부")

        th_html = "".join(f'<th class="sortable" onclick="sortTable(this, {ci})">{html.escape(c)}</th>' for ci, c in enumerate(headers))
        rows_html = []
        for _, row in df.iterrows():
            tds = []
            for c in headers:
                cls = "num" if any(k in c for k in MONEY_KEYS) else ("ctr" if (c in ("찜", "적합도", "진행상태", "현재단계", "전환여부", "규격서첨부") or "링크" in c or any(k in c for k in CENTER_KEYS)) else "")
                val_to_fmt = "" if c == "규격서첨부" else row[c]
                tds.append(f'<td class="{cls}">{fmt_cell(tab_name, row, c, val_to_fmt)}</td>')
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

    def build_excel_section(df, links, title_text, empty_html):
        if df is None or df.empty:
            return empty_html
        hdrs = list(df.columns)
        th_s = "".join(f'<th class="sortable" onclick="sortTable(this, {ci})">{html.escape(c)}</th>' for ci, c in enumerate(hdrs))
        rows_s = []
        for r_i, (_, row) in enumerate(df.iterrows()):
            row_lk = links[r_i] if links and r_i < len(links) else {}
            is_posted = "게시" in str(row.get("나라장터상태", ""))
            tr_cls = ' class="hl-row"' if is_posted else ""
            tds = []
            for c in hdrs:
                v = clean_val(row[c])
                cls = "num" if "입찰한도액" in c or "금액" in c else ("ctr" if any(k in c for k in CENTER_KEYS) or "링크" in c else "")
                if c in row_lk:
                    lbl = str(v) if v else "바로가기"
                    cell_html = f'<a class="dl-btn" href="{html.escape(row_lk[c])}" target="_blank" rel="noopener">{html.escape(lbl)}</a>'
                elif isinstance(v, (int, float)) and ("입찰한도액" in c or "금액" in c):
                    cell_html = f"{int(v):,}"
                elif isinstance(v, str) and v.startswith("http"):
                    cell_html = f'<a class="dl-btn" href="{html.escape(v)}" target="_blank" rel="noopener">바로가기</a>'
                else:
                    cell_html = html.escape(str(v))
                tds.append(f'<td class="{cls}">{cell_html}</td>')
            rows_s.append(f'<tr{tr_cls}>{"".join(tds)}</tr>')
        return f'''
        <div class="toolbar">
          <div style="font-weight:700;color:var(--primary);">{html.escape(title_text)} (총 {len(df)}건)</div>
        </div>
        <div class="panel-pad"><div class="table-wrap"><table><thead><tr>{th_s}</tr></thead><tbody>{"".join(rows_s)}</tbody></table></div></div>'''

    koica_section_html = build_excel_section(
        df_koica, koica_links, "KOICA 2027년 기자재·구축 발주계획",
        '<div class="info-card"><h2>코이카 발주계획</h2><p>아직 자동 생성된 <code>koica_plan.xlsx</code> 파일이 없습니다.</p></div>'
    )
    ext_section_html = build_excel_section(
        df_ext, ext_links, "유관기관(EDCF·NIA·NIPA·KIAT) 공고",
        '''<div class="info-card"><h2>유관기관 공고 통합</h2><p>저장소에 <code>ext_orgs.xlsx</code> 파일이 생성되면 이곳에 자동으로 표로 통합됩니다.</p></div>
        <div class="admin-grid">
          <div class="admin-card"><h3>한국수출입은행 (EDCF)</h3><p>대외경제협력기금 사업·입찰 정보 조회</p><a class="admin-btn primary" href="https://www.edcfkorea.go.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
          <div class="admin-card"><h3>NIA (한국지능정보사회진흥원)</h3><p>국내·해외 디지털 정부 및 ICT 사업 입찰</p><a class="admin-btn primary" href="https://www.nia.or.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
          <div class="admin-card"><h3>NIPA (정보통신산업진흥원)</h3><p>SW·AI·디지털 전환 및 글로벌 진출 사업</p><a class="admin-btn primary" href="https://www.nipa.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
          <div class="admin-card"><h3>KIAT (한국산업기술진흥원)</h3><p>산업기술 ODA 및 국제공동기술개발 사업</p><a class="admin-btn primary" href="https://www.kiat.or.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
        </div>'''
    )

    stats_html = build_awards_stats_html(df_aw_tmp)
    calendar_html = build_calendar_html(df_fav_tmp)
    org_hist_json = json.dumps(org_history_map, ensure_ascii=False)

    sheet_btn_top = f'<a class="sheet-btn" href="{html.escape(sheet_url)}" target="_blank" rel="noopener">시트 열기</a>' if sheet_url else ""
    sheet_admin_btn = f'<a class="admin-btn primary" href="{html.escape(sheet_url)}" target="_blank" rel="noopener">나라장터 구글 시트 열기</a>' if sheet_url else '<span class="muted">구글 시트 URL이 연결되지 않았습니다.</span>'
    g2b_run_url = f"{GITHUB_REPO_URL}/actions/workflows/run_scan.yml"
    koica_run_url = f"{GITHUB_REPO_URL}/actions/workflows/run_koica.yml"

    page = f'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
<title>입찰 모니터링 통합 대시보드</title>
<style>
  :root {{
    --bg: #f4f6f9; --card: #ffffff; --text: #1e293b; --muted: #64748b;
    --border: #d9d9d9; --border-light: #e2e8f0; --primary: #1F4E78;
    --primary-dark: #163858; --row-alt: #f8fafc; --row-hover: #eef6ff;
  }}
  body.dark {{
    --bg: #0f172a; --card: #1e293b; --text: #f1f5f9; --muted: #94a3b8;
    --border: #334155; --border-light: #334155; --primary: #3b82f6;
    --primary-dark: #0f172a; --row-alt: #162032; --row-hover: #253349;
  }}
  * {{ box-sizing: border-box; }}
  html, body {{ margin: 0; padding: 0; max-width: 100%; overflow-x: hidden; font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Malgun Gothic", sans-serif; background: var(--bg); color: var(--text); min-height: 100vh; -webkit-text-size-adjust: 100%; }}
  .backdrop {{ display: none; position: fixed; inset: 0; background: rgba(15, 23, 42, 0.5); z-index: 90; }}
  .backdrop.open {{ display: block; }}
  .sidebar {{ position: fixed; top: 0; left: 0; height: 100vh; width: 250px; background: #163858; color: #fff; display: flex; flex-direction: column; padding: 14px 0; transform: translateX(-100%); transition: transform 0.22s ease; z-index: 100; box-shadow: 4px 0 18px rgba(0,0,0,0.2); }}
  .sidebar.open {{ transform: translateX(0); }}
  .sidebar-head {{ display: flex; align-items: center; justify-content: space-between; padding: 4px 16px 14px; border-bottom: 1px solid rgba(255,255,255,0.15); margin-bottom: 10px; }}
  .sidebar .brand {{ font-size: 16px; font-weight: 800; }}
  .close-btn {{ border: none; background: transparent; color: #dbeafe; font-size: 22px; cursor: pointer; padding: 2px 8px; border-radius: 4px; }}
  .nav-btn {{ border: none; background: transparent; color: #dbeafe; text-align: left; padding: 13px 18px; font-size: 14px; font-weight: 600; cursor: pointer; border-left: 4px solid transparent; }}
  .nav-btn:hover {{ background: rgba(255,255,255,0.08); color: #fff; }}
  .nav-btn.active {{ background: rgba(255,255,255,0.14); color: #fff; border-left-color: #60a5fa; }}
  .nav-btn.admin-nav {{ margin-top: auto; color: #fde68a; border-top: 1px solid rgba(255,255,255,0.12); padding-top: 14px; }}
  .main {{ width: 100%; max-width: 100%; min-width: 0; overflow-x: hidden; display: flex; flex-direction: column; }}
  header {{ background: #1F4E78; color: #fff; padding: 10px 16px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; width: 100%; }}
  .header-left {{ display: flex; align-items: center; gap: 10px; }}
  .menu-toggle, .theme-btn {{ border: 1px solid rgba(255,255,255,0.35); background: rgba(255,255,255,0.12); color: #fff; font-size: 16px; line-height: 1; padding: 6px 10px; border-radius: 6px; cursor: pointer; }}
  header h1 {{ margin: 0; font-size: 17px; }}
  .header-right {{ display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  header .meta {{ font-size: 11px; opacity: 0.94; text-align: right; line-height: 1.25; }}
  .sheet-btn {{ display: inline-block; padding: 6px 11px; background: #fff; color: #1F4E78 !important; text-decoration: none; border-radius: 6px; font-size: 12px; font-weight: 700; white-space: nowrap; }}
  .view {{ display: none; width: 100%; max-width: 100%; overflow-x: hidden; }}
  .view.active {{ display: block; }}
  .home-search-bar {{ display: flex; gap: 8px; padding: 14px 18px 4px; }}
  .home-search-bar input {{ flex: 1; min-width: 0; padding: 10px 12px; border: 1px solid var(--border); border-radius: 8px; font-size: 14px; background: var(--card); color: var(--text); }}
  .home-search-bar button {{ padding: 0 18px; border: none; border-radius: 8px; background: #1F4E78; color: #fff; font-size: 13.5px; font-weight: 700; cursor: pointer; white-space: nowrap; }}
  .home-split {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; padding: 0 18px 18px; align-items: stretch; }}
  .home-col {{ display: flex; flex-direction: column; gap: 14px; min-width: 0; }}
  .home-sub-split {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; min-width: 0; }}
  .home-widget {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 15px; min-width: 0; }}
  .widget-fill {{ flex: 1; display: flex; flex-direction: column; }}
  .widget-head {{ display: flex; align-items: center; justify-content: space-between; margin-bottom: 10px; padding-bottom: 8px; border-bottom: 1px solid var(--border-light); }}
  .widget-head h3 {{ margin: 0; font-size: 14.5px; color: var(--primary); }}
  .link-btn {{ border: none; background: transparent; color: #3b82f6; font-size: 12px; font-weight: 600; cursor: pointer; padding: 2px 4px; }}
  .home-item {{ display: flex; align-items: flex-start; gap: 8px; padding: 8px 0; border-bottom: 1px solid var(--border-light); }}
  .home-item:last-child {{ border-bottom: none; }}
  .home-item-body {{ min-width: 0; flex: 1; }}
  .home-item-title {{ font-size: 13px; font-weight: 600; color: var(--text); line-height: 1.35; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .home-item-sub {{ font-size: 11.5px; color: var(--muted); margin-top: 2px; }}
  .bar-row {{ margin-bottom: 9px; }}
  .bar-label {{ display: flex; justify-content: space-between; font-size: 12px; color: var(--text); margin-bottom: 4px; }}
  .bar-track {{ height: 8px; background: var(--border-light); border-radius: 999px; overflow: hidden; }}
  .bar-fill {{ height: 100%; background: #1F4E78; border-radius: 999px; }}
  .bar-fill.blue {{ background: #2563eb; }}
  .status-pill-row {{ display: flex; justify-content: space-between; align-items: center; padding: 7px 0; border-bottom: 1px solid var(--border-light); font-size: 13px; font-weight: 600; }}
  #weeklySummaryBox {{ width: 100%; flex: 1; min-height: 180px; padding: 10px; border: 1px solid var(--border); border-radius: 6px; font-size: 12px; line-height: 1.5; font-family: inherit; resize: vertical; background: var(--row-alt); color: var(--text); }}
  .toolbar {{ background: var(--card); padding: 10px 18px; border-bottom: 1px solid var(--border); display: flex; flex-wrap: wrap; gap: 8px; align-items: center; width: 100%; max-width: 100%; }}
  .tabs-scroll {{ display: flex; flex-wrap: wrap; gap: 6px; align-items: center; max-width: 100%; }}
  .tab-btn {{ border: 1px solid var(--border); background: var(--row-alt); color: var(--text); padding: 7px 11px; border-radius: 6px; font-size: 12.5px; cursor: pointer; font-weight: 600; white-space: nowrap; flex-shrink: 0; }}
  .tab-btn.active {{ background: #1F4E78; color: #fff; border-color: #1F4E78; }}
  .filters {{ margin-left: auto; display: flex; gap: 8px; flex-wrap: wrap; }}
  input[type="search"], select {{ padding: 7px 10px; border: 1px solid var(--border); border-radius: 6px; font-size: 13px; background: var(--card); color: var(--text); }}
  input[type="search"] {{ width: 200px; }}
  .panel {{ display: none; padding: 12px 18px; width: 100%; max-width: 100%; }}
  .panel.active {{ display: block; }}
  .panel-pad {{ padding: 12px 18px; width: 100%; max-width: 100%; }}
  .table-wrap {{ width: 100%; max-width: 100%; background: var(--card); border: 1px solid var(--border); border-radius: 8px; overflow-x: auto; overflow-y: auto; max-height: calc(100vh - 150px); -webkit-overflow-scrolling: touch; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  thead th {{ position: sticky; top: 0; background: #1F4E78; color: #fff; padding: 9px 10px; border: 1px solid #2b5f8f; white-space: nowrap; z-index: 1; }}
  thead th.sortable {{ cursor: pointer; user-select: none; }}
  tbody td {{ padding: 7px 10px; border: 1px solid var(--border-light); vertical-align: middle; color: var(--text); }}
  tbody tr:nth-child(even) {{ background: var(--row-alt); }}
  tbody tr.hl-row {{ background: #FFF2CC !important; color: #1e293b !important; }}
  tbody tr:hover {{ background: var(--row-hover); }}
  .ctr {{ text-align: center; white-space: nowrap; }}
  .num {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
  .bid-link {{ color: inherit; text-decoration: none; cursor: pointer; }}
  .bid-link:hover {{ color: #3b82f6; text-decoration: underline; }}
  .is-read {{ opacity: 0.45 !important; }}
  .kw-sub {{ font-size: 11px; color: var(--muted); margin-top: 2px; }}
  .ext-ico {{ margin-left: 4px; font-size: 11px; color: var(--muted); font-weight: 700; }}
  .copy-btn, .org-btn {{ margin-left: 5px; padding: 1px 6px; font-size: 10.5px; border: 1px solid var(--border); background: var(--row-alt); color: var(--muted); border-radius: 4px; cursor: pointer; vertical-align: middle; }}
  .copy-btn.big {{ padding: 4px 10px; font-size: 11.5px; background: #1F4E78; color: #fff; border-color: #1F4E78; }}
  .new-badge {{ display: inline-block; margin-right: 4px; padding: 1px 5px; font-size: 10px; font-weight: 800; color: #fff; background: #dc2626; border-radius: 4px; vertical-align: middle; }}
  .amend-badge {{ display: inline-block; margin-left: 4px; padding: 1px 5px; font-size: 10px; font-weight: 700; color: #9a3412; background: #ffedd5; border-radius: 4px; }}
  .fit-badge {{ display: inline-block; padding: 2px 7px; border-radius: 4px; font-size: 11px; font-weight: 700; }}
  .fit-hi {{ background: #dcfce7; color: #166534; }}
  .fit-mid {{ background: #fef9c3; color: #854d0e; }}
  .fit-lo {{ background: #f1f5f9; color: #475569; }}
  .dday {{ display: inline-block; margin-left: 4px; padding: 1px 6px; border-radius: 4px; font-size: 10.5px; font-weight: 700; }}
  .d-urgent {{ background: #fee2e2; color: #b91c1c; }}
  .d-soon {{ background: #ffedd5; color: #c2410c; }}
  .d-normal {{ background: #f1f5f9; color: #475569; }}
  .d-end {{ background: #e2e8f0; color: #64748b; }}
  .st-badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11.5px; font-weight: 700; white-space: nowrap; }}
  .st-quote {{ background: #dbeafe; color: #1d4ed8; }}
  .st-check {{ background: #fef3c7; color: #b45309; }}
  .st-lock {{ background: #fee2e2; color: #b91c1c; }}
  .st-bid {{ background: #dcfce7; color: #15803d; }}
  .st-hold {{ background: #f1f5f9; color: #475569; }}
  .st-drop {{ background: #e2e8f0; color: #64748b; }}
  .dl-btn {{ display: inline-block; padding: 3px 8px; background: #0563C1; color: #fff !important; text-decoration: none; border-radius: 4px; font-size: 11px; font-weight: 600; white-space: nowrap; }}
  .empty {{ text-align: center; padding: 36px; color: var(--muted); }}
  .info-card {{ margin: 16px 18px; padding: 20px; background: var(--card); border: 1px solid var(--border); border-radius: 10px; line-height: 1.65; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 10px; padding: 12px 18px; }}
  .kpi-card {{ background: var(--card); border: 1px solid var(--border); border-left: 5px solid #1F4E78; border-radius: 10px; padding: 14px; }}
  .kpi-card.urgent {{ border-left-color: #dc2626; }}
  .kpi-card.blue {{ border-left-color: #2563eb; }}
  .kpi-card.green {{ border-left-color: #16a34a; }}
  .kpi-card.amber {{ border-left-color: #d97706; }}
  .kpi-label {{ font-size: 11.5px; color: var(--muted); font-weight: 600; margin-bottom: 4px; }}
  .kpi-val {{ font-size: 22px; font-weight: 800; color: var(--text); }}
  .kpi-val span {{ font-size: 12.5px; font-weight: 600; color: var(--muted); }}
  .stat-grid, .admin-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 14px; padding: 16px 18px; }}
  .stat-panel, .admin-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 16px; }}
  .admin-card {{ display: flex; flex-direction: column; gap: 10px; }}
  .admin-card h3, .stat-panel h3 {{ margin: 0 0 8px; font-size: 15px; color: var(--primary); }}
  .admin-card p {{ margin: 0; font-size: 13px; color: var(--muted); flex: 1; }}
  .admin-btn {{ display: inline-block; text-align: center; padding: 10px 14px; border-radius: 7px; font-size: 13.5px; font-weight: 700; text-decoration: none; }}
  .admin-btn.primary {{ background: #1F4E78; color: #fff !important; }}
  .admin-btn.green {{ background: #15803d; color: #fff !important; }}
  .admin-btn.amber {{ background: #b45309; color: #fff !important; }}
  .cal-table td {{ width: 14.28%; height: 92px; vertical-align: top; padding: 6px; }}
  .cal-day {{ font-weight: 700; font-size: 12px; margin-bottom: 4px; }}
  .cal-today {{ background: rgba(59,130,246,0.12) !important; }}
  .cal-ev {{ font-size: 10.5px; background: #dbeafe; color: #1e3a8a; border-radius: 3px; padding: 2px 4px; margin-bottom: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .modal-bg {{ display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.5); z-index: 200; align-items: center; justify-content: center; padding: 16px; }}
  .modal-bg.open {{ display: flex; }}
  .modal-box {{ background: var(--card); color: var(--text); border-radius: 10px; max-width: 420px; width: 100%; padding: 20px; box-shadow: 0 10px 30px rgba(0,0,0,0.25); }}
  .modal-box h3 {{ margin: 0 0 10px; color: var(--primary); font-size: 16px; }}
  .modal-close {{ float: right; border: none; background: transparent; font-size: 20px; cursor: pointer; color: var(--muted); }}
  .muted {{ color: var(--muted); font-size: 12.5px; }}

  @media (max-width: 900px) {{
    .home-split, .home-sub-split {{ grid-template-columns: 1fr; }}
  }}
  @media (max-width: 768px) {{
    header {{ padding: 8px 12px; gap: 6px; }}
    header h1 {{ font-size: 15.5px; }}
    .header-right {{ width: 100%; justify-content: space-between; }}
    header .meta {{ font-size: 10.5px; text-align: left; }}
    .home-search-bar {{ padding: 10px 10px 0; }}
    .kpi-grid {{ padding: 10px; grid-template-columns: 1fr 1fr; gap: 8px; }}
    .kpi-card {{ padding: 11px; }}
    .kpi-val {{ font-size: 18px; }}
    .home-split {{ padding: 0 10px 12px; gap: 10px; }}
    .toolbar {{ padding: 8px 10px; gap: 8px; flex-direction: column; align-items: stretch; }}
    .tabs-scroll {{ display: flex; flex-wrap: nowrap; overflow-x: auto; width: 100%; max-width: 100%; padding-bottom: 4px; -webkit-overflow-scrolling: touch; scrollbar-width: none; }}
    .tabs-scroll::-webkit-scrollbar {{ display: none; }}
    .tab-btn {{ padding: 7px 10px; font-size: 12px; }}
    .filters {{ margin-left: 0; width: 100%; }}
    select {{ flex: 1; min-width: 0; font-size: 12px; padding: 7px 6px; }}
    input[type="search"] {{ width: 100%; font-size: 13px; padding: 8px 10px; }}
    .panel, .panel-pad {{ padding: 8px 10px; }}
    .table-wrap {{ width: 100%; max-width: 100%; max-height: calc(100vh - 210px); }}
    table {{ font-size: 11.5px; }}
    thead th, tbody td {{ padding: 6px 8px; }}
    .cal-table td {{ height: 64px; padding: 3px; }}
    .cal-ev {{ font-size: 9.5px; }}
  }}
</style>
</head>
<body>
<div id="backdrop" class="backdrop" onclick="toggleMenu(false)"></div>
<nav id="sidebar" class="sidebar">
  <div class="sidebar-head">
    <div class="brand">입찰 통합 대시보드</div>
    <button class="close-btn" onclick="toggleMenu(false)">×</button>
  </div>
  <button class="nav-btn active" data-view="home" onclick="openView('home', this)">홈</button>
  <button class="nav-btn" data-view="g2b" onclick="openView('g2b', this)">나라장터 공고 모니터링</button>
  <button class="nav-btn" data-view="calendar" onclick="openView('calendar', this)">일정 캘린더 (찜한공고)</button>
  <button class="nav-btn" data-view="koica" onclick="openView('koica', this)">코이카 발주계획</button>
  <button class="nav-btn" data-view="ext" onclick="openView('ext', this)">유관기관 공고</button>
  <button class="nav-btn" data-view="stats" onclick="openView('stats', this)">낙찰 통계</button>
  <button class="nav-btn admin-nav" data-view="admin" onclick="openView('admin', this)">관리자 메뉴</button>
</nav>
<div class="main">
  <header>
    <div class="header-left">
      <button class="menu-toggle" onclick="toggleMenu()">☰</button>
      <h1 id="pageTitle">홈</h1>
    </div>
    <div class="header-right">
      <button class="theme-btn" id="themeToggle" onclick="toggleTheme()" title="다크모드 전환">🌙</button>
      {sheet_btn_top}
      <div class="meta">마지막 갱신: {html.escape(updated_at)} (KST)<br>평일 08:00~22:30 (30분마다 갱신)</div>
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
  <section id="view-calendar" class="view">{calendar_html}</section>
  <section id="view-koica" class="view">{koica_section_html}</section>
  <section id="view-ext" class="view">{ext_section_html}</section>
  <section id="view-stats" class="view">{stats_html}</section>
  <section id="view-admin" class="view">
    <div class="info-card"><h2 style="margin-top:0;">관리자 메뉴</h2><p style="margin-bottom:0;">본인 구글 / GitHub 계정 로그인 상태에서만 수정·실행 가능합니다.</p></div>
    <div class="admin-grid">
      <div class="admin-card"><h3>1. 나라장터 관리자</h3><p>시트에서 찜 체크박스와 진행상태를 수정합니다.</p>{sheet_admin_btn}</div>
      <div class="admin-card"><h3>2. 나라장터 강제 갱신</h3><p>즉시 수동 실행합니다.</p><a class="admin-btn amber" href="{html.escape(g2b_run_url)}" target="_blank" rel="noopener">나라장터 강제 갱신</a></div>
      <div class="admin-card"><h3>3. 코이카 강제 갱신</h3><p>즉시 수동 실행합니다.</p><a class="admin-btn green" href="{html.escape(koica_run_url)}" target="_blank" rel="noopener">코이카 강제 갱신</a></div>
    </div>
  </section>
</div>

<div id="orgModal" class="modal-bg" onclick="if(event.target===this) closeOrgModal()">
  <div class="modal-box">
    <button class="modal-close" onclick="closeOrgModal()">×</button>
    <h3 id="orgModalTitle">기관 낙찰 이력</h3>
    <div id="orgModalBody" style="font-size:13.5px;line-height:1.6;"></div>
  </div>
</div>

<script>
  const ORG_HISTORY = {org_hist_json};
  const titles = {{ home: '홈', g2b: '나라장터 공고 모니터링', calendar: '일정 캘린더', koica: '코이카 발주계획', ext: '유관기관 공고', stats: '낙찰 통계', admin: '관리자 메뉴' }};
  let currentTabIdx = 0;

  function toggleTheme() {{
    const isDark = document.body.classList.toggle('dark');
    localStorage.setItem('g2b_theme', isDark ? 'dark' : 'light');
    document.getElementById('themeToggle').textContent = isDark ? '☀️' : '🌙';
  }}
  if (localStorage.getItem('g2b_theme') === 'dark') {{
    document.body.classList.add('dark');
    document.getElementById('themeToggle').textContent = '☀️';
  }}

  function getReadSet() {{
    try {{ return new Set(JSON.parse(localStorage.getItem('g2b_read_ids') || '[]')); }} catch {{ return new Set(); }}
  }}
  function markRead(el) {{
    const id = el.getAttribute('data-rid');
    if (!id) return;
    const s = getReadSet();
    s.add(id);
    localStorage.setItem('g2b_read_ids', JSON.stringify(Array.from(s).slice(-500)));
    el.classList.add('is-read');
  }}
  function applyReadMarks() {{
    const s = getReadSet();
    document.querySelectorAll('.read-target').forEach(el => {{
      if (s.has(el.getAttribute('data-rid'))) el.classList.add('is-read');
    }});
  }}

  function showOrgHist(btn) {{
    const org = btn.getAttribute('data-org');
    const info = ORG_HISTORY[org];
    document.getElementById('orgModalTitle').textContent = org + ' 낙찰 이력';
    if (!info) {{
      document.getElementById('orgModalBody').innerHTML = '최근 5일 낙찰 이력이 없습니다.';
    }} else {{
      const cos = info.top_cos.length ? info.top_cos.map(c => '<li>' + c + '</li>').join('') : '<li>정보 없음</li>';
      document.getElementById('orgModalBody').innerHTML =
        `<p>최근 낙찰 건수: <strong>${{info.count}}건</strong><br>평균 투찰률: <strong>${{info.avg_rate ? info.avg_rate + '%' : '-'}}</strong></p><p style="margin-bottom:4px;"><strong>주요 낙찰업체</strong></p><ul style="margin:0;padding-left:18px;">${{cos}}</ul>`;
    }}
    document.getElementById('orgModal').classList.add('open');
  }}
  function closeOrgModal() {{ document.getElementById('orgModal').classList.remove('open'); }}

  function toggleMenu(forceState) {{
    const sb = document.getElementById('sidebar');
    const bd = document.getElementById('backdrop');
    const willOpen = (typeof forceState === 'boolean') ? forceState : !sb.classList.contains('open');
    sb.classList.toggle('open', willOpen);
    bd.classList.toggle('open', willOpen);
  }}
  function renderView(name, tabIdx) {{
    if (!titles[name]) name = 'home';
    document.querySelectorAll('.nav-btn').forEach(b => b.classList.toggle('active', b.getAttribute('data-view') === name));
    document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
    document.getElementById('view-' + name).classList.add('active');
    document.getElementById('pageTitle').textContent = titles[name] || '';
    if (name === 'g2b' && typeof tabIdx === 'number') renderTab(tabIdx);
    toggleMenu(false);
    window.scrollTo(0, 0);
  }}
  function pushViewState(name, tabIdx) {{
    const hash = (name === 'g2b' && typeof tabIdx === 'number') ? `#g2b-${{tabIdx}}` : `#${{name}}`;
    if (location.hash !== hash) history.pushState({{ view: name, tab: (typeof tabIdx === 'number' ? tabIdx : null) }}, '', hash);
  }}
  function openView(name) {{ const t = (name === 'g2b') ? currentTabIdx : null; pushViewState(name, t); renderView(name, t); }}
  function openViewByName(name, tabIdx) {{ const t = (typeof tabIdx === 'number') ? tabIdx : (name === 'g2b' ? currentTabIdx : null); pushViewState(name, t); renderView(name, t); }}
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
  function openTab(idx) {{ pushViewState('g2b', idx); renderTab(idx); }}
  function parseHash(hashStr) {{
    const h = (hashStr || '').replace(/^#/, '');
    if (!h) return {{ view: 'home', tab: null }};
    if (h.startsWith('g2b-')) {{ const n = parseInt(h.slice(4), 10); return {{ view: 'g2b', tab: isNaN(n) ? 0 : n }}; }}
    return {{ view: titles[h] ? h : 'home', tab: null }};
  }}
  window.addEventListener('popstate', e => {{ const st = e.state || parseHash(location.hash); renderView(st.view || 'home', st.tab); }});
  window.addEventListener('DOMContentLoaded', () => {{
    const initial = parseHash(location.hash);
    history.replaceState(initial, '', location.hash || '#home');
    renderView(initial.view, initial.tab);
    applyReadMarks();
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
  function copyText(btn) {{
    const txt = btn.getAttribute('data-copy') || '';
    if (!txt) return;
    navigator.clipboard.writeText(txt).then(() => {{ const orig = btn.textContent; btn.textContent = '복사됨'; setTimeout(() => {{ btn.textContent = orig; }}, 1200); }});
  }}
  function copyWeekly() {{
    const box = document.getElementById('weeklySummaryBox');
    if (box) navigator.clipboard.writeText(box.value).then(() => alert('주간 활동 현황이 복사되었습니다.'));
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
print("0. 구글 시트 연결 및 찜/진행상태 동기화 중...")
sh = connect_gsheet()
prev_tracking_map = load_prev_tracking_stages(sh)
df_favorites, fav_keys, fav_title_keys = load_and_sync_favorites_gsheet(sh)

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

print("2. 타겟 사업 분류 및 AI 적합도 분석 중...")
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
            "적합도": info.get("적합도", "중"),
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": p.get("업무구분", ""),
            "발주계획번호": plan_no,
            "사업명": title,
            "핵심키워드": info.get("핵심키워드", ""),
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
            "적합도": info.get("적합도", "중"),
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": p.get("업무구분", ""),
            "사전규격등록번호": reg_no,
            "품명/사업명": title,
            "핵심키워드": info.get("핵심키워드", ""),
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
            "적합도": info.get("적합도", "중"),
            "사업분야": info.get("사업분야", ""),
            "세부분류": info.get("세부분류", ""),
            "업무구분": b.get("업무구분", ""),
            "공고번호": bid_no,
            "공고명": title,
            "핵심키워드": info.get("핵심키워드", ""),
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
if WATCH_KEYWORDS:
    for p in raw_plans:
        title = str(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""))
        org = str(p.get("orderInsttNm", "") or p.get("dminsttNm", ""))
        if any(ex.upper() in f"{title} {org}".upper() for ex in EXCLUDE_KEYWORDS if ex):
            continue
        matched_kw = [kw for kw in WATCH_KEYWORDS if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(p.get("sumOrderAmt", "") or p.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "발주계획",
                "전환여부": "",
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
        if any(ex.upper() in f"{title} {org}".upper() for ex in EXCLUDE_KEYWORDS if ex):
            continue
        matched_kw = [kw for kw in WATCH_KEYWORDS if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(p.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "사전규격",
                "전환여부": "",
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
        if any(ex.upper() in f"{title} {org}".upper() for ex in EXCLUDE_KEYWORDS if ex):
            continue
        matched_kw = [kw for kw in WATCH_KEYWORDS if kw.upper() in f"{title} {org}".upper()]
        if matched_kw:
            raw_amt = str(b.get("presmptPrce", "") or b.get("asignBdgtAmt", "")).replace(",", "").strip()
            tracking_results.append({
                "매칭키워드": ", ".join(matched_kw),
                "현재단계": "본규격",
                "전환여부": "",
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
for item in tracking_results:
    tk = norm_title_key(item.get("사업명", ""))
    prev_st = prev_tracking_map.get(tk, "")
    cur_st = item.get("현재단계", "")
    if prev_st and stage_rank(cur_st) > stage_rank(prev_st):
        item["전환여부"] = f"{cur_st} 전환"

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

print("3. 구글 시트(1~6번 탭) 업데이트 및 시트 정리/정렬 중...")

TRACK_COLS = ["매칭키워드", "현재단계", "전환여부", "업무구분", "공고/등록번호", "사업명", "발주/수요기관", "예산/추정가격", "등록일시", "마감일시", "바로가기링크"]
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

# 불필요 시트(관심키워드, 4. 관심사업, 제외키워드) 삭제 및 1~6번 순서 정렬
cleanup_and_reorder_sheets(sh)

df_koica, koica_links = load_excel_with_links(KOICA_EXCEL_PATH)
df_ext, ext_links = load_excel_with_links(EXT_ORGS_EXCEL_PATH)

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
    df_ext,
    ext_links,
)

print(f"\n전체 완료! 총 소요시간: {time.time() - t_start_all:.1f}초")
