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
AWARD_KEEP_DAYS = 365  # 6. 낙찰결과 누적 보관 기간(일) - 1년
# ==========================================

t_start_all = time.time()

KST = datetime.timezone(datetime.timedelta(hours=9))
today = datetime.datetime.now(KST)
today_date = today.date()

KR_HOLIDAYS = {
    "2026-12-25",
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
is_holiday_or_weekend = (today.weekday() >= 5 or today_str in KR_HOLIDAYS)

# 주말·공휴일은 09시 / 17시 시간대만 실행 (수동 실행은 항상 허용)
if not is_manual_run and is_holiday_or_weekend and today.hour not in (9, 17):
    print(f"주말/공휴일({today_str} {today.hour:02d}:{today.minute:02d}) 비운영 시간대이므로 건너뜁니다.")
    raise SystemExit(0)

genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel("gemini-2.5-flash")

award_cutoff_date = (today - datetime.timedelta(days=AWARD_KEEP_DAYS)).date()
start_dt = (today - datetime.timedelta(days=5)).strftime("%Y%m%d0000")
end_dt = today.strftime("%Y%m%d2359")
start_ym = (today - datetime.timedelta(days=5)).strftime("%Y%m")
end_ym = (today + datetime.timedelta(days=180)).strftime("%Y%m")

HTTP_SESSION = requests.Session()
adapter = requests.adapters.HTTPAdapter(pool_connections=8, pool_maxsize=8)
HTTP_SESSION.mount("https://", adapter)

STATUS_OPTIONS = ["확인중", "견적중", "영업보호 걸림", "투찰예정", "보류", "포기"]
FINAL_SHEET_ORDER = [
    "1. 발주계획",
    "2. 사전규격",
    "3. 본규격",
    "4. 관심키워드 사업",
    "5. 찜한공고",
    "6. 낙찰결과",
    "관심키워드",
    "제외키워드",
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


def load_existing_sheet_df(sh, sheet_name):
    try:
        ws = sh.worksheet(sheet_name)
        rows = ws.get_all_records()
        return pd.DataFrame(rows) if rows else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


def cleanup_and_reorder_sheets(sh):
    remove_targets = {"4. 관심사업"}
    existing = {ws.title: ws for ws in sh.worksheets()}
    for t in remove_targets:
        if t in existing and len(existing) > 1:
            try:
                sh.del_worksheet(existing[t])
                del existing[t]
                print(f"   -> 중복/불필요 시트 삭제: {t}")
            except Exception as e:
                print(f"   -> 시트 삭제 안내({t}): {e}")

    ordered_ws = [existing[n] for n in FINAL_SHEET_ORDER if n in existing]
    for name, ws in existing.items():
        if ws not in ordered_ws:
            ordered_ws.append(ws)
    if ordered_ws:
        try:
            sh.reorder_worksheets(ordered_ws)
            print("   -> 시트 번호 순서 정렬 완료")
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


def parse_datetime_safe(val):
    s = str(val or "").strip()
    if not s:
        return None
    digits = re.sub(r"[^0-9]", "", s)
    try:
        if len(digits) >= 14:
            return datetime.datetime.strptime(digits[:14], "%Y%m%d%H%M%S").replace(tzinfo=KST)
        if len(digits) >= 12:
            return datetime.datetime.strptime(digits[:12], "%Y%m%d%H%M").replace(tzinfo=KST)
        if len(digits) >= 8:
            return datetime.datetime.strptime(digits[:8], "%Y%m%d").replace(tzinfo=KST)
    except ValueError:
        return None
    return None


def is_in_new_slot(dt_val, now_kst):
    dt = parse_datetime_safe(dt_val)
    if dt is None:
        return False
    cur_hm = now_kst.hour * 60 + now_kst.minute
    d_today = now_kst.date()
    d_yest = d_today - datetime.timedelta(days=1)

    t_2301_yest = datetime.datetime(d_yest.year, d_yest.month, d_yest.day, 23, 1, tzinfo=KST)
    t_0800 = datetime.datetime(d_today.year, d_today.month, d_today.day, 8, 0, tzinfo=KST)
    t_1200 = datetime.datetime(d_today.year, d_today.month, d_today.day, 12, 0, 59, tzinfo=KST)
    t_1201 = datetime.datetime(d_today.year, d_today.month, d_today.day, 12, 1, tzinfo=KST)
    t_1800 = datetime.datetime(d_today.year, d_today.month, d_today.day, 18, 0, 59, tzinfo=KST)
    t_1801 = datetime.datetime(d_today.year, d_today.month, d_today.day, 18, 1, tzinfo=KST)
    t_2300 = datetime.datetime(d_today.year, d_today.month, d_today.day, 23, 0, 59, tzinfo=KST)
    t_2301 = datetime.datetime(d_today.year, d_today.month, d_today.day, 23, 1, tzinfo=KST)

    if cur_hm >= 23 * 60 + 1:
        return dt >= t_2301
    if cur_hm < 8 * 60 or cur_hm <= 9 * 60:
        return dt >= t_2301_yest
    if cur_hm <= 12 * 60:
        return t_0800 <= dt <= t_1200
    if cur_hm <= 18 * 60:
        return t_1201 <= dt <= t_1800
    return t_1801 <= dt <= t_2300


def parse_num_safe(val):
    s = re.sub(r"[^0-9.]", "", str(val or ""))
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def format_amt_kr(val):
    n = parse_num_safe(val)
    if n <= 0:
        return "알수없음"
    if n >= 100_000_000:
        return f"{n/100_000_000:.2f}억"
    if n >= 10_000:
        return f"{int(round(n/10_000)):,}만"
    return f"{int(n):,}원"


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
CENTER_KEYS = ("사업분야", "세부분류", "구분", "번호", "담당자", "일자", "일시", "마감", "발주시기", "단계", "키워드", "투찰률", "업체수", "매칭출처", "원본시트", "수원국", "입찰구분", "계약방법", "발주예정시기", "나라장터상태", "진행상태", "전환여부", "예산변화")
MONEY_KEYS = ("예산", "추정가격", "기초/추정금액", "낙찰금액", "입찰한도액")


def hex_to_rgb(hex_str):
    h = hex_str.lstrip("#")
    return {
        "red": int(h[0:2], 16) / 255.0,
        "green": int(h[2:4], 16) / 255.0,
        "blue": int(h[4:6], 16) / 255.0,
    }


RGB_HEADER = hex_to_rgb("1C1C1E")
RGB_WHITE = hex_to_rgb("FFFFFF")
RGB_HIGHLIGHT = hex_to_rgb("FEF3C7")
RGB_FAV = hex_to_rgb("FDE68A")
RGB_FAV_TEXT = hex_to_rgb("B45309")
RGB_LINK = hex_to_rgb("007AFF")
RGB_BORDER = hex_to_rgb("E5E5EA")


def get_col_width_px(col_name):
    if col_name == "찜":
        return 56
    if col_name in ("전환여부", "예산변화"):
        return 115
    if col_name == "진행상태":
        return 125
    if col_name in ("사업분야", "세부분류", "소싱처"):
        return 145
    if col_name == "내부메모":
        return 240
    if any(k in col_name for k in ("품명", "사업명", "공고명", "발주명")):
        return 380
    if "비고" in col_name or "핵심키워드" in col_name:
        return 240
    if "추적키워드" in col_name or "제외키워드" in col_name:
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
            elif any(k in col_name for k in MONEY_KEYS) and "변화" not in col_name:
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
            amt = parse_num_safe(r.get("예산/추정가격", 0))
            if tk and st:
                prev_map[tk] = {"stage": st, "amt": amt}
    except Exception:
        pass
    return prev_map


def load_and_style_watch_keywords(sh):
    rows_data = []
    default_rows = [
        {"추적키워드": "한국국제협력단", "비고": "ODA 사업 추적"},
        {"추적키워드": "수출입은행", "비고": "EDCF 사업 추적"},
        {"추적키워드": "전산업무환경", "비고": "관심 사업명 예시"},
    ]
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
    write_and_style_sheet(sh, "관심키워드", pd.DataFrame(rows_data, columns=["추적키워드", "비고"]), min_rows=25)
    return [r["추적키워드"] for r in rows_data if r["추적키워드"]]


def load_and_style_exclude_keywords(sh):
    rows_data = []
    default_rows = [
        {"제외키워드": "유지보수", "사유": "기본 제외"},
        {"제외키워드": "감리", "사유": "기본 제외"},
        {"제외키워드": "청소", "사유": "노이즈 제거"},
        {"제외키워드": "방역", "사유": "노이즈 제거"},
        {"제외키워드": "급식", "사유": "노이즈 제거"},
        {"제외키워드": "인쇄", "사유": "노이즈 제거"},
    ]
    try:
        ws_ex = sh.worksheet("제외키워드")
        all_vals = ws_ex.get_all_values()
        if len(all_vals) > 1:
            for r in all_vals[1:]:
                kw = str(r[0]).strip() if len(r) > 0 else ""
                note = str(r[1]).strip() if len(r) > 1 else ""
                if kw:
                    rows_data.append({"제외키워드": kw, "사유": note})
    except gspread.WorksheetNotFound:
        rows_data = default_rows
    except Exception:
        pass
    if not rows_data:
        rows_data = default_rows
    write_and_style_sheet(sh, "제외키워드", pd.DataFrame(rows_data, columns=["제외키워드", "사유"]), min_rows=25)
    return [r["제외키워드"] for r in rows_data if r["제외키워드"]]


# 찜한공고에 필요한 원본 정보와 링크를 읽습니다.
def read_favorite_rows(sh, ws):
    rows = ws.get_all_records()
    if not rows:
        return rows
    headers = list(rows[0].keys())
    link_cols = [i for i, h in enumerate(headers, start=1) if "링크" in h]
    if not link_cols:
        return rows
    # 기존 시트는 링크 주소 대신 "규격서 다운로드" 등의 글자를 저장합니다.
    # 실제 링크가 필요한 경우에만 구글 시트의 링크 정보를 읽습니다.
    needs_metadata = any(
        str(row.get(headers[i - 1], "") or "").strip()
        and not str(row.get(headers[i - 1], "") or "").strip().startswith(("https://", "http://"))
        for row in rows for i in link_cols
    )
    if not needs_metadata:
        return rows
    title = ws.title.replace("'", "''")
    ranges = [f"'{title}'!{gspread.utils.rowcol_to_a1(2, i)}:{gspread.utils.rowcol_to_a1(len(rows) + 1, i)}" for i in link_cols]
    metadata = sh.fetch_sheet_metadata(params={
        "ranges": ranges,
        "includeGridData": "true",
        "fields": "sheets(data(startRow,startColumn,rowData(values(hyperlink,userEnteredFormat(textFormat(link)),textFormatRuns(format(link))))))"
    })
    for sheet in metadata.get("sheets", []):
        for grid in sheet.get("data", []):
            for ri, row_data in enumerate(grid.get("rowData", [])):
                idx = grid.get("startRow", 0) + ri - 1
                for ci, cell in enumerate(row_data.get("values", [])):
                    col = grid.get("startColumn", 0) + ci
                    url = cell.get("hyperlink") or cell.get("userEnteredFormat", {}).get("textFormat", {}).get("link", {}).get("uri", "")
                    if not url:
                        url = next((run.get("format", {}).get("link", {}).get("uri", "") for run in cell.get("textFormatRuns", []) if run.get("format", {}).get("link", {}).get("uri")), "")
                    if str(url).startswith(("https://", "http://")) and 0 <= idx < len(rows) and 0 <= col < len(headers):
                        rows[idx][headers[col]] = url
    return rows


def favorite_source_data(rd, sname):
    def pick(*keys):
        for k in keys:
            v = rd.get(k, "")
            if v is not None and not pd.isna(v) and str(v).strip():
                return v
        return ""

    def url(*keys):
        v = str(pick(*keys)).strip()
        return v if v.startswith(("https://", "http://")) else ""

    return {
        "원본시트": sname,
        "사업분야": pick("사업분야"),
        "세부분류": pick("세부분류"),
        "업무구분": pick("업무구분"),
        "공고/등록번호": str(pick("공고번호", "사전규격등록번호", "발주계획번호", "공고/등록번호")).strip(),
        "사업명": str(pick("공고명", "품명/사업명", "사업명")).strip(),
        "핵심키워드": pick("핵심키워드"),
        "발주/수요기관": str(pick("발주/수요기관", "발주기관", "수요기관")).strip(),
        "담당자": pick("담당자") if sname == "1. 발주계획" else "",
        "예산/추정가격": pick("추정가격", "배정예산액", "예산금액", "예산/추정가격"),
        "등록일시": str(pick("공고일시", "규격공개일시", "진행일자", "등록일시")).strip(),
        "마감/발주시기": str(pick("마감일시", "의견등록마감일", "발주시기", "마감/발주시기")).strip(),
        "규격서링크1": url("규격서링크1"),
        "규격서링크2": url("규격서링크2"),
        "규격서링크3": url("규격서링크3"),
        "링크": url("공고링크", "링크"),
        "고유키": extract_key_from_row(rd),
    }


def merge_favorite_source(record, source):
    # 원본 데이터가 일시적으로 누락되어도 이전에 확보한 값을 지우지 않습니다.
    for k, v in source.items():
        if k == "담당자":
            record[k] = v
        elif v != "" or k not in record:
            record[k] = v


def load_and_sync_favorites_gsheet(sh):
    fav_records = []
    unstarred_in_fav = set()
    try:
        ws_fav = sh.worksheet("5. 찜한공고")
    except gspread.WorksheetNotFound:
        ws_fav = None
    if ws_fav is not None:
        # 기존 찜 시트를 읽지 못하면 중단: 빈 데이터로 덮어쓰지 않습니다.
        existing_rows = read_favorite_rows(sh, ws_fav)
        for r in existing_rows:
            if not (r.get("사업명") or r.get("공고/등록번호")):
                continue
            key = extract_key_from_row(r)
            if not key:
                continue
            if not is_checked_fav(r.get("찜", "")):
                unstarred_in_fav.add(key)
                continue
            r["고유키"] = key
            r.setdefault("진행상태", "")
            # 이전 버전의 담당자는 내부 관리용이므로 원본에서 확인된 값만 복원합니다.
            if "소싱처" in r or "내부메모" in r or r.get("원본시트") != "1. 발주계획":
                r["담당자"] = ""
            r.pop("소싱처", None)
            r.pop("내부메모", None)
            fav_records.append(r)

    checked_keys = set()
    unchecked_keys = set()
    newly_added = 0
    existing_by_key = {str(r.get("고유키", "")): r for r in fav_records if r.get("고유키")}

    for sname in ("1. 발주계획", "2. 사전규격", "3. 본규격"):
        try:
            ws = sh.worksheet(sname)
        except gspread.WorksheetNotFound:
            continue
        rows = read_favorite_rows(sh, ws)
        for rd in rows:
            key = extract_key_from_row(rd)
            if not key:
                continue
            if is_checked_fav(rd.get("찜", "")):
                if key in unstarred_in_fav:
                    continue
                checked_keys.add(key)
                source = favorite_source_data(rd, sname)
                if key not in existing_by_key:
                    record = {"찜": "★", "진행상태": "확인중", "찜한일시": today.strftime("%Y-%m-%d %H:%M"), **source}
                    fav_records.append(record)
                    existing_by_key[key] = record
                    newly_added += 1
                else:
                    merge_favorite_source(existing_by_key[key], source)
            else:
                unchecked_keys.add(key)

    removed_keys = (unchecked_keys - checked_keys) | unstarred_in_fav
    before_cnt = len(fav_records)
    fav_records = [r for r in fav_records if str(r.get("고유키", "")) not in removed_keys]
    removed_cnt = (before_cnt - len(fav_records)) + len(unstarred_in_fav)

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
                # 기존에 관리 중인 진행상태를 기본값으로 덮지 않습니다.
                if str(prev.get("진행상태", "")).strip() and str(r.get("진행상태", "")).strip() in ("", "확인중"):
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
    print(f"   -> 찜한 공고 양방향 동기화 완료 (총 {len(df_fav)}건 / 신규 {newly_added}건 / 해제 {removed_cnt}건)")
    return df_fav, fav_keys, fav_title_keys


def refresh_favorite_details(df_favorites, sources):
    # 당일 API 수집 결과에 같은 공고가 있으면 새 정보를 즉시 반영합니다.
    if df_favorites.empty:
        return df_favorites
    index = {(name, extract_key_from_row(row)): row for name, rows in sources for row in rows if extract_key_from_row(row)}
    records = df_favorites.fillna("").to_dict("records")
    for record in records:
        sname = record.get("원본시트", "")
        rd = index.get((sname, record.get("고유키", "")))
        if rd is not None:
            merge_favorite_source(record, favorite_source_data(rd, sname))
    return pd.DataFrame(records)


# ==========================================
# 나라장터 API 호출 (타임아웃 30초 + 3회 재시도)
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

        success = False
        items = []
        for attempt in range(1, 4):
            try:
                res = HTTP_SESSION.get(url, params=params, timeout=(10, 45))
                data = res.json()
                header = data.get("response", {}).get("header", {})
                if header.get("resultCode") != "00":
                    print(f"   [{category_name}:{api_path}] 응답코드={header.get('resultCode')} / {header.get('resultMsg', '')}")
                    return all_items
                body = data.get("response", {}).get("body", {})
                items = body.get("items", [])
                success = True
                break
            except Exception as e:
                print(f"   [{category_name}:{api_path}] {page}p 시도 {attempt}/3 실패: {e}")
                if attempt < 3:
                    time.sleep(4 * attempt)

        if not success or not items:
            break
        if isinstance(items, dict):
            items = [items]
        for item in items:
            item["업무구분"] = category_name
        all_items.extend(items)
        if len(items) < 999:
            break
    print(f"   [{category_name}:{api_path}] 수집 {len(all_items)}건")
    return all_items


keywords = (
    "방송", "음향", "영상", "ICT", "네트워크", "서버", "인프라", "장비", "기자재", "구축",
    "ODA", "코이카", "KOICA", "수출입은행", "EDCF", "무상원조", "대외경제협력기금", "개도국", "해외조달", "한국국제협력단",
    "시스템", "스튜디오", "강의실", "실험",
)


def match_keywords(title, org="", exclude_list=None):
    combined = f"{title} {org}".upper()
    ex_words = exclude_list if exclude_list is not None else ("유지보수", "감리")
    if any(str(ex).upper() in str(title).upper() for ex in ex_words if str(ex).strip()):
        return False
    return any(k.upper() in combined for k in keywords)


def fallback_classify(title, org="", exclude_list=None):
    t = f"{title} {org}".upper()
    ex_words = exclude_list if exclude_list is not None else ("유지보수", "감리")
    if any(str(k).upper() in t for k in ex_words if str(k).strip()):
        return {"사업분야": "제외", "세부분류": "", "핵심키워드": ""}
    if any(k in t for k in ("ODA", "코이카", "KOICA", "수출입은행", "EDCF", "무상원조", "대외경제협력기금", "개도국", "해외조달", "한국국제협력단")):
        return {"사업분야": "ODA사업", "세부분류": "ODA조달", "핵심키워드": "#ODA #해외조달"}
    if any(k in t for k in ("서버", "GPU", "스토리지")):
        return {"사업분야": "ICT·인프라", "세부분류": "서버", "핵심키워드": "#서버 #인프라"}
    if any(k in t for k in ("네트워크", "스위치", "방화벽", "통신", "ICT")):
        return {"사업분야": "ICT·인프라", "세부분류": "네트워크", "핵심키워드": "#네트워크 #ICT"}
    if any(k in t for k in ("방송", "음향", "영상", "스튜디오", "전광판", "LED")):
        return {"사업분야": "방송·영상·음향", "세부분류": "방송·음향", "핵심키워드": "#방송 #영상"}
    if any(k in t for k in ("실험", "실습", "현미경", "분석기", "측정", "기자재", "강의실", "시뮬레이션")):
        return {"사업분야": "교육·연구장비", "세부분류": "실험·교육장비", "핵심키워드": "#기자재 #교육장비"}
    if any(k in t for k in ("의료", "검사", "진단", "병원", "X선")):
        return {"사업분야": "교육·연구장비", "세부분류": "의료·검사장비", "핵심키워드": "#의료장비"}
    if any(k in t for k in ("시스템", "플랫폼", "인프라", "구축")):
        return {"사업분야": "ICT·인프라", "세부분류": "통합시스템", "핵심키워드": "#시스템 #구축"}
    return {"사업분야": "확인필요", "세부분류": "기타장비", "핵심키워드": ""}


ai_cache = {}


def _classify_batch(batch_texts):
    prompt = f"""
    공공조달 입찰 분석 전문가로서 아래 목록을 타겟 사업으로 분류하고 핵심키워드(2~3개)를 뽑아주세요.
    [타겟] 방송·영상·음향 / ICT·인프라 / 교육·연구장비 / ODA사업
    [제외] 단순 유지보수 용역, 감리 사업은 반드시 "제외"
    JSON 배열로만 답변: [{{"index": 0, "사업분야": "ICT·인프라", "세부분류": "서버", "핵심키워드": "#서버 #구축 #ICT"}}]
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
    print(f"   -> AI 분류 {len(uncached)}건 ({len(batches)}회 분할) 처리 중...")
    for idx, batch in enumerate(batches):
        res = _classify_batch(batch)
        ai_cache.update(res)
        if idx < len(batches) - 1:
            time.sleep(4.5)


# ==========================================
# iOS 스타일 통합 웹 대시보드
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
    return f'<span class="st-badge {cls_map.get(s, "st-default")}">{html.escape(s)}</span>'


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
    df["_amt"] = df["낙찰금액"].apply(parse_num_safe) if "낙찰금액" in df.columns else 0.0
    if "개찰일시" in df.columns:
        df["_dt"] = df["개찰일시"].apply(parse_date_safe)
        df = df[df["_dt"].apply(lambda d: d is None or award_cutoff_date <= d <= today_date)].copy()

    for org, grp in df.groupby("수요기관"):
        org_s = str(org or "").strip()
        if not org_s:
            continue
        rates = grp["_rate"][grp["_rate"] > 0]
        avg_rate = round(float(rates.mean()), 2) if len(rates) > 0 else 0.0
        min_dt = str(grp["개찰일시"].dropna().min())[:10] if "개찰일시" in grp.columns and not grp["개찰일시"].dropna().empty else "알수없음"
        max_dt = str(grp["개찰일시"].dropna().max())[:10] if "개찰일시" in grp.columns and not grp["개찰일시"].dropna().empty else "알수없음"

        details = []
        grp_sorted = grp.sort_values(by="개찰일시", ascending=False) if "개찰일시" in grp.columns else grp
        for _, r in grp_sorted.iterrows():
            co_name = str(r.get("1순위낙찰업체", "") or "").strip() or "알수없음"
            title = str(r.get("공고명", "") or "").strip() or "알수없음"
            amt_v = parse_num_safe(r.get("낙찰금액", 0))
            amt_txt = format_amt_kr(amt_v) if amt_v > 0 else "알수없음"
            rate_v = parse_num_safe(r.get("투찰률(%)", 0))
            rate_txt = f"{rate_v:.2f}%" if rate_v > 0 else "알수없음"
            open_d = str(r.get("개찰일시", "") or "")[:10] or "알수없음"
            details.append({
                "company": co_name,
                "title": title,
                "amt": amt_txt,
                "rate": rate_txt,
                "date": open_d,
            })
        org_map[org_s] = {
            "count": int(len(grp)),
            "avg_rate": avg_rate,
            "period": f"{award_cutoff_date.strftime('%Y-%m-%d')} ~ {today_date.strftime('%Y-%m-%d')} (데이터 {min_dt} ~ {max_dt})" if min_dt != "알수없음" else f"{award_cutoff_date.strftime('%Y-%m-%d')} ~ {today_date.strftime('%Y-%m-%d')}",
            "details": details,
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
                rate_str = f"{r['평균투찰률']:.2f}%" if r['평균투찰률'] > 0 else "알수없음"
                top_rows_html += f'<tr><td class="ctr" data-label="순위">{idx+1}</td><td data-label="업체명">{html.escape(str(r["1순위낙찰업체"]))}</td><td class="ctr" data-label="건수">{int(r["건수"])}건</td><td class="num" data-label="총 낙찰금액">{int(r["총낙찰금액"]):,}</td><td class="ctr" data-label="평균 투찰률">{rate_str}</td></tr>'

    cat_rows_html = ""
    if "사업분야" in df.columns:
        grp_c = df.groupby("사업분야").agg(
            건수=("공고번호", "count"),
            평균투찰률=("_rate", lambda s: s[s > 0].mean() if (s > 0).any() else 0),
            평균참가업체=("_cnt", lambda s: s[s > 0].mean() if (s > 0).any() else 0),
        ).sort_values("건수", ascending=False).reset_index()
        for _, r in grp_c.iterrows():
            rate_str = f"{r['평균투찰률']:.2f}%" if r['평균투찰률'] > 0 else "알수없음"
            cnt_str = f"{r['평균참가업체']:.1f}개사" if r['평균참가업체'] > 0 else "알수없음"
            cat_rows_html += f'<tr><td class="ctr" data-label="사업분야">{html.escape(str(r["사업분야"]))}</td><td class="ctr" data-label="건수">{int(r["건수"])}건</td><td class="ctr" data-label="평균 투찰률">{rate_str}</td><td class="ctr" data-label="평균 참가업체">{cnt_str}</td></tr>'

    return f'''
    <div class="stat-grid">
      <div class="stat-panel">
        <h3>1순위 낙찰업체 TOP 10 (최대 {AWARD_KEEP_DAYS}일 누적)</h3>
        <div class="table-wrap" style="max-height:none;">
          <table class="card-table">
            <thead><tr><th>순위</th><th>업체명</th><th>낙찰건수</th><th>총 낙찰금액</th><th>평균 투찰률</th></tr></thead>
            <tbody>{top_rows_html or '<tr><td colspan="5" class="empty">데이터가 없습니다.</td></tr>'}</tbody>
          </table>
        </div>
      </div>
      <div class="stat-panel">
        <h3>사업분야별 평균 투찰률 / 참가업체수</h3>
        <div class="table-wrap" style="max-height:none;">
          <table class="card-table">
            <thead><tr><th>사업분야</th><th>건수</th><th>평균 투찰률</th><th>평균 참가업체</th></tr></thead>
            <tbody>{cat_rows_html or '<tr><td colspan="4" class="empty">데이터가 없습니다.</td></tr>'}</tbody>
          </table>
        </div>
      </div>
    </div>'''


def generate_html_dashboard(tabs_dict, updated_at, sheet_url="", watch_keywords=None, exclude_keywords=None, df_koica=None, koica_links=None, df_ext=None, ext_links=None):
    def get_row_amount(row):
        for k in ("추정가격", "배정예산액", "예산금액", "예산/추정가격", "기초/추정금액"):
            if k in row and str(row[k]).strip() != "":
                return int(parse_num_safe(row[k]))
        return 0

    def is_row_new(row):
        for k in ("공고일시", "규격공개일시", "진행일자", "등록일시", "개찰일시"):
            if k in row and str(row[k]).strip():
                if is_in_new_slot(row[k], today):
                    return True
        return False

    df_aw_tmp = tabs_dict.get("6. 낙찰결과", pd.DataFrame())
    org_history_map = build_org_history_map(df_aw_tmp)

    def fmt_cell(tab_name, row, col, val):
        v = clean_val(val)
        if col == "찜":
            return '<span class="new-badge" style="background:#34C759; margin:0;">관심</span>' if is_checked_fav(v) else ""
        if col == "진행상태":
            return status_badge_html(v)
        if col in ("전환여부", "예산변화"):
            s = str(v or "").strip()
            if not s:
                return ""
            badge_cls = "st-bid" if "증가" in s or "전환" in s else ("st-lock" if "감소" in s else "st-hold")
            return f'<span class="st-badge {badge_cls}">{html.escape(s)}</span>'
        if col == "현재단계":
            stage_cls = {"본규격": "st-quote", "사전규격": "st-check", "발주계획": "st-hold"}.get(str(v).strip(), "st-default")
            return f'<span class="st-badge {stage_cls}">{html.escape(str(v))}</span>'
        if col in ("발주/수요기관", "발주기관", "수요기관"):
            org_s = str(v).strip()
            if org_s in org_history_map:
                return (
                    f'<span class="org-val">{html.escape(org_s)}</span>'
                    f'<button type="button" class="org-btn" data-org="{html.escape(org_s, quote=True)}" onclick="showOrgHist(this)">이력</button>'
                )
            return f'<span class="org-val">{html.escape(org_s)}</span>'
        if col in ("마감일시", "의견등록마감일", "마감/발주시기"):
            base = f'<span class="date-val">{html.escape(str(v))}</span>'
            badge = dday_badge_html(v)
            return f'{base} {badge}' if badge else base
        if col == "공고번호" or (col == "공고/등록번호" and tab_name == "5. 찜한공고" and row.get("원본시트") == "3. 본규격"):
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
            links = [f'<a class="dl-btn" href="{html.escape(u)}" target="_blank" rel="noopener">규격서{i+1}</a>' for i, u in enumerate(urls)]
            return f'<div class="spec-links">{" ".join(links)}</div>'
        if col in ("사업명", "품명/사업명", "공고명") and str(v).strip():
            title_str = str(v)
            row_id = html.escape(str(extract_key_from_row(row) or title_str), quote=True)
            new_badge = '<span class="new-badge">NEW</span>' if is_row_new(row) else ""
            kw_html = ""
            if tab_name in ("1. 발주계획", "2. 사전규격") or (tab_name == "5. 찜한공고" and row.get("원본시트") in ("1. 발주계획", "2. 사전규격")):
                escaped_js = html.escape(title_str, quote=True)
                return f'{new_badge}<span class="read-target" data-rid="{row_id}">{html.escape(title_str)}</span><button type="button" class="copy-btn" data-copy="{escaped_js}" onclick="copyText(this)">복사</button>{kw_html}'
            url = resolve_direct_bid_link(row)
            if url:
                return f'{new_badge}<a class="bid-link read-target" data-rid="{row_id}" href="{html.escape(url)}" target="_blank" rel="noopener" onclick="markRead(this)">{html.escape(title_str)}<span class="ext-ico" aria-hidden="true">↗</span></a>{kw_html}'
            return f'{new_badge}<span class="read-target" data-rid="{row_id}">{html.escape(title_str)}</span>{kw_html}'
        if "링크" in col and isinstance(v, str) and v.startswith("http"):
            label = "공고" if "g2b.go.kr/link" in v else "규격서"
            return f'<a class="dl-btn" href="{html.escape(v)}" target="_blank" rel="noopener">{label}</a>'
        if any(k in col for k in MONEY_KEYS) and "변화" not in col and isinstance(v, (int, float)):
            return f"{int(v):,}"
        return html.escape(str(v))

    df_plan_tmp = tabs_dict.get("1. 발주계획", pd.DataFrame())
    df_pre_tmp = tabs_dict.get("2. 사전규격", pd.DataFrame())
    df_bid_tmp = tabs_dict.get("3. 본규격", pd.DataFrame())
    df_track_tmp = tabs_dict.get("4. 관심키워드 사업", pd.DataFrame())
    df_fav_tmp = tabs_dict.get("5. 찜한공고", pd.DataFrame())

    new_plan_cnt = sum(1 for _, r in df_plan_tmp.iterrows() if is_row_new(r))
    new_pre_cnt = sum(1 for _, r in df_pre_tmp.iterrows() if is_row_new(r))
    new_bid_cnt = sum(1 for _, r in df_bid_tmp.iterrows() if is_row_new(r))

    latest_items = []
    if not df_plan_tmp.empty:
        for _, r in df_plan_tmp.iterrows():
            dt_s = str(r.get("진행일자", "") or "").strip()
            latest_items.append((dt_s, "발주계획", "st-hold", str(r.get("사업명", "")), str(r.get("수요기관", "")), ""))
    if not df_pre_tmp.empty:
        for _, r in df_pre_tmp.iterrows():
            dt_s = str(r.get("규격공개일시", "") or "").strip()
            latest_items.append((dt_s, "사전규격", "st-check", str(r.get("품명/사업명", "")), str(r.get("발주기관", "")), ""))
    latest_items.sort(key=lambda x: x[0], reverse=True)

    latest_html = ""
    for dt_s, st_lbl, st_cls, title, org, url in latest_items[:7]:
        new_b = '<span class="new-badge">NEW</span>' if is_in_new_slot(dt_s, today) else ""
        t_html = f'<a class="bid-link" href="{html.escape(url)}" target="_blank" rel="noopener">{html.escape(title)}<span class="ext-ico">↗</span></a>' if url else html.escape(title)
        latest_html += f'<div class="home-item"><span class="st-badge {st_cls}">{st_lbl}</span><div class="home-item-body"><div class="home-item-title">{new_b}{t_html}</div><div class="home-item-sub">{html.escape(org)} · {html.escape(dt_s)}</div></div></div>'
    if not latest_html:
        latest_html = '<div class="muted" style="padding:12px 0;">최근 등록된 발주계획/사전규격이 없습니다.</div>'

    track_today_html = ""
    if not df_track_tmp.empty and "현재단계" in df_track_tmp.columns:
        df_track_home = df_track_tmp[df_track_tmp["현재단계"].astype(str).str.strip().isin(["발주계획", "사전규격"])].copy()
        if "등록일시" in df_track_home.columns:
            df_track_home = df_track_home.sort_values(by="등록일시", ascending=False)
        for _, r in df_track_home.head(7).iterrows():
            stage = str(r.get("현재단계", "")).strip()
            stage_cls = "st-check" if stage == "사전규격" else "st-hold"
            title = str(r.get("사업명", ""))
            org = str(r.get("발주/수요기관", ""))
            dt_s = str(r.get("등록일시", ""))
            promo = f'<span class="st-badge st-bid">{html.escape(str(r.get("전환여부", "")))}</span>' if str(r.get("전환여부", "")).strip() else ""
            track_today_html += f'<div class="home-item"><span class="st-badge {stage_cls}">{html.escape(stage)}</span>{promo}<div class="home-item-body"><div class="home-item-title">{html.escape(title)}</div><div class="home-item-sub">{html.escape(org)} · {html.escape(dt_s)} · 키워드: {html.escape(str(r.get("매칭키워드", "")))}</div></div></div>'
    if not track_today_html:
        track_today_html = '<div class="muted" style="padding:12px 0;">최근 매칭된 발주계획·사전규격 관심사업이 없습니다.</div>'

    p_cnt, s_cnt, b_cnt = {}, {}, {}
    for df_tmp, col_name, target in (
        (df_plan_tmp, "진행일자", p_cnt),
        (df_pre_tmp, "규격공개일시", s_cnt),
        (df_bid_tmp, "공고일시", b_cnt),
    ):
        if not df_tmp.empty and col_name in df_tmp.columns:
            for v in df_tmp[col_name]:
                d = parse_date_safe(v)
                if d:
                    target[d] = target.get(d, 0) + 1

    max_day_total = max(
        [p_cnt.get(today_date - datetime.timedelta(days=i), 0) + s_cnt.get(today_date - datetime.timedelta(days=i), 0) + b_cnt.get(today_date - datetime.timedelta(days=i), 0) for i in range(5)],
        default=1,
    ) or 1
    trend_html = '<div class="legend-row"><span><i class="lg-dot lg-plan"></i>발주계획</span><span><i class="lg-dot lg-pre"></i>사전규격</span><span><i class="lg-dot lg-bid"></i>본규격</span></div>'
    for i in range(4, -1, -1):
        d = today_date - datetime.timedelta(days=i)
        cp, cs, cb = p_cnt.get(d, 0), s_cnt.get(d, 0), b_cnt.get(d, 0)
        wp, ws_, wb = cp / max_day_total * 100, cs / max_day_total * 100, cb / max_day_total * 100
        wk = "월화수목금토일"[d.weekday()]
        trend_html += f'''
        <div class="bar-row">
          <div class="bar-label"><span>{d.strftime("%m/%d")} ({wk})</span><span class="muted">발주 <strong>{cp}</strong> · 사전 <strong>{cs}</strong> · 본규격 <strong>{cb}</strong></span></div>
          <div class="bar-track stacked">
            <div class="bar-seg lg-plan" style="width:{wp:.1f}%"></div>
            <div class="bar-seg lg-pre" style="width:{ws_:.1f}%"></div>
            <div class="bar-seg lg-bid" style="width:{wb:.1f}%"></div>
          </div>
        </div>'''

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

    cat_split = {}
    for df_tmp, stage_key in ((df_plan_tmp, "plan"), (df_pre_tmp, "pre"), (df_bid_tmp, "bid")):
        if not df_tmp.empty and "사업분야" in df_tmp.columns:
            for c_val in df_tmp["사업분야"].astype(str):
                if c_val and c_val != "제외":
                    cat_split.setdefault(c_val, {"plan": 0, "pre": 0, "bid": 0})
                    cat_split[c_val][stage_key] += 1
    max_cat_total = max([sum(v.values()) for v in cat_split.values()], default=1) or 1
    cat_bar_html = '<div class="legend-row"><span><i class="lg-dot lg-plan"></i>발주계획</span><span><i class="lg-dot lg-pre"></i>사전규격</span><span><i class="lg-dot lg-bid"></i>본규격</span></div>'
    for c_name, cnts in sorted(cat_split.items(), key=lambda x: sum(x[1].values()), reverse=True):
        cp, cs, cb = cnts["plan"], cnts["pre"], cnts["bid"]
        tot = cp + cs + cb
        wp, ws_, wb = cp / max_cat_total * 100, cs / max_cat_total * 100, cb / max_cat_total * 100
        cat_bar_html += f'''
        <div class="bar-row">
          <div class="bar-label"><span><strong>{html.escape(c_name)}</strong> ({tot}건)</span><span class="muted">발주 {cp} · 사전 {cs} · 본 {cb}</span></div>
          <div class="bar-track stacked">
            <div class="bar-seg lg-plan" style="width:{wp:.1f}%"></div>
            <div class="bar-seg lg-pre" style="width:{ws_:.1f}%"></div>
            <div class="bar-seg lg-bid" style="width:{wb:.1f}%"></div>
          </div>
        </div>'''
    if not cat_split:
        cat_bar_html = '<div class="muted">집계할 데이터가 없습니다.</div>'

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
        f'<div class="bar-row"><div class="bar-label"><span>{k}</span><span>{v}건 ({v/total_amt*100:.0f}%)</span></div><div class="bar-track"><div class="bar-fill indigo" style="width:{v/total_amt*100:.1f}%"></div></div></div>'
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
            koica_hl_html += f'<div class="home-item"><span class="st-badge {st_cls}">{html.escape(st_txt)}</span><div class="home-item-body"><div class="home-item-title">{html.escape(str(r.get(name_col, "")))}</div><div class="home-item-sub">{html.escape(str(r.get("수원국", "")))} · 예정 {html.escape(str(r.get("발주예정시기", "")))}</div></div></div>'
    if not koica_hl_html:
        koica_hl_html = '<div class="muted" style="padding:12px 0;">koica_plan.xlsx 데이터가 아직 없습니다.</div>'

    weekly_lines = [f"[주간 활동 현황 - {today.strftime('%Y-%m-%d')}]", "", "1. 찜한 공고 진행 현황"]
    if not df_fav_tmp.empty:
        for _, r in df_fav_tmp.head(10).iterrows():
            weekly_lines.append(f"- [{r.get('진행상태', '확인중')}] {r.get('사업명', '')} ({r.get('발주/수요기관', '')})")
    else:
        weekly_lines.append("- 등록된 찜한 공고 없음")
    weekly_lines.extend(["", "2. 주요 관심키워드 사업 (발주·사전)"])
    if not df_track_tmp.empty and "현재단계" in df_track_tmp.columns:
        for _, r in df_track_tmp[df_track_tmp["현재단계"].isin(["발주계획", "사전규격"])].head(10).iterrows():
            weekly_lines.append(f"- [{r.get('현재단계', '')}] {r.get('사업명', '')} ({r.get('발주/수요기관', '')})")
    else:
        weekly_lines.append("- 매칭된 발주·사전 관심사업 없음")
    weekly_text = "\n".join(weekly_lines)

    cal_events_list = []
    if not df_fav_tmp.empty and "마감/발주시기" in df_fav_tmp.columns:
        for _, r in df_fav_tmp.iterrows():
            d = parse_date_safe(r.get("마감/발주시기", ""))
            if d:
                cal_events_list.append({
                    "date": d.strftime("%Y-%m-%d"),
                    "title": str(r.get("사업명", "")),
                    "org": str(r.get("발주/수요기관", "")),
                    "status": str(r.get("진행상태", "") or "확인중"),
                })
    cal_events_json = json.dumps(cal_events_list, ensure_ascii=False)

    home_html = f'''
    <div class="home-search-bar">
      <input type="search" id="homeQuickSearch" placeholder="전체 공고·기관명 빠른 검색 후 Enter..." onkeydown="if(event.key==='Enter') jumpToSearch()">
      <button type="button" onclick="jumpToSearch()">공고 검색</button>
    </div>
    <div class="kpi-grid">
      <div class="kpi-card indigo"><div class="kpi-label">현재 NEW (발주/사전/본)</div><div class="kpi-val">{new_plan_cnt}<span> / {new_pre_cnt} / {new_bid_cnt}건</span></div></div>
      <div class="kpi-card blue"><div class="kpi-label">찜 견적중 / 확인중</div><div class="kpi-val">{quote_cnt}<span> / {check_cnt}건</span></div></div>
      <div class="kpi-card green"><div class="kpi-label">관심키워드 사업</div><div class="kpi-val">{len(df_track_tmp)}<span>건</span></div></div>
      <div class="kpi-card amber"><div class="kpi-label">KOICA 발주 (게시)</div><div class="kpi-val">{len(df_koica) if df_koica is not None else 0}<span> ({koica_posted_cnt})</span></div></div>
      <div class="kpi-card"><div class="kpi-label">누적 낙찰결과</div><div class="kpi-val">{len(df_aw_tmp)}<span>건</span></div></div>
    </div>

    <div class="home-split">
      <div class="home-col">
        <div class="home-widget">
          <div class="widget-head"><h3>최신 신규 공고 (발주계획·사전규격)</h3><button class="link-btn" onclick="openViewByName('g2b', 1)">사전규격 보기</button></div>
          {latest_html}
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
          <div class="widget-head"><h3>관심키워드 사업 (발주·사전 최신순)</h3><button class="link-btn" onclick="openViewByName('g2b', 3)">전체보기</button></div>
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

    kw_chip_list = "".join(f'<span class="kw-chip">{html.escape(k)}</span>' for k in (watch_keywords or []))
    ex_chip_list = "".join(f'<span class="kw-chip ex">{html.escape(k)}</span>' for k in (exclude_keywords or []))
    kw_banner_html = f'''
    <div class="kw-banner">
      <div class="kw-banner-title">관심키워드 ({len(watch_keywords or [])}개) · 제외키워드 ({len(exclude_keywords or [])}개) <span class="muted">— 구글 시트 [관심키워드] / [제외키워드] 탭에서 수정</span></div>
      <div class="kw-chips">{kw_chip_list or '<span class="muted">없음</span>'}{ex_chip_list}</div>
    </div>'''

    tab_buttons = []
    tab_panels = []
    HIDE_COLS = {"공고링크", "바로가기링크", "링크", "규격서링크1", "규격서링크2", "규격서링크3", "핵심키워드"}
    TITLE_COLS = {"사업명", "품명/사업명", "공고명"}
    SHARE_TABS = {"3. 본규격"}
    SHARE_NOTICE_MAP = {
        "1. 발주계획": (
            "warn",
            "공유 제한(본공고 전용)",
            "발주계획 및 사전규격은 나라장터 오픈API에서 개별 공고 상세 URL 제공이 제한되어 직접 링크 공유가 불가합니다. <strong>3. 본규격(본공고)</strong>에서 공유해 주세요.",
        ),
        "2. 사전규격": (
            "warn",
            "공유 제한(본공고 전용)",
            "사전규격은 개별 공고 상세 URL이 없어 공유가 제한됩니다. 규격서 링크를 이용하거나 <strong>3. 본규격(본공고)</strong>에서 공유하세요.",
        ),
        "3. 본규격": (
            "ok",
            "공유 가능",
            "본공고 상세 URL이 포함되어 외부 공유가 가능합니다.",
        ),
    }

    for idx, (tab_name, df) in enumerate(tabs_dict.items()):
        active = "active" if idx == 0 else ""
        tab_buttons.append(f'<button class="tab-btn {active}" onclick="openTab({idx})">{html.escape(tab_name)} <span class="cnt">{len(df)}</span></button>')

        headers = [c for c in df.columns if c not in HIDE_COLS]
        if any(k in df.columns for k in ("규격서링크1", "규격서링크2", "규격서링크3")) and "규격서첨부" not in headers:
            headers.append("규격서첨부")
        if tab_name in SHARE_TABS or tab_name == "5. 찜한공고":
            headers.append("공유")

        th_html = "".join(f'<th class="sortable" onclick="sortTable(this, {ci})">{html.escape(c)}</th>' for ci, c in enumerate(headers))
        rows_html = []
        for _, row in df.iterrows():
            tds = []
            for c in headers:
                if c == "공유":
                    if tab_name == "5. 찜한공고" and (row.get("원본시트") != "3. 본규격" or not resolve_direct_bid_link(row)):
                        tds.append('<td class="ctr" data-label="공유">-</td>')
                        continue
                    s_title = str(row.get("공고명") or row.get("품명/사업명") or row.get("사업명") or "")
                    s_cat = str(row.get("사업분야") or "")
                    s_org = str(row.get("발주/수요기관") or row.get("발주기관") or row.get("수요기관") or "")
                    s_amt = format_amt_kr(get_row_amount(row))
                    s_dt = str(row.get("마감일시") or row.get("의견등록마감일") or row.get("발주시기") or row.get("마감/발주시기") or "-")
                    s_url = resolve_direct_bid_link(row) or "https://www.g2b.go.kr/"
                    tds.append(
                        f'<td class="ctr" data-label="공유">'
                        f'<button type="button" class="copy-btn" '
                        f'data-title="{html.escape(s_title, quote=True)}" '
                        f'data-cat="{html.escape(s_cat, quote=True)}" '
                        f'data-org="{html.escape(s_org, quote=True)}" '
                        f'data-amt="{html.escape(s_amt, quote=True)}" '
                        f'data-dt="{html.escape(s_dt, quote=True)}" '
                        f'data-url="{html.escape(s_url, quote=True)}" '
                        f'onclick="shareNotice(this)">공유</button></td>'
                    )
                    continue
                is_title = c in TITLE_COLS
                cls = "card-title" if is_title else ("num" if any(k in c for k in MONEY_KEYS) and "변화" not in c else ("ctr" if (c in ("찜", "진행상태", "현재단계", "전환여부", "예산변화") or "링크" in c or any(k in c for k in CENTER_KEYS)) else ""))
                val_to_fmt = "" if c == "규격서첨부" else row[c]
                if tab_name == "5. 찜한공고" and c in ("담당자", "세부분류") and not str(clean_val(val_to_fmt)).strip():
                    val_to_fmt = "-"
                tds.append(f'<td class="{cls}" data-label="{html.escape(c, quote=True)}">{fmt_cell(tab_name, row, c, val_to_fmt)}</td>')
            cat = html.escape(str(row.get("사업분야", ""))) if "사업분야" in df.columns else ""
            amt_attr = get_row_amount(row)
            rows_html.append(f'<tr data-cat="{cat}" data-amt="{amt_attr}">{"".join(tds)}</tr>')
        body_html = "".join(rows_html) if rows_html else f'<tr><td colspan="{max(len(headers),1)}" class="empty">표시할 데이터가 없습니다.</td></tr>'
        banner = kw_banner_html if tab_name == "4. 관심키워드 사업" else ""
        notice_info = SHARE_NOTICE_MAP.get(tab_name)
        share_notice_html = ""
        if notice_info:
            n_cls, n_tag, n_msg = notice_info
            share_notice_html = (
                f'<div class="share-notice {n_cls}">'
                f'<span class="share-notice-tag">{html.escape(n_tag)}</span>'
                f'<span>{n_msg}</span>'
                f'</div>'
            )
        tab_panels.append(f'''
        <div class="panel {active}" id="panel-{idx}">
          {banner}
          <div class="current-tab-cap">현재 보기: <strong>{html.escape(tab_name)}</strong> (총 {len(df)}건)</div>
          {share_notice_html}
          <div class="table-wrap">
            <table class="card-table">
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
            tr_cls = ""
            tds = []
            for c in hdrs:
                v = clean_val(row[c])
                cls = "num" if "입찰한도액" in c or "금액" in c else ("ctr" if any(k in c for k in CENTER_KEYS) or "링크" in c else "")
                if c in row_lk:
                    cell_html = f'<a class="dl-btn" href="{html.escape(row_lk[c])}" target="_blank" rel="noopener">{html.escape(str(v) if v else "바로가기")}</a>'
                elif isinstance(v, (int, float)) and ("입찰한도액" in c or "금액" in c):
                    cell_html = f"{int(v):,}"
                elif isinstance(v, str) and v.startswith("http"):
                    cell_html = f'<a class="dl-btn" href="{html.escape(v)}" target="_blank" rel="noopener">바로가기</a>'
                else:
                    cell_html = html.escape(str(v))

                tds.append(f'<td class="{cls}" data-label="{html.escape(c, quote=True)}">{cell_html}</td>')
            rows_s.append(f'<tr{tr_cls}>{"".join(tds)}</tr>')
        return f'''
        <div class="toolbar"><div style="font-weight:700;color:var(--text);">{html.escape(title_text)} (총 {len(df)}건)</div></div>
        <div class="panel-pad"><div class="table-wrap"><table class="card-table"><thead><tr>{th_s}</tr></thead><tbody>{"".join(rows_s)}</tbody></table></div></div>'''

    koica_section_html = build_excel_section(
        df_koica, koica_links, "KOICA 2027년 기자재·구축 발주계획",
        '<div class="info-card"><h2>코이카 발주계획</h2><p>아직 자동 생성된 <code>koica_plan.xlsx</code> 파일이 없습니다.</p></div>'
    )
    ext_section_html = build_excel_section(
        df_ext, ext_links, "유관기관(EDCF·NIA·NIPA·KIAT) 공고",
        '''<div class="info-card"><h2>유관기관 공고 통합</h2><p>저장소에 <code>ext_orgs.xlsx</code> 파일이 생성되면 이곳에 자동으로 통합됩니다.</p></div>
        <div class="admin-grid">
          <div class="admin-card"><h3>한국수출입은행 (EDCF)</h3><p>대외경제협력기금 사업·입찰 정보 조회</p><a class="admin-btn primary" href="https://www.edcfkorea.go.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
          <div class="admin-card"><h3>NIA (한국지능정보사회진흥원)</h3><p>국내·해외 디지털 정부 및 ICT 사업 입찰</p><a class="admin-btn primary" href="https://www.nia.or.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
          <div class="admin-card"><h3>NIPA (정보통신산업진흥원)</h3><p>SW·AI·디지털 전환 및 글로벌 진출 사업</p><a class="admin-btn primary" href="https://www.nipa.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
          <div class="admin-card"><h3>KIAT (한국산업기술진흥원)</h3><p>산업기술 ODA 및 국제공동기술개발 사업</p><a class="admin-btn primary" href="https://www.kiat.or.kr/" target="_blank" rel="noopener">바로가기 ↗</a></div>
        </div>'''
    )

    stats_html = build_awards_stats_html(df_aw_tmp)
    org_hist_json = json.dumps(org_history_map, ensure_ascii=False)

    sheet_btn_sidebar = f'<a class="sheet-btn" href="{html.escape(sheet_url)}" target="_blank" rel="noopener" style="flex:1; text-align:center;">관리자시트 열기</a>' if sheet_url else ""
    sheet_admin_btn = f'<a class="admin-btn primary" href="{html.escape(sheet_url)}" target="_blank" rel="noopener">관리자시트 열기</a>' if sheet_url else '<span class="muted">구글 시트 URL이 연결되지 않았습니다.</span>'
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
    --bg: #f2f2f7; --card: #ffffff; --text: #1c1c1e; --text-sub: #3a3a3c; --muted: #8e8e93;
    --border: rgba(60, 60, 67, 0.12); --border-light: rgba(60, 60, 67, 0.07);
    --primary: #007aff; --primary-hover: #0066d6; --indigo: #5856d6; --green: #34c759; --orange: #ff9500; --red: #ff3b30;
    --seg-bg: rgba(118, 118, 128, 0.12);
    --row-alt: #f9f9fb; --row-hover: #f2f7ff; --header-bg: rgba(255, 255, 255, 0.82);
    --shadow: 0 2px 10px rgba(0, 0, 0, 0.045), 0 0 1px rgba(0, 0, 0, 0.06);
  }}
  body.dark {{
    --bg: #000000; --card: #1c1c1e; --text: #f2f2f7; --text-sub: #d1d1d6; --muted: #8e8e93;
    --border: rgba(84, 84, 88, 0.55); --border-light: rgba(84, 84, 88, 0.3);
    --primary: #0a84ff; --primary-hover: #409cff; --indigo: #5e5ce6; --green: #30d158; --orange: #ff9f0a; --red: #ff453a;
    --seg-bg: rgba(118, 118, 128, 0.24);
    --row-alt: #242426; --row-hover: #2c2c2e; --header-bg: rgba(28, 28, 30, 0.82);
    --shadow: 0 2px 12px rgba(0, 0, 0, 0.45);
  }}
  * {{ box-sizing: border-box; }}
  html, body {{ margin: 0; padding: 0; max-width: 100%; overflow-x: hidden; font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Apple SD Gothic Neo", "Pretendard", "Malgun Gothic", sans-serif; background: var(--bg); color: var(--text); min-height: 100vh; -webkit-text-size-adjust: 100%; }}
  .backdrop {{ display: none; position: fixed; inset: 0; background: rgba(0, 0, 0, 0.38); backdrop-filter: blur(4px); -webkit-backdrop-filter: blur(4px); z-index: 90; }}
  .backdrop.open {{ display: block; }}
  .sidebar {{ position: fixed; top: 0; left: 0; height: 100vh; width: 268px; background: var(--card); color: var(--text); border-right: 1px solid var(--border); display: flex; flex-direction: column; padding: 16px 12px; transform: translateX(-100%); transition: transform 0.26s cubic-bezier(0.25, 0.8, 0.25, 1); z-index: 100; box-shadow: 6px 0 28px rgba(0,0,0,0.14); }}
  .sidebar.open {{ transform: translateX(0); }}
  .sidebar-head {{ display: flex; align-items: center; justify-content: space-between; padding: 6px 10px 14px; border-bottom: 1px solid var(--border-light); margin-bottom: 12px; }}
  .sidebar .brand {{ font-size: 18px; font-weight: 800; color: var(--text); letter-spacing: -0.02em; }}
  .close-btn {{ border: none; background: transparent; color: var(--muted); font-size: 24px; cursor: pointer; padding: 2px 6px; border-radius: 8px; }}
  .nav-btn {{ border: none; background: transparent; color: var(--text-sub); text-align: left; padding: 14px 16px; margin-bottom: 5px; font-size: 17px; font-weight: 600; cursor: pointer; border-radius: 12px; transition: all 0.16s ease; }}
  .nav-btn:hover {{ background: var(--seg-bg); color: var(--text); }}
  .nav-btn.active {{ background: rgba(0, 122, 255, 0.15); color: var(--primary); font-size: 17.5px; font-weight: 800; box-shadow: inset 4px 0 0 var(--primary); }}
  body.dark .nav-btn.active {{ background: rgba(10, 132, 255, 0.22); }}
  .sidebar-footer {{ margin-top: auto; padding-top: 12px; border-top: 1px solid var(--border-light); display: flex; align-items: center; gap: 8px; }}
  .main {{ width: 100%; max-width: 100%; min-width: 0; overflow-x: hidden; display: flex; flex-direction: column; }}
  header {{ background: var(--header-bg); backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px); color: var(--text); border-bottom: 1px solid var(--border); padding: 14px 22px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; width: 100%; position: sticky; top: 0; z-index: 50; }}
  .header-left {{ display: flex; align-items: center; gap: 14px; }}
  .menu-toggle, .theme-btn {{ border: 1px solid var(--border); background: var(--card); color: var(--text); font-size: 16px; line-height: 1; padding: 8px 11px; border-radius: 12px; cursor: pointer; box-shadow: 0 1px 2px rgba(0,0,0,0.04); transition: transform 0.12s; flex-shrink: 0; }}
  .menu-toggle:active, .theme-btn:active {{ transform: scale(0.95); }}
  header h1 {{ margin: 0; font-size: 22px; font-weight: 800; letter-spacing: -0.025em; }}
  .header-right {{ display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }}
  header .meta {{ font-size: 11.5px; color: var(--muted); text-align: right; line-height: 1.4; }}
  .sheet-btn {{ display: inline-block; padding: 9px 14px; background: var(--primary); color: #fff !important; text-decoration: none; border-radius: 12px; font-size: 13px; font-weight: 700; white-space: nowrap; box-shadow: 0 2px 8px rgba(0,122,255,0.28); transition: background 0.15s; }}
  .sheet-btn:hover {{ background: var(--primary-hover); }}
  .view {{ display: none; width: 100%; max-width: 100%; overflow-x: hidden; }}
  .view.active {{ display: block; }}
  .home-search-bar {{ display: flex; gap: 10px; padding: 18px 22px 6px; }}
  .home-search-bar input {{ flex: 1; min-width: 0; padding: 12px 16px; border: 1px solid var(--border); border-radius: 14px; font-size: 14.5px; background: var(--card); color: var(--text); box-shadow: var(--shadow); outline: none; }}
  .home-search-bar button {{ padding: 0 22px; border: none; border-radius: 14px; background: var(--primary); color: #fff; font-size: 14px; font-weight: 700; cursor: pointer; white-space: nowrap; box-shadow: 0 2px 8px rgba(0,122,255,0.25); }}
  .home-split {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; padding: 0 22px 26px; align-items: stretch; }}
  .home-col {{ display: flex; flex-direction: column; gap: 16px; min-width: 0; }}
  .home-sub-split {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; min-width: 0; }}
  .home-widget {{ background: var(--card); border-radius: 18px; padding: 18px; min-width: 0; box-shadow: var(--shadow); }}
  .widget-fill {{ flex: 1; display: flex; flex-direction: column; }}
  .widget-head {{ display: flex; align-items: center; justify-content: space-between; margin-bottom: 12px; padding-bottom: 9px; border-bottom: 1px solid var(--border-light); }}
  .widget-head h3 {{ margin: 0; font-size: 15.5px; font-weight: 700; color: var(--text); letter-spacing: -0.015em; }}
  .link-btn {{ border: none; background: transparent; color: var(--primary); font-size: 12.5px; font-weight: 600; cursor: pointer; padding: 2px 4px; }}
  .home-item {{ display: flex; align-items: flex-start; gap: 10px; padding: 10px 0; border-bottom: 1px solid var(--border-light); }}
  .home-item:last-child {{ border-bottom: none; }}
  .home-item-body {{ min-width: 0; flex: 1; }}
  .home-item-title {{ font-size: 13.5px; font-weight: 600; color: var(--text); line-height: 1.4; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
  .home-item-sub {{ font-size: 11.5px; color: var(--muted); margin-top: 2px; }}
  .legend-row {{ display: flex; gap: 12px; font-size: 11.5px; color: var(--muted); margin-bottom: 10px; }}
  .lg-dot {{ display: inline-block; width: 8px; height: 8px; border-radius: 50%; margin-right: 4px; }}
  .lg-plan {{ background: #8e8e93; }}
  .lg-pre {{ background: #ff9500; }}
  .lg-bid {{ background: #007aff; }}
  .bar-row {{ margin-bottom: 11px; }}
  .bar-label {{ display: flex; justify-content: space-between; font-size: 12px; color: var(--text-sub); margin-bottom: 5px; gap: 8px; }}
  .bar-track {{ height: 9px; background: var(--seg-bg); border-radius: 999px; overflow: hidden; }}
  .bar-track.stacked {{ display: flex; gap: 1.5px; }}
  .bar-seg {{ height: 100%; }}
  .bar-fill {{ height: 100%; background: var(--primary); border-radius: 999px; }}
  .bar-fill.indigo {{ background: var(--indigo); }}
  .status-pill-row {{ display: flex; justify-content: space-between; align-items: center; padding: 8px 0; border-bottom: 1px solid var(--border-light); font-size: 13.5px; font-weight: 600; }}
  #weeklySummaryBox {{ width: 100%; flex: 1; min-height: 185px; padding: 14px; border: 1px solid var(--border); border-radius: 12px; font-size: 12.5px; line-height: 1.55; font-family: inherit; resize: vertical; background: var(--row-alt); color: var(--text); }}

  .toolbar {{ background: var(--header-bg); backdrop-filter: blur(18px); -webkit-backdrop-filter: blur(18px); padding: 12px 22px; border-bottom: 1px solid var(--border); display: flex; flex-wrap: wrap; gap: 12px; align-items: center; width: 100%; max-width: 100%; }}
  .tabs-scroll {{ display: inline-flex; flex-wrap: wrap; gap: 4px; align-items: center; background: var(--seg-bg); padding: 4px; border-radius: 14px; max-width: 100%; }}
  .tab-btn {{ border: none; background: transparent; color: var(--muted); padding: 8px 13px; border-radius: 10px; font-size: 13px; cursor: pointer; font-weight: 600; white-space: nowrap; flex-shrink: 0; transition: all 0.2s cubic-bezier(0.25, 0.8, 0.25, 1); }}
  .tab-btn:hover {{ color: var(--text); }}
  .tab-btn .cnt {{ display: inline-block; margin-left: 4px; padding: 1px 6px; border-radius: 999px; font-size: 11px; background: rgba(142,142,147,0.16); color: inherit; }}
  .tab-btn.active {{ background: var(--primary); color: #fff; font-weight: 700; transform: scale(1.03); box-shadow: 0 3px 10px rgba(0, 122, 255, 0.35); }}
  .tab-btn.active .cnt {{ background: rgba(255, 255, 255, 0.26); color: #fff; }}
  .current-tab-cap {{ font-size: 12.5px; color: var(--muted); margin: 0 2px 10px; }}
  .current-tab-cap strong {{ color: var(--primary); }}

  .filters {{ margin-left: auto; display: flex; gap: 8px; flex-wrap: wrap; }}
  input[type="search"], select {{ padding: 8px 12px; border: 1px solid var(--border); border-radius: 11px; font-size: 13px; background: var(--card); color: var(--text); }}
  input[type="search"] {{ width: 210px; }}
  .kw-banner {{ background: var(--card); border-radius: 14px; padding: 13px 16px; margin-bottom: 12px; box-shadow: var(--shadow); }}
  .kw-banner-title {{ font-size: 12.5px; font-weight: 700; color: var(--text); margin-bottom: 8px; }}
  .kw-chips {{ display: flex; flex-wrap: wrap; gap: 6px; }}
  .kw-chip {{ display: inline-block; padding: 4px 10px; background: rgba(0,122,255,0.1); color: var(--primary); border-radius: 999px; font-size: 12px; font-weight: 600; }}
  .kw-chip.ex {{ background: rgba(255,59,48,0.1); color: var(--red); }}
  .panel {{ display: none; padding: 14px 22px; width: 100%; max-width: 100%; }}
  .panel.active {{ display: block; }}
  .panel-pad {{ padding: 14px 22px; width: 100%; max-width: 100%; }}
  .table-wrap {{ width: 100%; max-width: 100%; background: var(--card); border-radius: 16px; overflow-x: auto; overflow-y: auto; max-height: calc(100vh - 190px); box-shadow: var(--shadow); -webkit-overflow-scrolling: touch; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  thead th {{ position: sticky; top: 0; background: var(--row-alt); color: var(--muted); font-weight: 700; padding: 11px 10px; border-bottom: 1px solid var(--border); white-space: nowrap; z-index: 1; text-align: center; }}
  thead th.sortable {{ cursor: pointer; user-select: none; }}
  tbody td {{ padding: 10px; border-bottom: 1px solid var(--border-light); vertical-align: middle; color: var(--text); }}
  tbody tr:nth-child(even) {{ background: var(--row-alt); }}
  tbody tr:hover {{ background: var(--row-hover); }}
  tbody tr.hl-row {{ background: rgba(255, 204, 0, 0.14) !important; }}
  .ctr {{ text-align: center; white-space: nowrap; }}
  .num {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
  .bid-link {{ color: inherit; text-decoration: none; font-weight: 600; cursor: pointer; }}
  .bid-link:hover {{ color: var(--primary); text-decoration: underline; }}
  .is-read {{ opacity: 0.45 !important; }}
  .ext-ico {{ margin-left: 4px; font-size: 11px; color: var(--muted); font-weight: 700; }}
  .copy-btn, .org-btn {{ margin-left: 6px; padding: 2px 8px; font-size: 10.5px; border: 1px solid var(--border); background: var(--row-alt); color: var(--primary); font-weight: 600; border-radius: 7px; cursor: pointer; vertical-align: middle; white-space: nowrap; }}
  .copy-btn.big {{ padding: 6px 12px; font-size: 12px; background: var(--primary); color: #fff; border-color: var(--primary); border-radius: 9px; }}
  .new-badge {{ display: inline-block; margin-right: 5px; padding: 2px 6px; font-size: 10px; font-weight: 800; color: #fff; background: var(--red); border-radius: 6px; vertical-align: middle; }}
  .amend-badge {{ display: inline-block; margin-left: 4px; padding: 2px 6px; font-size: 10px; font-weight: 700; color: #c2410c; background: #ffedd5; border-radius: 5px; }}
  .dday {{ display: inline-block; margin-left: 4px; padding: 2px 7px; border-radius: 6px; font-size: 10.5px; font-weight: 700; }}
  .d-urgent {{ background: rgba(255,59,48,0.14); color: var(--red); }}
  .d-soon {{ background: rgba(255,149,0,0.16); color: #c2410c; }}
  .d-normal {{ background: var(--seg-bg); color: var(--text-sub); }}
  .d-end {{ background: var(--seg-bg); color: var(--muted); }}
  .st-badge {{ display: inline-block; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; white-space: nowrap; }}
  .st-quote {{ background: rgba(0,122,255,0.14); color: var(--primary); }}
  .st-check {{ background: rgba(255,149,0,0.16); color: #c96a00; }}
  .st-lock {{ background: rgba(255,59,48,0.14); color: var(--red); }}
  .st-bid {{ background: rgba(52,199,89,0.16); color: #1b8a3b; }}
  .st-hold {{ background: var(--seg-bg); color: var(--text-sub); }}
  .st-drop {{ background: var(--seg-bg); color: var(--muted); }}
  .dl-btn {{ display: inline-block; padding: 5px 10px; background: var(--primary); color: #fff !important; text-decoration: none; border-radius: 8px; font-size: 11px; font-weight: 600; white-space: nowrap; }}
  .spec-links {{ display: flex; gap: 4px; flex-wrap: nowrap; white-space: nowrap; align-items: center; justify-content: flex-start; }}
  .empty {{ text-align: center; padding: 36px; color: var(--muted); }}
  .info-card {{ margin: 16px 22px; padding: 22px; background: var(--card); border-radius: 18px; line-height: 1.65; box-shadow: var(--shadow); }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 12px; padding: 14px 22px; }}
  .kpi-card {{ background: var(--card); border-radius: 16px; padding: 16px; box-shadow: var(--shadow); border-left: 4px solid var(--muted); }}
  .kpi-card.indigo {{ border-left-color: var(--indigo); }}
  .kpi-card.blue {{ border-left-color: var(--primary); }}
  .kpi-card.green {{ border-left-color: var(--green); }}
  .kpi-card.amber {{ border-left-color: var(--orange); }}
  .kpi-label {{ font-size: 12px; color: var(--muted); font-weight: 600; margin-bottom: 6px; }}
  .kpi-val {{ font-size: 22px; font-weight: 800; color: var(--text); letter-spacing: -0.025em; }}
  .kpi-val span {{ font-size: 12.5px; font-weight: 600; color: var(--muted); }}
  .stat-grid, .admin-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 16px; padding: 16px 22px; }}
  .stat-panel, .admin-card {{ background: var(--card); border-radius: 18px; padding: 20px; box-shadow: var(--shadow); }}
  .admin-card {{ display: flex; flex-direction: column; gap: 10px; }}
  .admin-card h3, .stat-panel h3 {{ margin: 0 0 8px; font-size: 15.5px; color: var(--text); }}
  .admin-card p {{ margin: 0; font-size: 13px; color: var(--muted); flex: 1; }}
  .admin-btn {{ display: inline-block; text-align: center; padding: 11px 14px; border-radius: 12px; font-size: 13.5px; font-weight: 700; text-decoration: none; }}
  .admin-btn.primary {{ background: var(--primary); color: #fff !important; }}
  .admin-btn.green {{ background: var(--green); color: #fff !important; }}
  .admin-btn.amber {{ background: var(--orange); color: #fff !important; }}

  .cal-layout {{ display: grid; grid-template-columns: 1fr 310px; gap: 16px; padding: 16px 22px 24px; min-height: calc(100vh - 96px); }}
  .cal-main-card, .cal-side-card {{ background: var(--card); border-radius: 18px; padding: 18px; box-shadow: var(--shadow); display: flex; flex-direction: column; min-width: 0; }}
  .cal-toolbar {{ display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; gap: 10px; }}
  .cal-nav {{ display: flex; align-items: center; gap: 6px; }}
  .cal-nav button {{ border: 1px solid var(--border); background: var(--row-alt); color: var(--text); padding: 6px 12px; border-radius: 10px; font-size: 13px; font-weight: 700; cursor: pointer; }}
  .cal-grid-table {{ width: 100%; border-collapse: collapse; table-layout: fixed; flex: 1; height: calc(100vh - 210px); }}
  .cal-grid-table th {{ padding: 8px; font-size: 12px; color: var(--muted); border-bottom: 1px solid var(--border); }}
  .cal-grid-table th.sun {{ color: var(--red); }}
  .cal-grid-table th.sat {{ color: var(--primary); }}
  .cal-grid-table td {{ vertical-align: top; padding: 7px; border: 1px solid var(--border-light); height: 110px; }}
  .cal-day-num {{ display: inline-flex; align-items: center; justify-content: center; width: 24px; height: 24px; font-size: 12.5px; font-weight: 700; border-radius: 50%; margin-bottom: 4px; }}
  .cal-day-num.sun {{ color: var(--red); }}
  .cal-day-num.sat {{ color: var(--primary); }}
  .cal-day-num.today {{ background: var(--primary); color: #fff !important; }}
  .cal-ev {{ font-size: 10.5px; background: rgba(0,122,255,0.12); color: var(--primary); border-radius: 6px; padding: 3px 6px; margin-bottom: 3px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-weight: 600; }}
  .cal-side-item {{ padding: 10px 0; border-bottom: 1px solid var(--border-light); }}
  .cal-side-item:last-child {{ border-bottom: none; }}

  .modal-bg {{ display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.45); backdrop-filter: blur(4px); -webkit-backdrop-filter: blur(4px); z-index: 200; align-items: center; justify-content: center; padding: 16px; }}
  .modal-bg.open {{ display: flex; }}
  .modal-box {{ background: var(--card); color: var(--text); border-radius: 20px; max-width: 560px; width: 100%; max-height: 82vh; overflow-y: auto; padding: 22px; box-shadow: 0 24px 48px rgba(0,0,0,0.28); }}
  .modal-box h3 {{ margin: 0 0 12px; font-size: 18px; font-weight: 800; }}
  .modal-close {{ float: right; border: none; background: var(--seg-bg); width: 28px; height: 28px; border-radius: 50%; font-size: 18px; cursor: pointer; color: var(--text-sub); line-height: 1; }}
  .org-stat-box {{ background: var(--row-alt); border-radius: 12px; padding: 12px 14px; margin-bottom: 14px; font-size: 13px; line-height: 1.6; }}
  .org-detail-item {{ padding: 10px 0; border-bottom: 1px solid var(--border-light); font-size: 12.5px; line-height: 1.5; }}
  .org-detail-item:last-child {{ border-bottom: none; }}
  .muted {{ color: var(--muted); font-size: 12px; }}

  .share-notice {{
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 10px 14px;
    margin-bottom: 10px;
    border-radius: 12px;
    font-size: 12.5px;
    line-height: 1.45;
    box-shadow: var(--shadow);
  }}
  .share-notice.warn {{
    background: rgba(255, 149, 0, 0.14);
    border: 1px solid rgba(255, 149, 0, 0.35);
    color: var(--text);
  }}
  .share-notice.ok {{
    background: rgba(52, 199, 89, 0.12);
    border: 1px solid rgba(52, 199, 89, 0.32);
    color: var(--text);
  }}
  .share-notice-tag {{
    flex-shrink: 0;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 800;
  }}
  .share-notice.warn .share-notice-tag {{
    background: var(--orange);
    color: #fff;
  }}
  .share-notice.ok .share-notice-tag {{
    background: var(--green);
    color: #fff;
  }}

  /* 맨 위로 플로팅 버튼 (↑) */
  .scroll-top-btn {{
    position: fixed;
    right: 16px;
    bottom: 22px;
    width: 42px;
    height: 42px;
    border-radius: 50%;
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--primary);
    font-size: 18px;
    font-weight: 800;
    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.16);
    cursor: pointer;
    z-index: 80;
    display: flex;
    align-items: center;
    justify-content: center;
    opacity: 0;
    pointer-events: none;
    transform: translateY(10px);
    transition: opacity 0.18s ease, transform 0.18s ease;
  }}
  .scroll-top-btn.show {{
    opacity: 1;
    pointer-events: auto;
    transform: translateY(0);
  }}

  @media (max-width: 960px) {{
    .home-split, .home-sub-split, .cal-layout {{ grid-template-columns: 1fr; }}
    .cal-grid-table {{ height: auto; }}
  }}
  @media (max-width: 1024px) {{
    header {{
      position: fixed;
      top: 0;
      left: 0;
      right: 0;
      z-index: 60;
      padding: 10px 14px;
      gap: 4px;
    }}
    .main {{
      padding-top: var(--header-h, 86px);
    }}
    header h1 {{ font-size: 18px; }}
    .header-right {{ width: 100%; justify-content: flex-start; }}
    header .meta {{ font-size: 10px; line-height: 1.25; text-align: left; }}
    .home-search-bar {{ padding: 12px 14px 0; }}
    .kpi-grid {{ padding: 12px 14px; grid-template-columns: 1fr 1fr; gap: 8px; }}
    .kpi-card {{ padding: 13px; }}
    .kpi-val {{ font-size: 18px; }}
    .home-split {{ padding: 0 14px 18px; gap: 12px; }}
    .toolbar {{ padding: 10px 14px; gap: 8px; flex-direction: column; align-items: stretch; }}
    .tabs-scroll {{ display: flex; flex-wrap: nowrap; overflow-x: auto; width: 100%; max-width: 100%; scrollbar-width: none; }}
    .tabs-scroll::-webkit-scrollbar {{ display: none; }}
    .tab-btn {{ padding: 7px 11px; font-size: 12px; }}
    .filters {{ margin-left: 0; width: 100%; }}
    select {{ flex: 1; min-width: 0; font-size: 12px; padding: 7px 6px; }}
    input[type="search"] {{ width: 100%; font-size: 13px; padding: 8px 10px; }}
    .panel, .panel-pad, .cal-layout {{ padding: 10px 14px; }}
    .share-notice {{ flex-wrap: wrap; font-size: 12px; padding: 9px 12px; }}
    .table-wrap {{ background: transparent; box-shadow: none; max-height: none; overflow: visible; }}
    table.card-table, table.card-table thead, table.card-table tbody, table.card-table th, table.card-table td, table.card-table tr {{ display: block; width: 100%; }}
    table.card-table thead {{ display: none; }}
    table.card-table tbody tr {{
      display: block;
      margin-bottom: 8px;
      padding: 8px 10px;
      border-radius: 10px;
      border: 1px solid var(--border);
      background: var(--card);
    }}
    table.card-table tbody td {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      padding: 2.5px 2px;
      font-size: 12px;
      line-height: 1.3;
      border-bottom: none;
    }}
    table.card-table tbody td[data-label="발주기관"],
    table.card-table tbody td[data-label="수요기관"],
    table.card-table tbody td[data-label="발주/수요기관"],
    table.card-table tbody td[data-label="의견등록마감일"],
    table.card-table tbody td[data-label="마감일시"],
    table.card-table tbody td[data-label="마감/발주시기"] {{
      flex-wrap: nowrap;
      gap: 8px;
    }}
    table.card-table tbody td[data-label="발주기관"] .org-val,
    table.card-table tbody td[data-label="수요기관"] .org-val,
    table.card-table tbody td[data-label="발주/수요기관"] .org-val,
    table.card-table tbody td[data-label="의견등록마감일"] .date-val,
    table.card-table tbody td[data-label="마감일시"] .date-val,
    table.card-table tbody td[data-label="마감/발주시기"] .date-val {{
      margin-left: auto;
      text-align: right;
      min-width: 0;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }}
    table.card-table tbody td[data-label="발주기관"] > .org-btn,
    table.card-table tbody td[data-label="수요기관"] > .org-btn,
    table.card-table tbody td[data-label="발주/수요기관"] > .org-btn,
    table.card-table tbody td[data-label="의견등록마감일"] > .dday,
    table.card-table tbody td[data-label="마감일시"] > .dday,
    table.card-table tbody td[data-label="마감/발주시기"] > .dday {{
      flex-shrink: 0;
    }}
    table.card-table tbody td::before {{
      content: attr(data-label);
      flex-shrink: 0;
      font-size: 11px;
      font-weight: 600;
      color: var(--muted);
      margin-right: 8px;
    }}
    table.card-table tbody td.card-title {{
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 8px;
      text-align: left !important;
      font-size: 14.5px;
      font-weight: 700;
      line-height: 1.35;
      padding: 5px 2px 6px 2px;
      margin: 2px 0 4px 0;
      border-bottom: 1px solid var(--border-light);
      color: var(--text);
    }}
    table.card-table tbody td.card-title::before {{ display: none; }}
    table.card-table tbody td.card-title button {{
      flex-shrink: 0;
      margin-top: 1px;
    }}
    table.card-table tbody td[data-label="규격서첨부"] {{
      justify-content: flex-end;
      flex-wrap: wrap;
      gap: 5px;
    }}
    table.card-table tbody td[data-label="규격서첨부"]::before {{
      margin-right: auto;
    }}
    .pager {{
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 10px;
      padding: 12px 0 28px 0;
    }}
    .load-more-btn {{
      width: 100%;
      max-width: 360px;
      border: 1px solid var(--primary);
      background: var(--card);
      color: var(--primary);
      padding: 11px 16px;
      border-radius: 12px;
      font-size: 13.5px;
      font-weight: 700;
      cursor: pointer;
      box-shadow: var(--shadow);
    }}
    .load-more-btn:active {{
      transform: scale(0.98);
    }}
    .pager-info {{
      font-size: 11.5px;
      color: var(--muted);
    }}
    table.card-table tbody td[data-label="찜"]:empty {{ display: none; }}
    .cal-grid-table td {{ height: 68px; padding: 4px; }}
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
  <button class="nav-btn" data-view="koica" onclick="openView('koica', this)">코이카 발주계획</button>
  <button class="nav-btn" data-view="ext" onclick="openView('ext', this)">유관기관 공고</button>
  <button class="nav-btn" data-view="calendar" onclick="openView('calendar', this)">일정 캘린더 (찜한공고)</button>
  <button class="nav-btn" data-view="stats" onclick="openView('stats', this)">낙찰 통계</button>
  <div class="sidebar-footer" style="flex-direction:column; align-items:stretch; gap:8px;">
    <button class="nav-btn" data-view="admin" onclick="openView('admin', this)" style="margin:0; padding:10px 14px; border-radius:12px;">관리자 메뉴</button>
    <div style="display:flex; align-items:center; gap:8px;">
      {sheet_btn_sidebar}
      <button class="theme-btn" id="themeToggle" onclick="toggleTheme()" title="다크모드 전환">🌙</button>
    </div>
  </div>
</nav>
<div class="main">
  <header>
    <div class="header-left">
     <button class="menu-toggle" onclick="toggleMenu()">☰</button>
     <h1 id="pageTitle" onclick="openView('home')" title="클릭하면 홈으로 이동" style="cursor:pointer;">홈</h1>
    </div>
    <div class="header-right">
        <div class="meta">마지막 갱신: {html.escape(updated_at)} (KST)<br>갱신시간: 평일 08:13~23:43 (30분 간격) / 주말,공휴일 09:05~18:05 (1시간 간격)</div>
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
  <section id="view-calendar" class="view">
    <div class="cal-layout">
      <div class="cal-main-card">
        <div class="cal-toolbar">
          <h3 id="calMonthTitle" style="margin:0;font-size:18px;font-weight:800;"></h3>
          <div class="cal-nav">
            <button type="button" onclick="moveCalMonth(-1)">‹ 이전 달</button>
            <button type="button" onclick="goCalToday()">오늘</button>
            <button type="button" onclick="moveCalMonth(1)">다음 달 ›</button>
          </div>
        </div>
        <table class="cal-grid-table">
          <thead><tr><th class="sun">일</th><th>월</th><th>화</th><th>수</th><th>목</th><th>금</th><th class="sat">토</th></tr></thead>
          <tbody id="calGridBody"></tbody>
        </table>
      </div>
      <div class="cal-side-card">
        <div class="widget-head"><h3 id="calSideTitle">해당 월 마감 일정</h3><button class="link-btn" onclick="openViewByName('g2b', 4)">목록</button></div>
        <div id="calSideList" style="overflow-y:auto;flex:1;"></div>
      </div>
    </div>
  </section>
  <section id="view-koica" class="view">{koica_section_html}</section>
  <section id="view-ext" class="view">{ext_section_html}</section>
  <section id="view-stats" class="view">{stats_html}</section>
  <section id="view-admin" class="view">
    <div class="info-card"><h2 style="margin-top:0;">관리자 메뉴</h2><p style="margin-bottom:0;">본인 구글 / GitHub 계정 로그인 상태에서만 수정·실행 가능합니다. (진행상태는 <strong>5. 찜한공고</strong> 시트에서 변경하세요.)</p></div>
    <div class="admin-grid">
      <div class="admin-card"><h3>1. 나라장터 관리자</h3><p>시트에서 찜 체크박스, 별표 해제, 진행상태, 관심/제외키워드를 관리합니다.</p>{sheet_admin_btn}</div>
      <div class="admin-card"><h3>2. 나라장터 강제 갱신</h3><p>즉시 수동 실행합니다.</p><a class="admin-btn amber" href="{html.escape(g2b_run_url)}" target="_blank" rel="noopener">나라장터 강제 갱신</a></div>
      <div class="admin-card"><h3>3. 코이카 강제 갱신</h3><p>즉시 수동 실행합니다.</p><a class="admin-btn green" href="{html.escape(koica_run_url)}" target="_blank" rel="noopener">코이카 강제 갱신</a></div>
    </div>
  </section>
</div>

<button type="button" id="scrollTopBtn" class="scroll-top-btn" onclick="window.scrollTo({{top:0, behavior:'smooth'}})" title="맨 위로 이동">↑</button>

<div id="orgModal" class="modal-bg" onclick="if(event.target===this) closeOrgModal()">
  <div class="modal-box">
    <button class="modal-close" onclick="closeOrgModal()">×</button>
    <h3 id="orgModalTitle">기관 낙찰 이력</h3>
    <div id="orgModalBody"></div>
  </div>
</div>

<script>
  const ORG_HISTORY = {org_hist_json};
  const CAL_EVENTS = {cal_events_json};
  const TODAY_Y = {today_date.year}, TODAY_M = {today_date.month - 1}, TODAY_D = {today_date.day};
  let calYear = TODAY_Y, calMonth = TODAY_M;

  const titles = {{ home: '홈', g2b: '나라장터 공고 모니터링', calendar: '일정 캘린더', koica: '코이카 발주계획', ext: '유관기관 공고', stats: '낙찰 통계', admin: '관리자 메뉴' }};
  let currentTabIdx = 0;

  function renderCalendar() {{
    const mStr = String(calMonth + 1).padStart(2, '0');
    document.getElementById('calMonthTitle').textContent = `${{calYear}}년 ${{calMonth + 1}}월`;
    document.getElementById('calSideTitle').textContent = `${{calMonth + 1}}월 마감 일정`;
    const firstDay = new Date(calYear, calMonth, 1).getDay();
    const lastDate = new Date(calYear, calMonth + 1, 0).getDate();
    const monthPrefix = `${{calYear}}-${{mStr}}-`;
    const monthEvents = CAL_EVENTS.filter(e => e.date && e.date.startsWith(monthPrefix));
    const byDay = {{}};
    monthEvents.forEach(e => {{
      const d = parseInt(e.date.slice(8, 10), 10);
      if (!byDay[d]) byDay[d] = [];
      byDay[d].push(e);
    }});

    let html = '';
    let day = 1;
    for (let r = 0; r < 6; r++) {{
      if (day > lastDate) break;
      html += '<tr>';
      for (let c = 0; c < 7; c++) {{
        if ((r === 0 && c < firstDay) || day > lastDate) {{
          html += '<td></td>';
        }} else {{
          const isToday = (calYear === TODAY_Y && calMonth === TODAY_M && day === TODAY_D);
          const dayCls = isToday ? 'today' : (c === 0 ? 'sun' : (c === 6 ? 'sat' : ''));
          const evs = (byDay[day] || []).map(e => `<div class="cal-ev" title="${{e.title}}">[${{e.status}}] ${{e.title}}</div>`).join('');
          html += `<td><div class="cal-day-num ${{dayCls}}">${{day}}</div>${{evs}}</td>`;
          day++;
        }}
      }}
      html += '</tr>';
    }}
    document.getElementById('calGridBody').innerHTML = html;

    const sideBox = document.getElementById('calSideList');
    if (!monthEvents.length) {{
      sideBox.innerHTML = '<div class="muted" style="padding:14px 0;">이 달에 예정된 찜한공고 마감이 없습니다.</div>';
    }} else {{
      monthEvents.sort((a, b) => a.date.localeCompare(b.date));
      sideBox.innerHTML = monthEvents.map(e => `
        <div class="cal-side-item">
          <div style="font-size:11.5px;color:var(--primary);font-weight:700;">${{e.date}} · [${{e.status}}]</div>
          <div style="font-size:13px;font-weight:700;margin:2px 0;">${{e.title}}</div>
          <div class="muted">${{e.org}}</div>
        </div>
      `).join('');
    }}
  }}
  function moveCalMonth(delta) {{
    calMonth += delta;
    if (calMonth < 0) {{ calMonth = 11; calYear--; }}
    if (calMonth > 11) {{ calMonth = 0; calYear++; }}
    renderCalendar();
  }}
  function goCalToday() {{ calYear = TODAY_Y; calMonth = TODAY_M; renderCalendar(); }}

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
      document.getElementById('orgModalBody').innerHTML = '<p class="muted">누적 수집된 낙찰 이력이 없습니다.</p>';
    }} else {{
      const itemsHtml = info.details.map(d => `
        <div class="org-detail-item">
          <div><strong>${{d.company}}</strong> <span class="muted">(${{d.date}})</span></div>
          <div>${{d.title}}</div>
          <div class="muted">낙찰금액: <strong>${{d.amt}} 원</strong> · 낙찰률: <strong>${{d.rate}}</strong></div>
        </div>
      `).join('');
      const cleanPeriod = (info.period || '').split('(')[0].trim();
      document.getElementById('orgModalBody').innerHTML = `
        <div class="org-stat-box">
          <div><strong>조회 기간:</strong> 최근 1년 (${{cleanPeriod}})</div>
          <div><strong>최근 1년 낙찰 건수:</strong> ${{info.count}}건</div>
          <div><strong>평균 낙찰률:</strong> ${{info.avg_rate ? info.avg_rate + '%' : '알수없음'}} <span class="muted">(예정가격 대비 실제 낙찰금액 비율)</span></div>
        </div>
        <div style="font-weight:700;font-size:13.5px;margin-bottom:6px;">낙찰 상세 내역 (${{info.details.length}}건)</div>
        <div style="max-height:46vh; overflow-y:auto; padding-right:6px;">${{itemsHtml || '<div class="muted">알수없음</div>'}}</div>
      `;
    }}
    document.getElementById('orgModal').classList.add('open');
  }}
  function closeOrgModal() {{ document.getElementById('orgModal').classList.remove('open'); }}

  function shareNotice(btn) {{
    const title = btn.getAttribute('data-title') || '';
    const cat = btn.getAttribute('data-cat') || '-';
    const org = btn.getAttribute('data-org') || '-';
    const amt = btn.getAttribute('data-amt') || '알수없음';
    const dt = btn.getAttribute('data-dt') || '-';
    const url = (btn.getAttribute('data-url') || 'https://www.g2b.go.kr').replace(/\/$/, '');
    const text = `[ ${{title}} ]\n- 사업분야: ${{cat}}\n- 수요기관: ${{org}}\n- 배정예산: ${{amt}}\n- 마감/일정: ${{dt}}\n- 링크: ${{url}}`;
    if (navigator.share) {{
      navigator.share({{ title: title, text: text }}).catch(() => {{}});
    }} else {{
      navigator.clipboard.writeText(text).then(() => {{
        const orig = btn.textContent;
        btn.textContent = '복사됨';
        setTimeout(() => {{ btn.textContent = orig; }}, 1200);
      }});
    }}
  }}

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
    if (name === 'calendar') renderCalendar();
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
    renderCalendar();
  }});

  // ==========================================
  // 모바일/태블릿: ↓ 이어보기 + ↑ 맨 위로
  // ==========================================
  const PAGE_SIZE = 10;
  let rangeStartPage = 1;
  let rangeEndPage = 1;

  function applyFilter(resetPage = true) {{
    if (resetPage) {{
      rangeStartPage = 1;
      rangeEndPage = 1;
    }}
    const q = document.getElementById('searchBox').value.trim().toLowerCase();
    const cat = document.getElementById('catFilter').value;
    const minAmt = parseFloat(document.getElementById('amtFilter').value || '0');
    const panel = document.querySelector('#view-g2b .panel.active');
    if (!panel) return;

    const allRows = Array.from(panel.querySelectorAll('tbody tr'));
    const matchedRows = [];
    allRows.forEach(tr => {{
      const txt = tr.innerText.toLowerCase();
      const rowCat = tr.getAttribute('data-cat') || '';
      const rowAmt = parseFloat(tr.getAttribute('data-amt') || '0');
      const ok = (!q || txt.includes(q)) && (!cat || rowCat === cat) && (minAmt === 0 || rowAmt >= minAmt);
      if (ok) {{
        matchedRows.push(tr);
      }} else {{
        tr.style.display = 'none';
      }}
    }});

    const isMobile = window.innerWidth <= 1024;
    let pager = panel.querySelector('.pager');

    if (!isMobile) {{
      matchedRows.forEach(tr => tr.style.display = '');
      if (pager) pager.style.display = 'none';
      return;
    }}

    const totalPages = Math.max(1, Math.ceil(matchedRows.length / PAGE_SIZE));
    if (rangeStartPage > totalPages) rangeStartPage = totalPages;
    if (rangeStartPage < 1) rangeStartPage = 1;
    if (rangeEndPage > totalPages) rangeEndPage = totalPages;
    if (rangeEndPage < rangeStartPage) rangeEndPage = rangeStartPage;

    const startIdx = (rangeStartPage - 1) * PAGE_SIZE;
    const endIdx = rangeEndPage * PAGE_SIZE;
    matchedRows.forEach((tr, i) => {{
      tr.style.display = (i >= startIdx && i < endIdx) ? '' : 'none';
    }});

    if (!pager) {{
      pager = document.createElement('div');
      pager.className = 'pager';
      panel.appendChild(pager);
    }}

    const remainCnt = Math.max(0, matchedRows.length - endIdx);
    const loadMoreHtml = remainCnt > 0
      ? `<button type="button" class="load-more-btn" onclick="loadMoreItems()">↓ 더 보기 (${{Math.min(PAGE_SIZE, remainCnt)}}건 추가 · 남은 ${{remainCnt}}건)</button>`
      : '';

    const shownFrom = matchedRows.length ? startIdx + 1 : 0;
    const shownTo = Math.min(endIdx, matchedRows.length);
    pager.style.display = 'flex';
    pager.innerHTML = `
      ${{loadMoreHtml}}
      <div class="pager-info">${{shownFrom}}–${{shownTo}} / 총 ${{matchedRows.length}}건</div>
    `;
  }}

  function loadMoreItems() {{
    rangeEndPage += 1;
    applyFilter(false);
  }}

  function updateScrollTopBtn() {{
    const btn = document.getElementById('scrollTopBtn');
    if (!btn) return;
    if (window.scrollY > 360) {{
      btn.classList.add('show');
    }} else {{
      btn.classList.remove('show');
    }}
  }}
  window.addEventListener('scroll', updateScrollTopBtn, {{ passive: true }});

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
  function syncHeaderOffset() {{
    const hd = document.querySelector('header');
    if (!hd) return;
    document.documentElement.style.setProperty('--header-h', hd.offsetHeight + 'px');
  }}
  window.addEventListener('DOMContentLoaded', syncHeaderOffset);
  window.addEventListener('resize', syncHeaderOffset);
</script>
</body>
</html>'''
    with open("index.html", "w", encoding="utf-8") as f:
        f.write(page)
    print("   -> 통합 대시보드 index.html 생성 완료")


# ==========================================
# 실행 시작
# ==========================================
print("0. 구글 시트 연결 및 관심/제외키워드/찜 양방향 동기화 중...")
sh = connect_gsheet()
prev_tracking_map = load_prev_tracking_stages(sh)
watch_keywords = load_and_style_watch_keywords(sh)
exclude_keywords = load_and_style_exclude_keywords(sh)
df_favorites, fav_keys, fav_title_keys = load_and_sync_favorites_gsheet(sh)

print("1. 나라장터 API 수집 중 (동시 4개, 타임아웃 30초, 최대 3회 재시도)...")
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
}

results_map = {}
with ThreadPoolExecutor(max_workers=2) as executor:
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


def fetch_awards_1year(base_url, api_path, category_name):
    items_all = []
    cur_end = today
    while cur_end.date() > award_cutoff_date:
        cur_start = max(
            cur_end - datetime.timedelta(days=29),
            datetime.datetime(award_cutoff_date.year, award_cutoff_date.month, award_cutoff_date.day, 0, 0, tzinfo=KST),
        )
        ep = {
            "inqryBgnDt": cur_start.strftime("%Y%m%d0000"),
            "inqryEndDt": cur_end.strftime("%Y%m%d2359"),
        }
        items_all.extend(fetch_g2b_api(base_url, api_path, category_name, extra_params=ep, max_pages=10))
        cur_end = cur_start - datetime.timedelta(days=1)
    return items_all


print("   -> 낙찰결과 최근 1년치(30일 단위 분할) 수집 중...")
award_tasks = [
    (scs_base, "getScsbidListSttusThng", "물품"),
    (scs_base, "getScsbidListSttusServc", "용역"),
    (scs_base, "getScsbidListSttusFrgcpt", "외자"),
]
raw_awards = []
with ThreadPoolExecutor(max_workers=2) as executor:
    futs = [executor.submit(fetch_awards_1year, *args) for args in award_tasks]
    for fut in as_completed(futs):
        try:
            raw_awards.extend(fut.result())
        except Exception as e:
            print(f"   -> 낙찰결과 1년치 수집 중 오류: {e}")

print("2. 타겟 사업 분류 중...")
filtered_plans = [p for p in raw_plans if match_keywords(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""), p.get("orderInsttNm", "") or p.get("dminsttNm", ""), exclude_keywords)]
filtered_prespec = [p for p in raw_prespec if match_keywords(p.get("bizNm", "") or p.get("prdctClsfcNoNm", ""), p.get("orderInsttNm", ""), exclude_keywords)]
filtered_bids = [b for b in raw_bids if match_keywords(b.get("bidNtceNm", ""), b.get("ntceInsttNm", "") or b.get("dminsttNm", ""), exclude_keywords)]

plan_texts = [f"{p.get('bizNm', '') or p.get('prdctClsfcNoNm', '')} (기관: {p.get('orderInsttNm', '') or p.get('dminsttNm', '')})" for p in filtered_plans]
pre_texts = [f"{p.get('bizNm', '') or p.get('prdctClsfcNoNm', '')} (기관: {p.get('orderInsttNm', '')})" for p in filtered_prespec]
bid_texts = [f"{b.get('bidNtceNm', '')} (기관: {b.get('ntceInsttNm', '') or b.get('dminsttNm', '')})" for b in filtered_bids]

populate_ai_cache_parallel(plan_texts + pre_texts + bid_texts)

plan_results = []
for p, txt in zip(filtered_plans, plan_texts):
    title = p.get("bizNm", "") or p.get("prdctClsfcNoNm", "")
    org = p.get("orderInsttNm", "") or p.get("dminsttNm", "")
    info = ai_cache.get(txt) or fallback_classify(title, org, exclude_keywords)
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
    info = ai_cache.get(txt) or fallback_classify(title, org, exclude_keywords)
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
    info = ai_cache.get(txt) or fallback_classify(title, org, exclude_keywords)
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
                "전환여부": "",
                "예산변화": "",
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
                "전환여부": "",
                "예산변화": "",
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
                "전환여부": "",
                "예산변화": "",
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
            prev_amt = parse_num_safe(prev.get("예산/추정가격", 0))
            cur_amt = parse_num_safe(item.get("예산/추정가격", 0))
            if prev_amt > 0 and cur_amt > 0 and abs(cur_amt - prev_amt) >= 10000:
                diff = cur_amt - prev_amt
                item["예산변화"] = f"증가 +{format_amt_kr(diff)}" if diff > 0 else f"감소 -{format_amt_kr(abs(diff))}"
            dedup_track[t_key] = item

tracking_results = list(dedup_track.values()) + no_title_track
for item in tracking_results:
    tk = norm_title_key(item.get("사업명", ""))
    prev_info = prev_tracking_map.get(tk)
    if prev_info:
        cur_st = item.get("현재단계", "")
        if stage_rank(cur_st) > stage_rank(prev_info.get("stage", "")):
            item["전환여부"] = f"{cur_st} 전환"
        if not item.get("예산변화") and prev_info.get("amt", 0) > 0:
            cur_amt = parse_num_safe(item.get("예산/추정가격", 0))
            diff = cur_amt - prev_info["amt"]
            if cur_amt > 0 and abs(diff) >= 10000:
                item["예산변화"] = f"증가 +{format_amt_kr(diff)}" if diff > 0 else f"감소 -{format_amt_kr(abs(diff))}"

stage_order = {"본규격": 0, "사전규격": 1, "발주계획": 2}
tracking_results.sort(key=lambda x: x.get("등록일시", ""), reverse=True)
tracking_results.sort(key=lambda x: stage_order.get(x.get("현재단계", ""), 9))

# 6. 낙찰결과 누적 DB화 (최근 365일 보관)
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
    elif match_keywords(title, org, exclude_keywords):
        match_source = "키워드"
    else:
        continue

    info = fallback_classify(title, org, exclude_keywords)
    if match_source == "키워드" and info.get("사업분야") == "제외":
        continue

    raw_suc_amt = str(a.get("sucsfbidAmt", "")).replace(",", "").strip()
    raw_base_amt = str(a.get("bssamt", "") or a.get("presmptPrce", "")).replace(",", "").strip()
    open_dt = str(a.get("rlOpengDt", "") or a.get("opengDt", "") or a.get("fnlSucsfDate", "")).strip()

    d_open = parse_date_safe(open_dt)
    if d_open is not None and d_open < award_cutoff_date:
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

df_old_awards = load_existing_sheet_df(sh, "6. 낙찰결과")
df_new_awards = pd.DataFrame(new_awards) if new_awards else pd.DataFrame()
if not df_old_awards.empty and not df_new_awards.empty:
    df_awards = pd.concat([df_old_awards, df_new_awards], ignore_index=True)
elif not df_new_awards.empty:
    df_awards = df_new_awards
else:
    df_awards = df_old_awards

if not df_awards.empty and "공고번호" in df_awards.columns:
    df_awards = df_awards.drop_duplicates(subset=["공고번호"], keep="last")
    if "개찰일시" in df_awards.columns:
        df_awards["_tmp_dt"] = df_awards["개찰일시"].apply(parse_date_safe)
        df_awards = df_awards[df_awards["_tmp_dt"].apply(lambda d: d is None or d >= award_cutoff_date)].copy()
        df_awards = df_awards.drop(columns=["_tmp_dt"]).sort_values(by="개찰일시", ascending=False)

print("3. 구글 시트(1~6번 + 관심/제외키워드) 업데이트 및 정렬 중...")

TRACK_COLS = ["매칭키워드", "현재단계", "전환여부", "예산변화", "업무구분", "공고/등록번호", "사업명", "발주/수요기관", "예산/추정가격", "등록일시", "마감일시", "바로가기링크"]
FAV_COLS = ["찜", "진행상태", "사업분야", "세부분류", "업무구분", "공고/등록번호", "사업명", "핵심키워드", "발주/수요기관", "담당자", "예산/추정가격", "등록일시", "마감/발주시기", "규격서링크1", "규격서링크2", "규격서링크3", "찜한일시", "원본시트", "링크"]

df_plan_out = pd.DataFrame(plan_results) if plan_results else pd.DataFrame()
df_pre_out = pd.DataFrame(prespec_results) if prespec_results else pd.DataFrame()
df_bid_out = pd.DataFrame(bid_results) if bid_results else pd.DataFrame()
df_track_out = pd.DataFrame(tracking_results) if tracking_results else pd.DataFrame(columns=TRACK_COLS)

df_favorites = refresh_favorite_details(df_favorites, (
    ("1. 발주계획", plan_results), ("2. 사전규격", prespec_results), ("3. 본규격", bid_results),
))

if not df_favorites.empty:
    df_fav_out = df_favorites.drop(columns=["고유키"], errors="ignore")
    for c in FAV_COLS:
        if c not in df_fav_out.columns:
            df_fav_out[c] = ""
    df_fav_out = df_fav_out[FAV_COLS].fillna("")
else:
    df_fav_out = pd.DataFrame(columns=FAV_COLS)

if plan_results:
    write_and_style_sheet(sh, "1. 발주계획", df_plan_out, use_checkbox=True)
else:
    print("   -> [안전장치] 1. 발주계획 0건 수집되어 기존 시트 데이터를 유지합니다.")
    df_plan_out = load_existing_sheet_df(sh, "1. 발주계획")

if prespec_results:
    write_and_style_sheet(sh, "2. 사전규격", df_pre_out, use_checkbox=True)
else:
    print("   -> [안전장치] 2. 사전규격 0건 수집되어 기존 시트 데이터를 유지합니다.")
    df_pre_out = load_existing_sheet_df(sh, "2. 사전규격")

if bid_results:
    write_and_style_sheet(sh, "3. 본규격", df_bid_out, use_checkbox=True)
else:
    print("   -> [안전장치] 3. 본규격 0건 수집되어 기존 시트 데이터를 유지합니다.")
    df_bid_out = load_existing_sheet_df(sh, "3. 본규격")

if tracking_results:
    write_and_style_sheet(sh, "4. 관심키워드 사업", df_track_out, min_rows=30)
else:
    print("   -> [안전장치] 4. 관심키워드 사업 0건 수집되어 기존 시트 데이터를 유지합니다.")
    df_track_out = load_existing_sheet_df(sh, "4. 관심키워드 사업")

write_and_style_sheet(sh, "5. 찜한공고", df_fav_out, min_rows=30, status_dropdown=True)

if not df_awards.empty:
    write_and_style_sheet(sh, "6. 낙찰결과", df_awards)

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
    watch_keywords,
    exclude_keywords,
    df_koica,
    koica_links,
    df_ext,
    ext_links,
)

print(f"\n전체 완료! 총 소요시간: {time.time() - t_start_all:.1f}초")
