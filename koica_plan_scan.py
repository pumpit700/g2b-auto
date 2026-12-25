import os
import re
import glob
import time
import shutil
import warnings
import requests
import urllib.parse
import datetime
import pandas as pd
from openpyxl.styles import Font
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

warnings.filterwarnings("ignore", category=UserWarning)
warnings.filterwarnings("ignore", category=FutureWarning)

# GitHub Secrets에서 자동 로드
DATA_GO_KR_KEY = os.environ.get("DATA_GO_KR_KEY", "")
G2B_LOOKBACK_DAYS = 30

TARGET_URL = "https://nebid.koica.go.kr/oep/orpl/orderPlanList.do"
KEYWORDS = ["기자재", "구축"]
EXCLUDE_KEYWORDS = []

TARGET_YEAR = "2027"
KST = datetime.timezone(datetime.timedelta(hours=9))
now = datetime.datetime.now(KST)
OUTPUT_FILE = "koica_plan.xlsx"

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(SCRIPT_DIR, "_koica_temp")
os.makedirs(DOWNLOAD_DIR, exist_ok=True)


def extract_search_keyword(title: str) -> str:
    t = re.sub(r"\([^)]*\)", " ", str(title))
    t = re.sub(r"\[[^\]]*\]", " ", t)
    for noise in ["기자재 공급", "기자재 조달", "기자재", "구축 사업", "구축사업", "구축", "용역", "물품", "설치", "PC", "PMC"]:
        if noise in t:
            t = t.split(noise)[0]
    t = re.sub(r"\s+", " ", t).strip()
    words = t.split()
    if len(words) > 6:
        t = " ".join(words[:6])
    return t if t else str(title).strip()


def make_oda_lib_url(title: str) -> str:
    kw = extract_search_keyword(title)
    return f"https://lib.koica.go.kr/searchTotal/result?st=KWRD&si=TOTAL&q={urllib.parse.quote_plus(kw)}"


def make_pmc_search_url(title: str) -> str:
    kw = extract_search_keyword(title)
    return f"https://www.google.com/search?q={urllib.parse.quote_plus(f'KOICA {kw} PMC')}"


def tokenize_for_match(text: str) -> set:
    t = re.sub(r"[^\w\s]", " ", str(text).upper())
    stopwords = {
        "사업", "용역", "물품", "공사", "조달", "공급", "설치", "구매", "계약",
        "구축", "기자재", "위한", "대한", "통한", "지원", "강화", "개선", "역량",
        "KOICA", "한국국제협력단", "PMC", "PC", "2025", "2026", "2027", "2028", "1차", "2차", "3차"
    }
    return {w for w in t.split() if len(w) >= 2 and w not in stopwords}


def fetch_g2b_koica_bids() -> list:
    if not DATA_GO_KR_KEY:
        return []
    bid_base = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService02"
    end_dt = now.strftime("%Y%m%d2359")
    start_dt = (now - datetime.timedelta(days=G2B_LOOKBACK_DAYS)).strftime("%Y%m%d0000")
    paths = [
        ("getBidPblancListInfoThng02", "물품"),
        ("getBidPblancListInfoServc02", "용역"),
        ("getBidPblancListInfoFrgcpt02", "외자"),
    ]
    koica_bids = []
    for api_path, category in paths:
        url = f"{bid_base}/{api_path}"
        params = {
            "serviceKey": requests.utils.unquote(DATA_GO_KR_KEY),
            "numOfRows": "999",
            "pageNo": "1",
            "inqryDiv": "1",
            "inqryBgnDt": start_dt,
            "inqryEndDt": end_dt,
            "type": "json"
        }
        try:
            res = requests.get(url, params=params, timeout=20)
            data = res.json()
            if data.get("response", {}).get("header", {}).get("resultCode") != "00":
                continue
            items = data.get("response", {}).get("body", {}).get("items", [])
            if isinstance(items, dict):
                items = [items]
            for item in items:
                ntce_org = str(item.get("ntceInsttNm", ""))
                dm_org = str(item.get("dminsttNm", ""))
                title = str(item.get("bidNtceNm", ""))
                if any(k in f"{ntce_org} {dm_org} {title}".upper() for k in ["한국국제협력단", "KOICA", "코이카"]):
                    koica_bids.append({
                        "title": title,
                        "url": str(item.get("bidNtceUrl", "")).strip(),
                        "date": str(item.get("bidNtceDt", "")).strip(),
                        "tokens": tokenize_for_match(title)
                    })
        except Exception as e:
            print(f"[나라장터 {category} 조회 안내]: {e}")
    return koica_bids


def match_g2b_bid(plan_title: str, country: str, g2b_bids: list):
    if not g2b_bids:
        return "대기중", ""
    plan_tokens = tokenize_for_match(plan_title)
    country_clean = str(country).strip().upper()
    if not plan_tokens:
        return "대기중", ""
    best_match, best_score = None, 0.0
    for bid in g2b_bids:
        if not bid["tokens"]:
            continue
        if country_clean and country_clean not in ["국내", "해당없음", "다국가", "NAN"]:
            if country_clean not in bid["title"].upper():
                continue
        overlap = len(plan_tokens & bid["tokens"])
        score = overlap / max(1, min(len(plan_tokens), len(bid["tokens"])))
        if overlap >= 2 and score >= 0.45 and score > best_score:
            best_score, best_match = score, bid
    if best_match and best_match["url"]:
        return "★공고게시됨★", best_match["url"]
    return "대기중", ""


def save_styled_excel(df: pd.DataFrame, filepath: str, sheet_name: str = "KOICA_발주계획"):
    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]
        link_font = Font(name="맑은 고딕", size=9, color="0563C1", underline="single")
        headers = {col_idx: str(ws.cell(row=1, column=col_idx).value or "") for col_idx in range(1, ws.max_column + 1)}
        for row_idx in range(2, ws.max_row + 1):
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                col_name = headers[col_idx]
                if "ODA도서관" in col_name and isinstance(cell.value, str) and cell.value.startswith("http"):
                    cell.hyperlink = cell.value
                    cell.value = "ODA 도서관 검색"
                    cell.font = link_font
                elif "나라장터링크" in col_name and isinstance(cell.value, str) and cell.value.startswith("http"):
                    cell.hyperlink = cell.value
                    cell.value = "공고 바로가기"
                    cell.font = link_font
                elif "PMC검색링크" in col_name and isinstance(cell.value, str) and cell.value.startswith("http"):
                    cell.hyperlink = cell.value
                    cell.value = "PMC 검색"
                    cell.font = link_font


def download_koica_excel() -> str:
    for f in glob.glob(os.path.join(DOWNLOAD_DIR, "*")):
        try:
            os.remove(f)
        except Exception:
            pass

    options = webdriver.ChromeOptions()
    prefs = {
        "download.default_directory": DOWNLOAD_DIR,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }
    options.add_experimental_option("prefs", prefs)
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,900")
    options.add_argument("--lang=ko-KR")
    options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.page_load_strategy = "eager"

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    driver.set_page_load_timeout(60)

    downloaded_file = ""
    try:
        print(f"접속 시도: {TARGET_URL}")
        try:
            driver.get(TARGET_URL)
        except Exception as e:
            print(f"페이지 로드 지연/예외: {e}")

        time.sleep(3)
        print("접속 제목:", repr(driver.title))
        print("현재 URL:", driver.current_url)

        WebDriverWait(driver, 60).until(EC.presence_of_element_located((By.TAG_NAME, "select")))
        time.sleep(2)

        selects = driver.find_elements(By.TAG_NAME, "select")
        year_selects, month_selects = [], []
        for sel in selects:
            option_texts = [o.text.strip() for o in sel.find_elements(By.TAG_NAME, "option")]
            if TARGET_YEAR in option_texts:
                year_selects.append(sel)
            elif "01" in option_texts and "12" in option_texts:
                month_selects.append(sel)

        for y_sel in year_selects:
            try:
                Select(y_sel).select_by_visible_text(TARGET_YEAR)
            except Exception:
                pass
        if len(month_selects) >= 2:
            try:
                Select(month_selects[0]).select_by_visible_text("01")
                Select(month_selects[1]).select_by_visible_text("12")
            except Exception:
                pass

        for btn in driver.find_elements(By.XPATH, "//button[contains(., '조회')] | //a[contains(., '조회')] | //input[@value='조회']"):
            if btn.is_displayed():
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(3)
                break

        for btn in driver.find_elements(By.XPATH, "//button[contains(., '엑셀다운로드') or contains(., '엑셀')] | //a[contains(., '엑셀다운로드') or contains(., '엑셀')] | //input[contains(@value, '엑셀')]"):
            if btn.is_displayed():
                driver.execute_script("arguments[0].click();", btn)
                break

        for _ in range(30):
            files = [f for f in glob.glob(os.path.join(DOWNLOAD_DIR, "*")) if not f.endswith(".crdownload") and not f.endswith(".tmp")]
            if files:
                downloaded_file = files[0]
                break
            time.sleep(1)
    finally:
        driver.quit()

    return downloaded_file


def read_downloaded_excel(filepath: str) -> pd.DataFrame:
    for fn in (lambda: pd.read_excel(filepath, engine="xlrd"), lambda: pd.read_excel(filepath, engine="openpyxl")):
        try:
            return fn()
        except Exception:
            pass
    for enc in ["utf-8", "cp949", "euc-kr"]:
        try:
            tables = pd.read_html(filepath, encoding=enc)
            if tables:
                return tables[0]
        except Exception:
            pass
    raise RuntimeError(f"내려받은 파일({filepath})을 읽을 수 없습니다.")


if __name__ == "__main__":
    try:
        raw_file = download_koica_excel()
        if not raw_file:
            raise RuntimeError("KOICA 엑셀 파일 다운로드 실패")

        df_raw = read_downloaded_excel(raw_file)
        title_col = next((c for c in df_raw.columns if any(k in str(c) for k in ["발주명", "발주계획명", "사업명"])), None)
        ym_col = next((c for c in df_raw.columns if any(k in str(c) for k in ["발주예정", "시기"])), None)
        amt_col = next((c for c in df_raw.columns if any(k in str(c) for k in ["입찰한도액", "한도액", "예산"])), None)
        scope_col = next((c for c in df_raw.columns if "입찰범위" in str(c)), None)
        bid_type_col = next((c for c in df_raw.columns if "입찰구분" in str(c)), None)
        country_col = next((c for c in df_raw.columns if "수원국" in str(c)), None)

        df = df_raw.copy()
        if ym_col:
            df = df[df[ym_col].astype(str).str.contains(TARGET_YEAR, na=False)]
        df = df[df[title_col].astype(str).str.contains("|".join(KEYWORDS), na=False)]
        if EXCLUDE_KEYWORDS:
            df = df[~df[title_col].astype(str).str.contains("|".join(EXCLUDE_KEYWORDS), na=False)]
        if amt_col:
            df[amt_col] = pd.to_numeric(df[amt_col].astype(str).str.replace(",", "").str.strip(), errors="coerce").fillna(df[amt_col])
        if ym_col:
            df = df.sort_values(by=ym_col, ascending=True).reset_index(drop=True)

        g2b_bids = fetch_g2b_koica_bids()
        statuses, links = [], []
        for _, row in df.iterrows():
            st, lk = match_g2b_bid(row[title_col], row[country_col] if country_col else "", g2b_bids)
            statuses.append(st)
            links.append(lk)

        df["나라장터상태"] = statuses
        df["나라장터링크"] = links
        df["ODA도서관링크"] = df[title_col].astype(str).apply(make_oda_lib_url)
        df["PMC검색링크"] = df[title_col].astype(str).apply(make_pmc_search_url)

        drop_cols = [c for c in ["사업담당부서", "분야"] if c in df.columns]
        if drop_cols:
            df = df.drop(columns=drop_cols)

        other_cols = [c for c in df.columns if c not in [bid_type_col, "ODA도서관링크", scope_col, "나라장터상태", "나라장터링크", "PMC검색링크"]]
        final_cols = []
        for c in other_cols:
            if country_col and c == country_col and bid_type_col:
                final_cols.append(bid_type_col)
            final_cols.append(c)
            if ym_col and c == ym_col and scope_col and scope_col in df.columns:
                final_cols.append(scope_col)
        if bid_type_col and bid_type_col not in final_cols:
            final_cols.insert(0, bid_type_col)
        if scope_col and scope_col in df.columns and scope_col not in final_cols:
            final_cols.append(scope_col)
        final_cols.extend(["나라장터상태", "나라장터링크", "ODA도서관링크", "PMC검색링크"])

        df = df[final_cols]
        save_styled_excel(df, OUTPUT_FILE)
        print(f"완료: {OUTPUT_FILE} ({len(df)}건)")
    finally:
        if os.path.exists(DOWNLOAD_DIR):
            shutil.rmtree(DOWNLOAD_DIR, ignore_errors=True)
