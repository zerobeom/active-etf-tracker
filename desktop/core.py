"""
Active ETF Tracker (PC 프로그램) — 엑셀 읽기 · 저장 · 변동 계산 · 수익률 계산.

사용자가 운용사 사이트에서 직접 받은 구성종목 엑셀을 읽어서, 기존 웹사이트와 같은 구조의
JSON 파일(data/{slug}/snapshots/YYYY-MM-DD.json 등)로 PC 안에 저장한다.
"""
import io
import json
import re
import shutil
import threading
import zipfile
from datetime import datetime, date, timedelta
from pathlib import Path

# ── 저장 위치 ─────────────────────────────────────────────────────────────
# exe가 있는 폴더(예: D:\재테크\Active ETF Tracker)를 기준으로
#   ETF 구성종목 데이터\{ETF별 폴더}\*.xls   ← 사용자가 받은 엑셀 원본
#   프로그램 데이터\data\...                 ← 프로그램이 만드는 기록(JSON)
#   프로그램 데이터\backup\...               ← 백업 zip
import os
import sys


def _base_dir() -> Path:
    if os.environ.get("ACTIVE_ETF_HOME"):
        return Path(os.environ["ACTIVE_ETF_HOME"])
    if getattr(sys, "frozen", False):              # exe로 실행 중
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent         # 파이썬으로 직접 실행(개발용)


BASE_DIR = _base_dir()
SOURCE_DIR = BASE_DIR / "ETF 구성종목 데이터"
APP_DIR = BASE_DIR / "프로그램 데이터"
DATA = APP_DIR / "data"
BACKUP_DIR = APP_DIR / "backup"
TICKER_MAP_FILE = DATA / "us_ticker_map.json"   # 직접 입력한 미국 종목명 -> 티커
IMPORTED_FILE = APP_DIR / "imported_files.json"  # 이미 읽은 엑셀 목록
OLD_APP_DIR = Path.home() / "Documents" / "ActiveETF"   # v1.0.0 저장 위치(있으면 옮겨옴)
EXCEL_EXT = (".xls", ".xlsx", ".htm", ".html")

GITHUB_ZIPS = [
    "https://codeload.github.com/zerobeom/active-etf-tracker/zip/refs/heads/main",
    "https://github.com/zerobeom/active-etf-tracker/archive/refs/heads/main.zip",
]

# ── 추적 ETF 6종 ─────────────────────────────────────────────────────────
# match: 파일명/파일 내용에서 이 ETF를 알아보는 단서
# kind : 엑셀 형식(samsung / sol / time / tiger / rise)
ETFS = [
    {"slug": "us-nasdaq", "site": "https://www.samsungactive.co.kr/excel_pdf.do?fId=2ETFQ1&gijunYMD=20261218", "excel": "https://www.samsungactive.co.kr/excel_pdf.do?fId=2ETFQ1&gijunYMD={ymd}", "save_as": "KoAct_미국나스닥성장기업액티브_{ymd}.xls",
     "folder": "KoAct미국나스닥성장기업액티브", "kind": "samsung", "ticker": "0015B0", "fid": "2ETFQ1",
     "name": "KoAct 미국나스닥성장기업액티브", "issuer": "삼성액티브자산운용",
     "start": "2025-02-25", "region": "US", "provider": "samsung", "usd_price": True,
     "match": ["나스닥성장", "미국나스닥성장기업"],
     "benchmarks": [
         {"k": "b1", "label": "나스닥종합", "sym": ["IXIC", "YAHOO:^IXIC"]},
         {"k": "b2", "label": "나스닥100", "sym": ["YAHOO:^NDX", "NDX"]},
     ]},
    {"slug": "sol-nexttech", "site": "https://www.soletf.co.kr/ko/fund/etf/211099?tabIndex=3#none", "excel": None, "save_as": None,
     "folder": "SOL 미국넥스트테크TOP10액티브", "kind": "sol", "ticker": "0118S0", "fid": "211099",
     "name": "SOL 미국넥스트테크TOP10액티브", "issuer": "신한자산운용",
     "start": "2025-10-28", "region": "US", "provider": "sol", "usd_price": True,
     "match": ["넥스트테크", "NEXTTECH"],
     "benchmarks": [
         {"k": "b1", "label": "나스닥종합", "sym": ["IXIC", "YAHOO:^IXIC"]},
         {"k": "b2", "label": "나스닥100", "sym": ["YAHOO:^NDX", "NDX"]},
     ]},
    {"slug": "time-sp500", "site": "https://timeetf.co.kr/m11_view.php?idx=5", "excel": "https://timeetf.co.kr/pdf_excel.php?idx=5&cate=&pdfDate={iso}", "save_as": "TIME_미국SP500액티브_{ymd}.xlsx",
     "folder": "TIME 미국S&P500액티브", "kind": "time", "ticker": "426020", "fid": "5",
     "name": "TIME 미국S&P500액티브", "issuer": "타임폴리오자산운용",
     "start": "2022-05-11", "region": "US", "provider": "time", "usd_price": True,
     "match": ["S&P500", "SP500", "S&P 500", "S＆P500"],
     "benchmarks": [
         {"k": "b1", "label": "S&P500", "sym": ["US500", "YAHOO:^GSPC"]},
     ]},
    {"slug": "tiger-koreatech", "site": "https://investments.miraeasset.com/tigeretf/ko/product/search/detail/index.do?ksdFund=KR7471780007", "excel": None, "save_as": None,
     "folder": "TIGER 코리아테크액티브", "kind": "tiger", "ticker": "471780", "fid": "KR7471780007",
     "name": "TIGER 코리아테크액티브", "issuer": "미래에셋자산운용",
     "start": "2023-11-28", "region": "KR", "provider": "tiger",
     "match": ["코리아테크", "TIGER", "미래에셋"],
     "benchmarks": [{"k": "b1", "label": "코스피", "sym": ["KS11", "KOSPI"]}]},
    {"slug": "rise-strategy", "site": "https://www.riseetf.co.kr/prod/finderDetail/44K0", "excel": None, "save_as": None,
     "folder": "RISE 코리아전략산업액티브", "kind": "rise", "ticker": "0151P0", "fid": "KR70151P0002",
     "name": "RISE 코리아전략산업액티브", "issuer": "KB자산운용",
     "start": "2026-01-20", "region": "KR", "provider": "rise",
     "match": ["전략산업", "44K0", "RISE"],
     "benchmarks": [{"k": "b1", "label": "코스피", "sym": ["KS11", "KOSPI"]}]},
    {"slug": "kr-valueup", "site": "https://www.samsungactive.co.kr/excel_pdf.do?fId=2ETFP3&gijunYMD=20261218", "excel": "https://www.samsungactive.co.kr/excel_pdf.do?fId=2ETFP3&gijunYMD={ymd}", "save_as": "KoAct_코리아밸류업액티브_{ymd}.xls",
     "folder": "KoAct코리아밸류업액티브", "kind": "samsung", "ticker": "495230", "fid": "2ETFP3",
     "name": "KoAct 코리아밸류업액티브", "issuer": "삼성액티브자산운용",
     "start": "2024-11-04", "region": "KR", "provider": "samsung",
     "match": ["밸류업", "VALUEUP"],
     "benchmarks": [{"k": "b1", "label": "코스피", "sym": ["KS11", "KOSPI"]}]},
]
BY_SLUG = {e["slug"]: e for e in ETFS}

# SOL 미국 종목명 -> 티커 (기존 수집 스크립트의 매핑 그대로)
SOL_US_TICKERS = {
    "Sandisk Corp/DE": "SNDK", "Planet Labs PBC": "PL", "Bloom Energy Corp": "BE",
    "Rocket Lab Corp": "RKLB", "Viasat Inc": "VSAT", "IonQ Inc": "IONQ",
    "D-Wave Quantum Inc": "QBTS", "Oklo Inc": "OKLO", "TTM Technologies Inc": "TTMI",
    "Lumentum Holdings Inc": "LITE", "Cloudflare Inc": "NET", "Vertiv Holdings Co": "VRT",
    "Cogent Biosciences Inc": "COGT", "Vicor Corp": "VICR", "Ondas Inc": "ONDS",
    "Intuitive Machines Inc": "LUNR", "USA Rare Earth Inc": "USAR", "CoreWeave Inc": "CRWV",
    "TARGA RESOURCES CORP": "TRGP", "Aehr Test Systems": "AEHR", "Roundhill Memory ETF": "DRAM",
    "Rocket Lab USA Inc": "RKLB", "Crowdstrike Holdings Inc": "CRWD",
    "DELL TECHNOLOGIES - C": "DELL", "LAM RESEARCH CORP": "LRCX",
    "Navitas Semiconductor Corp": "NVTS", "Nokia Oyj": "NOK", "STMicroelectronics NV": "STM",
    "Coherent Corp": "COHR", "GE Vernova Inc": "GEV",
    "Space Exploration Technologies Corp": "SPCX", "Marvell Technology Inc": "MRVL",
    "Micron Technology Inc": "MU",
}

_lock = threading.Lock()

import logging
logging.getLogger("yfinance").setLevel(logging.CRITICAL)   # 검은 창에 경고가 너무 많이 찍히지 않게


# ── 작은 도구들 ───────────────────────────────────────────────────────────
def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def to_num(v):
    if v is None:
        return None
    s = str(v).replace(",", "").replace("%", "").strip()
    if s in ("", "-", "nan", "None", "NaN"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def clean(v):
    s = "" if v is None else str(v).strip()
    return "" if s.lower() in ("nan", "none") else s


def clean_ticker(code: str) -> str:
    """'MU US Equity' -> 'MU'. 현금/특수코드는 빈 문자열."""
    code = clean(code)
    if not code or code.upper().startswith(("CASH", "KRD", "KRW")):
        return ""
    return code.split()[0]


def norm_kr_code(code: str) -> str:
    code = clean(code)
    if code.endswith(".0"):
        code = code[:-2]
    if code.isdigit() and len(code) < 6:
        code = code.zfill(6)
    return code


def norm_us_name(n: str) -> str:
    n = (n or "").upper()
    n = re.sub(r"/[A-Z]{2}$", "", n)
    n = re.sub(r"[.,]", "", n)
    n = re.sub(r"\b(INC|CORP|CORPORATION|CO|COMPANY|LTD|LIMITED|PLC|PBC|LLC|HOLDINGS?|GROUP|TRUST)\b", "", n)
    return re.sub(r"\s+", " ", n).strip()


def is_cash_row(name: str, code: str) -> bool:
    c = (code or "").upper()
    return ("현금" in name or "예금" in name or c.startswith(("CASH", "KRD", "KRW"))
            or c in ("010010",))


def read_json(p: Path, default=None):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return default


def write_json(p: Path, obj):
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(p)


# ── 엑셀 → 표 ─────────────────────────────────────────────────────────────
def read_any_table(content: bytes):
    """구형 .xls / 신형 .xlsx / 엑셀인 척하는 HTML(TIGER) 모두 읽어서 (DataFrame, 형식) 반환."""
    import pandas as pd
    head = content[:2048].lstrip().lower()
    if head.startswith(b"<") or b"<html" in head or b"<table" in head:
        text = content.decode("utf-8", errors="ignore")
        if "�" in text[:500]:
            text = content.decode("cp949", errors="ignore")
        return _read_html_table(text), "html"
    if content[:2] == b"PK":
        return pd.read_excel(io.BytesIO(content), header=None, dtype=str, engine="openpyxl"), "xlsx"
    try:
        return pd.read_excel(io.BytesIO(content), header=None, dtype=str, engine="xlrd"), "xls"
    except Exception:
        return pd.read_excel(io.BytesIO(content), header=None, dtype=str, engine="openpyxl"), "xlsx"


def _read_html_table(text: str):
    """HTML 표를 글자 그대로(문자열) 읽는다. pandas.read_html은 '000660'을 숫자 660으로 바꿔버려서 직접 읽음."""
    import pandas as pd
    from lxml import html as lh
    doc = lh.fromstring(text)
    best = []
    for t in doc.iter("table"):
        rows = []
        for tr in t.iter("tr"):
            cells = [re.sub(r"\s+", " ", (td.text_content() or "")).replace("\xa0", " ").strip()
                     for td in tr if td.tag in ("td", "th")]
            if cells:
                rows.append(cells)
        if len(rows) > len(best):
            best = rows
    width = max((len(r) for r in best), default=0)
    best = [r + [None] * (width - len(r)) for r in best]
    return pd.DataFrame(best)


def find_header(raw):
    for i in range(min(15, len(raw))):
        cells = [clean(x) for x in raw.iloc[i].tolist()]
        if "종목명" in cells and any("비중" in c for c in cells):
            return i, cells
    return None, None


def find_date_in_rows(raw, upto):
    for i in range(upto):
        for x in raw.iloc[i].tolist():
            s = clean(x)
            m = re.match(r"^(20\d{2})[/.\-]?(\d{2})[/.\-]?(\d{2})$", s)
            if m:
                return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return None


def date_from_filename(fn: str):
    m = re.search(r"(20\d{2})[-_.]?(\d{2})[-_.]?(\d{2})", fn or "")
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
    except ValueError:
        return None


# ── ETF 알아보기 ──────────────────────────────────────────────────────────
def guess_slug(filename: str, raw, fmt: str):
    text = (filename or "").upper()
    for e in ETFS:
        if any(k.upper() in text for k in e["match"] if k not in ("TIGER", "RISE")):
            return e["slug"]
    top = " ".join(clean(x) for i in range(min(3, len(raw))) for x in raw.iloc[i].tolist()).upper()
    for e in ETFS:
        if any(k.upper() in top for k in e["match"] if k not in ("TIGER", "RISE")):
            return e["slug"]
    if "TIGER" in text or "미래에셋" in text or fmt == "html":
        return "tiger-koreatech"
    if "RISE" in text or "44K0" in text:
        return "rise-strategy"
    _, cols = find_header(raw)
    cols = cols or []
    if any("보유비중" in c for c in cols):
        return "rise-strategy"
    body = " ".join(clean(x) for x in raw.iloc[:, 0].tolist()[:40]).upper()
    if "US EQUITY" in body and "ISIN" not in " ".join(cols).upper():
        return "time-sp500"
    return None


# ── 표 → 보유종목 ─────────────────────────────────────────────────────────
def parse_holdings(raw, kind: str):
    hdr, cols = find_header(raw)
    if hdr is None:
        raise ValueError("표의 제목줄(종목명·비중)을 찾지 못했어요. 운용사에서 받은 구성종목 엑셀이 맞는지 확인해 주세요.")
    body = raw.iloc[hdr + 1:].reset_index(drop=True)

    def col(*names):
        for n in names:
            for i, c in enumerate(cols):
                if n in c:
                    return i
        return None

    cN, cI, cC = col("종목명"), col("ISIN"), col("종목코드", "코드")
    cQ, cW, cA = col("수량"), col("비중"), col("평가금액", "평가")

    def g(r, i):
        return clean(r[i]) if i is not None and i < len(r) else ""

    holdings = []
    for r in body.values.tolist():
        name = g(r, cN)
        if not name or name in ("종목명", "번호", "합계", "계"):
            continue
        code = g(r, cC)
        isin = g(r, cI)
        if kind == "sol":          # SOL은 종목코드 칸에 ISIN이 들어 있음
            isin, code = code, ""
        if kind in ("tiger", "rise"):
            code = norm_kr_code(code)
        if kind == "samsung" and code and not code.upper().startswith(("CASH", "KRD")):
            code = norm_kr_code(code) if code.replace(".0", "").isdigit() else code
        cash = is_cash_row(name, code or isin)
        h = {
            "isin": isin, "name": name, "code": code,
            "ticker": "" if cash else clean_ticker(code),
            "weight": to_num(g(r, cW)),
            "shares": to_num(g(r, cQ)),
            "amount": to_num(g(r, cA)),
            "price": None, "is_cash": cash,
        }
        holdings.append(h)

    if not holdings:
        raise ValueError("엑셀 안에서 종목을 하나도 찾지 못했어요.")

    total = sum((h["weight"] or 0) for h in holdings)
    if 0 < total <= 3:            # KoAct는 비중이 0.0794처럼 소수로 옴 → %로
        for h in holdings:
            if h["weight"] is not None:
                h["weight"] *= 100

    us = kind in ("sol", "time")      # 삼성(KoAct)은 기존 데이터처럼 수량을 정수로 저장
    for h in holdings:
        if h["weight"] is not None:
            h["weight"] = round(h["weight"], 4)
        if h["shares"] is not None:
            h["shares"] = round(h["shares"], 4) if us else int(round(h["shares"]))
        if not us and not h["is_cash"] and h["shares"] and h["amount"]:
            h["price"] = int(round(h["amount"] / h["shares"]))
        # 기존 데이터와 같은 key 규칙
        if kind == "samsung":
            h["key"] = h["isin"] or h["code"] or h["name"]
        elif kind == "time":
            h["key"] = h["code"] or h["name"]
        else:
            h["key"] = h["ticker"] or h["name"]
    holdings.sort(key=lambda z: (z["weight"] or 0), reverse=True)
    return holdings


def map_us_tickers(holdings, slug):
    """SOL처럼 티커가 없는 미국 종목에 티커를 붙인다. 못 찾은 종목명 목록을 돌려줌."""
    user_map = read_json(TICKER_MAP_FILE, {}) or {}
    by_isin, by_name = {}, {}
    snap_dir = DATA / slug / "snapshots"
    for s in ("us-nasdaq", slug):
        lt = read_json(DATA / s / "latest.json", {}) or {}
        for h in lt.get("holdings", []):
            if h.get("ticker") and h.get("name"):
                by_name.setdefault(norm_us_name(h["name"]), h["ticker"])
            if h.get("ticker") and h.get("isin"):
                by_isin.setdefault(h["isin"], h["ticker"])
    if snap_dir.exists():
        for p in sorted(snap_dir.glob("*.json"))[-30:]:
            for h in (read_json(p, {}) or {}).get("holdings", []):
                if h.get("ticker") and h.get("isin"):
                    by_isin.setdefault(h["isin"], h["ticker"])
    missing = []
    for h in holdings:
        if h["is_cash"] or h["ticker"]:
            continue
        t = (user_map.get(h["name"]) or SOL_US_TICKERS.get(h["name"])
             or by_isin.get(h["isin"]) or by_name.get(norm_us_name(h["name"])))
        if t:
            h["ticker"] = h["code"] = t
            h["key"] = t
        else:
            missing.append(h["name"])
    return missing


# ── 변동 계산 (기존 스크립트와 동일) ──────────────────────────────────────
def bridge_keys(cur, prev):
    ph = prev or []
    by_isin = {h["isin"]: h["key"] for h in ph if h.get("isin")}
    by_tk = {h["ticker"]: h["key"] for h in ph if h.get("ticker") and not h.get("is_cash")}
    by_nm = {(h.get("name") or "").strip().lower(): h["key"] for h in ph}
    for h in cur:
        k = (by_isin.get(h.get("isin")) if h.get("isin") else None) \
            or (by_tk.get(h.get("ticker")) if h.get("ticker") and not h.get("is_cash") else None) \
            or by_nm.get((h.get("name") or "").strip().lower())
        if k:
            h["key"] = k


def diff(cur, prev):
    if not prev:
        return {"added": [], "removed": [], "bought": [], "sold": []}
    pmap = {h["key"]: h for h in prev}
    cmap = {h["key"]: h for h in cur}
    added, removed, bought, sold = [], [], [], []
    for k, h in cmap.items():
        if h.get("is_cash"):
            continue
        if k not in pmap:
            added.append({"name": h["name"], "ticker": h["ticker"], "weight": h["weight"], "shares": h["shares"]})
            continue
        cs, ps = h["shares"] or 0, pmap[k]["shares"] or 0
        ds = round(cs - ps, 4)
        if ds == 0:
            continue
        rec = {"name": h["name"], "ticker": h["ticker"], "shares": cs, "prev_shares": ps,
               "share_delta": ds, "weight": h["weight"], "prev_weight": pmap[k]["weight"],
               "weight_delta": round((h["weight"] or 0) - (pmap[k]["weight"] or 0), 4)}
        (bought if ds > 0 else sold).append(rec)
    for k, h in pmap.items():
        if not h.get("is_cash") and k not in cmap:
            removed.append({"name": h["name"], "ticker": h["ticker"], "weight": h["weight"], "shares": h["shares"]})
    for l in (added, removed, bought, sold):
        l.sort(key=lambda z: z["weight"] or 0, reverse=True)
    return {"added": added, "removed": removed, "bought": bought, "sold": sold}


def existing_dates(slug):
    d = DATA / slug / "snapshots"
    return sorted(p.stem for p in d.glob("*.json")) if d.exists() else []


def load_snapshot(slug, iso):
    s = read_json(DATA / slug / "snapshots" / f"{iso}.json")
    return s["holdings"] if s else None


# ── 미리보기 ─────────────────────────────────────────────────────────────
PENDING = {}   # token -> 읽어둔 결과(저장 버튼 누를 때까지 보관)


def preview(content: bytes, filename: str, slug: str = None, date_iso: str = None):
    raw, fmt = read_any_table(content)
    raw = raw.reset_index(drop=True)
    auto_slug = guess_slug(filename, raw, fmt)
    slug = slug or auto_slug
    if slug not in BY_SLUG:
        return {"ok": False, "need_slug": True, "error": "어느 ETF 파일인지 알아보지 못했어요. 목록에서 골라주세요.",
                "etfs": etf_choices()}
    etf = BY_SLUG[slug]
    holdings = parse_holdings(raw, etf["kind"])

    hdr, _ = find_header(raw)
    in_file = find_date_in_rows(raw, hdr or 0)
    in_name = date_from_filename(filename)
    auto_date = in_file or in_name
    date_src = "파일 안" if in_file else ("파일 이름" if in_name else None)
    date_iso = date_iso or auto_date or date.today().isoformat()

    missing = map_us_tickers(holdings, slug) if etf["kind"] == "sol" else []

    warnings = []
    if auto_slug and slug != auto_slug:
        warnings.append(f"파일은 '{BY_SLUG[auto_slug]['name']}' 같아 보이는데 다른 ETF로 저장하려고 해요.")
    if not auto_date:
        warnings.append("파일에서 날짜를 못 찾아서 오늘 날짜로 넣었어요. 맞는 날짜인지 꼭 확인해 주세요.")
    d = date.fromisoformat(date_iso)
    if d.weekday() >= 5:
        warnings.append(f"{date_iso}은(는) {'토' if d.weekday()==5 else '일'}요일이에요. 운용사 기준일이 주말로 찍힌 건지 확인해 주세요.")
    if d > date.today():
        warnings.append("오늘 이후 날짜예요. 운용사가 '다음 영업일(적용일)' 기준으로 표시한 건 아닌지 확인하고, 장 마감일로 맞춰 주세요.")
    if date_iso < etf["start"]:
        warnings.append(f"상장일({etf['start']})보다 이른 날짜예요.")
    dates = existing_dates(slug)
    if date_iso in dates:
        warnings.append(f"{date_iso} 자료가 이미 있어요. 저장하면 새 파일로 덮어써요.")
    if missing:
        warnings.append("티커를 못 찾은 종목이 있어요. 아래 칸에 직접 입력하면 다음부터 자동으로 붙어요(비워둬도 저장은 돼요).")

    prev_dates = [x for x in dates if x < date_iso]
    prev_date = prev_dates[-1] if prev_dates else None
    prev = load_snapshot(slug, prev_date) if prev_date else None
    cur = json.loads(json.dumps(holdings))
    if prev:
        bridge_keys(cur, prev)
    ch = diff(cur, prev)
    # 수량이 그대로인 건 매니저가 매매를 안 한 정상적인 날일 수 있어요.
    # 수량뿐 아니라 '비중'까지 전부 똑같을 때만(= 같은 파일을 두 번 받았을 가능성) 경고해요.
    def _sig(hs):
        return {h["key"]: (h["shares"], round(h["weight"] or 0, 2)) for h in hs}
    same = bool(prev) and not any(ch.values()) and _sig(cur) == _sig(prev)
    if same:
        warnings.append(f"직전 자료({prev_date})와 수량·비중이 모두 똑같아요. 같은 날 파일을 두 번 받은 건 아닌지 확인해 주세요.")

    token = f"{datetime.now().timestamp():.6f}"
    PENDING.clear()
    PENDING[token] = {"slug": slug, "holdings": holdings}
    stocks = [h for h in holdings if not h["is_cash"]]
    return {
        "ok": True, "token": token, "slug": slug, "auto_slug": auto_slug, "name": etf["name"],
        "date": date_iso, "date_src": date_src, "format": fmt,
        "count": len(stocks), "weight_sum": round(sum(h["weight"] or 0 for h in holdings), 2),
        "top": [{"name": h["name"], "ticker": h["ticker"], "weight": h["weight"], "shares": h["shares"]} for h in stocks[:5]],
        "prev_date": prev_date,
        "changes": {k: len(v) for k, v in ch.items()},
        "change_names": {k: [x["name"] for x in v[:8]] for k, v in ch.items()},
        "missing_tickers": missing, "warnings": warnings, "etfs": etf_choices(),
        "last_date": dates[-1] if dates else None,
    }


def etf_choices():
    return [{"slug": e["slug"], "name": e["name"]} for e in ETFS]


# ── 저장 ─────────────────────────────────────────────────────────────────
def save(token: str, slug: str, date_iso: str, ticker_inputs: dict = None):
    p = PENDING.get(token)
    if not p:
        raise ValueError("미리보기 정보가 사라졌어요. 파일을 다시 올려주세요.")
    etf = BY_SLUG[slug]
    date.fromisoformat(date_iso)    # 날짜 형식 확인
    holdings = json.loads(json.dumps(p["holdings"]))

    if etf["kind"] == "sol":
        ti = {k: v.strip().upper() for k, v in (ticker_inputs or {}).items() if v and v.strip()}
        if ti:
            m = read_json(TICKER_MAP_FILE, {}) or {}
            m.update(ti)
            write_json(TICKER_MAP_FILE, m)
        map_us_tickers(holdings, slug)

    with _lock:
        edir = DATA / slug
        snap_dir = edir / "snapshots"
        snap_dir.mkdir(parents=True, exist_ok=True)
        prev_dates = [d for d in existing_dates(slug) if d < date_iso]
        prev = load_snapshot(slug, prev_dates[-1]) if prev_dates else None
        if prev:
            bridge_keys(holdings, prev)
        snap = {"date": date_iso, "ticker": etf["ticker"], "fund_id": etf["fid"], "name": etf["name"],
                "count": sum(1 for h in holdings if not h["is_cash"]), "holdings": holdings,
                "source": "manual_excel"}
        write_json(snap_dir / f"{date_iso}.json", snap)
        rebuild_latest(slug)
        write_etfs_json()
    PENDING.pop(token, None)

    # 달러 현재가·수익률은 인터넷이 필요해서 뒤에서 따로(실패해도 저장에는 영향 없음)
    threading.Thread(target=_after_save, args=(slug, date_iso), daemon=True).start()
    return {"ok": True, "slug": slug, "date": date_iso}


def rebuild_latest(slug):
    etf = BY_SLUG[slug]
    dates = existing_dates(slug)
    edir = DATA / slug
    write_json(edir / "dates.json", dates)
    if not dates:
        return
    last = read_json(edir / "snapshots" / f"{dates[-1]}.json")
    prev_date = dates[-2] if len(dates) > 1 else None
    prev = load_snapshot(slug, prev_date) if prev_date else None
    latest = dict(last)
    latest["prev_date"] = prev_date
    latest["changes"] = diff(last["holdings"], prev)
    latest["updated_at"] = now_str()
    write_json(edir / "latest.json", latest)


def write_etfs_json():
    write_json(DATA / "etfs.json", [
        {k: e[k] for k in ("slug", "name", "ticker", "fid", "start", "region", "provider", "issuer")}
        for e in ETFS])


def _after_save(slug, date_iso):
    etf = BY_SLUG[slug]
    if etf.get("usd_price"):
        try:
            f = DATA / slug / "snapshots" / f"{date_iso}.json"
            snap = read_json(f)
            tks = [h["ticker"] for h in snap["holdings"] if not h["is_cash"] and h["ticker"]]
            px = fetch_usd_prices(tks, date_iso)
            for h in snap["holdings"]:
                if h["ticker"] in px:
                    h["price_usd"] = round(px[h["ticker"]], 2)
            with _lock:
                write_json(f, snap)
                rebuild_latest(slug)
            print(f"  [가격] {etf['name']} 달러 현재가 {len(px)}/{len(tks)}종목")
        except Exception as e:
            print(f"  [가격] 달러 현재가 실패(건너뜀): {e}")
    try:
        build_perf(etf, date_iso)
    except Exception as e:
        print(f"  [수익률] 계산 실패(건너뜀): {e}")


def fetch_usd_prices(tickers, end_iso):
    import yfinance as yf
    import pandas as pd
    tickers = sorted(set(t for t in tickers if t and re.match(r"^[A-Z][A-Z0-9./]*$", t)))
    tickers = [t.replace("/", "-") for t in tickers]
    if not tickers:
        return {}
    end = datetime.strptime(end_iso, "%Y-%m-%d")
    data = yf.download(tickers, start=(end - timedelta(days=12)).strftime("%Y-%m-%d"),
                       end=(end + timedelta(days=1)).strftime("%Y-%m-%d"),
                       progress=False, auto_adjust=False, threads=True)
    if data is None or len(data) == 0:
        return {}
    close = data["Close"] if "Close" in getattr(data, "columns", []) else data
    out = {}
    if isinstance(close, pd.Series):
        s = close.ffill().dropna()
        if len(s):
            out[tickers[0]] = float(s.iloc[-1])
    else:
        last = close.ffill().iloc[-1]
        for t in close.columns:
            v = last.get(t)
            if v is not None and v == v:
                out[str(t).replace("-", "/")] = float(v)
    return out


def _close(sym, start, end):
    import FinanceDataReader as fdr
    last_err = None
    for s in (sym if isinstance(sym, (list, tuple)) else [sym]):
        try:
            df = fdr.DataReader(s, start, end)
            if df is not None and len(df) and "Close" in df.columns and df["Close"].notna().any():
                return df["Close"]
        except Exception as e:
            last_err = e
    if last_err:
        raise last_err
    return None


def monthly_last(series):
    import pandas as pd
    if series is None or len(series) == 0:
        return {}
    s = series.dropna()
    s.index = pd.to_datetime(s.index)
    return {f"{ts.year:04d}-{ts.month:02d}": float(v) for ts, v in s.sort_index().items()}


def build_perf(etf, end_iso):
    bms = etf.get("benchmarks") or []
    end_iso = max(end_iso, date.today().isoformat())
    etf_m = monthly_last(_close(etf["ticker"], etf["start"], end_iso))
    if not etf_m:
        return
    bm_m, labels = {}, []
    for b in bms:
        try:
            bm_m[b["k"]] = monthly_last(_close(b["sym"], etf["start"], end_iso))
        except Exception:
            bm_m[b["k"]] = {}
        labels.append({"k": b["k"], "label": b["label"]})
    months = sorted(etf_m)
    base = next((mo for mo in months if all(mo in bm_m[b["k"]] for b in bms)), months[0])

    def cum(m, mo):
        if mo not in m or base not in m or m[base] == 0:
            return None
        return round(m[mo] / m[base] * 100 - 100, 2)

    series = []
    for mo in months:
        if mo < base:
            continue
        row = {"month": mo, "etf": cum(etf_m, mo)}
        for b in bms:
            row[b["k"]] = cum(bm_m[b["k"]], mo)
        series.append(row)
    write_json(DATA / etf["slug"] / "perf.json", {
        "as_of": end_iso, "base": base, "etf_label": re.sub(r"^(KoAct|SOL)\s*", "", etf["name"]),
        "benchmarks": labels, "series": series})
    print(f"  [수익률] {etf['name']} {len(series)}개월 계산 완료")


def refresh_all_perf():
    for e in ETFS:
        try:
            build_perf(e, date.today().isoformat())
        except Exception as ex:
            print(f"  [수익률] {e['name']} 실패: {ex}")


# ── 상태 · 백업 · 기존 기록 가져오기 ─────────────────────────────────────
def status():
    out = []
    for e in ETFS:
        d = existing_dates(e["slug"])
        out.append({"slug": e["slug"], "name": e["name"], "last": d[-1] if d else None, "count": len(d),
                    "missing": missing_weekdays(d, e["start"]),
                    "site": e.get("site"), "direct": bool(e.get("excel")), "folder": e["folder"]})
    return {"data_dir": str(APP_DIR), "source_dir": str(SOURCE_DIR), "etfs": out,
            "has_data": any(x["count"] for x in out)}


def backup():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    base = BACKUP_DIR / f"ActiveETF_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    path = shutil.make_archive(str(base), "zip", root_dir=str(APP_DIR), base_dir="data")
    return {"ok": True, "path": path}


def import_from_github(progress=print):
    """GitHub 저장소(공개)에 쌓인 과거 기록을 내려받아 data 폴더에 넣는다. 이미 있는 날짜는 건드리지 않음."""
    import requests
    progress("GitHub에서 기존 기록 내려받는 중… (1~3분)")
    last = None
    for url in GITHUB_ZIPS:
        try:
            r = requests.get(url, timeout=600)
            r.raise_for_status()
            break
        except Exception as e:
            last = e
    else:
        raise last
    zf = zipfile.ZipFile(io.BytesIO(r.content))
    added = 0
    for info in zf.infolist():
        parts = info.filename.split("/")
        # active-etf-tracker-main/data/{slug}/...
        if len(parts) < 4 or parts[1] != "data" or parts[2] not in BY_SLUG or info.is_dir():
            continue
        rel = Path(*parts[2:])
        if rel.parts[1:2] != ("snapshots",) and rel.name != "perf.json":
            continue
        dest = DATA / rel
        if dest.exists():
            continue
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(zf.read(info))
        added += 1
    with _lock:
        for e in ETFS:
            rebuild_latest(e["slug"])
        write_etfs_json()
    progress(f"기존 기록 {added}개 파일을 가져왔어요.")
    return {"ok": True, "added": added}


def ensure_dirs():
    # v1.0.0(문서\ActiveETF)에 저장된 기록이 있고 새 위치가 비어 있으면 그대로 옮겨옴
    try:
        if (OLD_APP_DIR / "data").exists() and not any((DATA).glob("*/snapshots/*.json")) \
                and OLD_APP_DIR.resolve() != APP_DIR.resolve():
            shutil.copytree(OLD_APP_DIR / "data", DATA, dirs_exist_ok=True)
            print(f"[옮김] 예전 저장 위치({OLD_APP_DIR})의 기록을 가져왔어요.")
    except Exception as e:
        print("[옮김] 실패(건너뜀):", e)
    if not SOURCE_DIR.exists():
        for e in ETFS:
            (SOURCE_DIR / e["folder"]).mkdir(parents=True, exist_ok=True)
    DATA.mkdir(parents=True, exist_ok=True)
    write_etfs_json()
    for e in ETFS:
        (DATA / e["slug"] / "snapshots").mkdir(parents=True, exist_ok=True)
        try:
            rebuild_latest(e["slug"])      # 파일을 직접 지우거나 옮겨도 날짜 목록이 실제 파일과 맞게
        except Exception as ex:
            print(f"[정리] {e['name']} 날짜 목록 재생성 실패: {ex}")


# ── ETF별 폴더에서 새 엑셀 찾기 ──────────────────────────────────────────
def slug_from_folder(folder_name: str):
    t = folder_name.upper().replace(" ", "")
    for e in ETFS:
        if e["folder"].upper().replace(" ", "") == t:
            return e["slug"]
    for e in ETFS:
        if any(k.upper().replace(" ", "") in t for k in e["match"] if k not in ("TIGER", "RISE")):
            return e["slug"]
    if "TIGER" in t:
        return "tiger-koreatech"
    if "RISE" in t:
        return "rise-strategy"
    return None


def _imported():
    return read_json(IMPORTED_FILE, {}) or {}


def _file_sig(p: Path):
    st = p.stat()
    return {"mtime": int(st.st_mtime), "size": st.st_size}


def scan_new_files():
    """ETF 구성종목 데이터/{ETF폴더} 안에서 아직 읽지 않은(또는 바뀐) 엑셀을 찾는다."""
    if not SOURCE_DIR.exists():
        return {"source_dir": str(SOURCE_DIR), "exists": False, "files": []}
    done = _imported()
    found = []
    for sub in sorted(p for p in SOURCE_DIR.iterdir() if p.is_dir()):
        slug = slug_from_folder(sub.name)
        for f in sorted(sub.rglob("*")):
            if not f.is_file() or f.name.startswith(("~$", ".")) or f.suffix.lower() not in EXCEL_EXT:
                continue
            rel = f.relative_to(SOURCE_DIR).as_posix()
            sig = _file_sig(f)
            old = done.get(rel)
            if old and old.get("mtime") == sig["mtime"] and old.get("size") == sig["size"]:
                continue
            found.append({"rel": rel, "name": f.name, "folder": sub.name, "slug": slug,
                          "date_hint": date_from_filename(f.name), "mtime": sig["mtime"]})
    found.sort(key=lambda x: (x["date_hint"] or "", x["folder"], x["name"]))
    return {"source_dir": str(SOURCE_DIR), "exists": True, "files": found}


def source_path(rel: str) -> Path:
    p = (SOURCE_DIR / rel).resolve()
    if SOURCE_DIR.resolve() not in p.parents:
        raise ValueError("허용되지 않은 경로예요.")
    return p


def mark_imported(rel: str, status: str, slug=None, date_iso=None):
    if not rel:
        return
    p = source_path(rel)
    with _lock:
        done = _imported()
        rec = _file_sig(p) if p.exists() else {}
        rec.update({"status": status, "slug": slug, "date": date_iso, "at": now_str()})
        done[rel] = rec
        write_json(IMPORTED_FILE, done)


# ── 빠진 날짜 ────────────────────────────────────────────────
KR_HOLIDAYS = {"2026-12-25", "2026-12-31", "2027-01-01"}   # 장이 안 열리는 날(필요하면 추가)
MISSING_WINDOW_DAYS = 45


def missing_weekdays(dates: list, start_iso: str):
    """최근 45일 안에서 자료가 없는 평일 목록(중간에 빠진 날 포함, 위 휴장일 제외)."""
    now = datetime.now()
    end = now.date() if now.hour >= 18 else now.date() - timedelta(days=1)
    d = max(date.fromisoformat(start_iso), end - timedelta(days=MISSING_WINDOW_DAYS))
    have = set(dates)
    out = []
    while d <= end:
        iso = d.isoformat()
        if d.weekday() < 5 and iso not in have and iso not in KR_HOLIDAYS:
            out.append(iso)
        d += timedelta(days=1)
    return out
