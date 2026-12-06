"""매물 크롤러: '닌텐도 칩' 등으로 검색 후 엑셀 시세 및 LLM 프롬프트 기준에 맞는 매물만 items.json 으로 저장.
GitHub Actions에서 주기적으로 실행됨. 사이트 구조가 바뀌면 각 함수만 고치면 됨.
"""

import json
import os
import re
import time
from pathlib import Path

import requests

UA = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
}

API_KEY = os.environ.get(
    "MARKET_API_KEY",
    "AQ.Ab8RN6J2CVuxYH_c6T_wv5xHcjNTelQ_iTHGGUDSFSoNY8aDWw",
)

# LLM 설정 (GitHub Actions Secrets에 GEMINI_API_KEY 등록 권장)
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash").strip()
LLM_FULL_DB = os.environ.get("LLM_FULL_DB", "0").strip() in ("1", "true", "True", "yes")
LLM_MAX_DB_ROWS = int(os.environ.get("LLM_MAX_DB_ROWS", "25"))
LLM_APPROVED_DECISIONS = {"적극 매입", "매입 추천", "조건부 매입"}

# 프롬프트에 직접 주입할 본체 기준가 (원)
CONSOLE_GUIDE_PRICES = {
    "OLED": 200000,
    "라이트": 100000,
    "닌텐도 스위치1": 120000,
}

CFG_PATH = Path("config.json")
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8")) if CFG_PATH.exists() else {}

MIN_PROFIT = int(CFG.get("min_profit", 8000))
BAD_WORDS = CFG.get("bad_words", [])
MIN_PRICE = int(CFG.get("min_price", 5000))
SEARCH_QUERIES = CFG.get("search_queries", ["닌텐도 칩"])

# 무한 스크롤(페이지네이션) 설정
MAX_PAGES_BUNJANG = int(CFG.get("max_pages_bunjang", 5))
MAX_PAGES_JOONGNA = int(CFG.get("max_pages_joongna", 5))
MAX_PAGES_DAANGN = int(CFG.get("max_pages_daangn", 3))

# 엑셀 시세 및 LLM 프롬프트 파일 설정
EXCEL_PATH = CFG.get("excel_path", "nintendo_switch_resell_150.xlsx")
EXCEL_SHEET = CFG.get("excel_sheet", 0)
EXCEL_KEYWORD_COL = CFG.get("excel_keyword_col", "게임명")
EXCEL_PRICE_COL = CFG.get("excel_price_col", "칩 단품 산정 기준가")


def _auth_headers() -> dict:
    """API 키가 필요한 외부/프록시 API 호출 시 사용할 헤더."""
    headers = dict(UA)
    if API_KEY:
        headers["Authorization"] = f"Bearer {API_KEY}"
        headers["X-API-Key"] = API_KEY
    return headers


def load_excel_knowledge_base(excel_path: str = EXCEL_PATH) -> dict:
    """엑셀 파일에서 매입기준 프롬프트, 가격 DB, 출처 검증 메모를 로드."""
    kb = {
        "prompt_rules": "",
        "price_db": [],
        "source_notes": [],
    }
    path = Path(excel_path)
    if not path.exists():
        print(f"[excel-kb] '{path}' 파일이 없어 기본 규칙만 사용합니다.")
        return kb

    try:
        import pandas as pd

        xls = pd.ExcelFile(path)
        sheets = xls.sheet_names

        if "매입기준_프롬프트" in sheets:
            df_rules = pd.read_excel(path, sheet_name="매입기준_프롬프트").dropna(how="all")
            lines = []
            for _, row in df_rules.iterrows():
                gubun = str(row.get("구분") or "").strip()
                content = str(row.get("내용") or "").strip()
                if gubun or content:
                    lines.append(f"- [{gubun}] {content}" if gubun else f"- {content}")
            kb["prompt_rules"] = "\n".join(lines)

        if "가격DB_150" in sheets:
            df_db = pd.read_excel(path, sheet_name="가격DB_150").dropna(how="all")
            kb["price_db"] = df_db.fillna("").to_dict(orient="records")

        if "출처_검증메모" in sheets:
            df_src = pd.read_excel(path, sheet_name="출처_검증메모").dropna(how="all")
            kb["source_notes"] = df_src.fillna("").to_dict(orient="records")

        print(
            f"[excel-kb] '{path}' 로드 완료 "
            f"(규칙 {len(kb['prompt_rules'].splitlines())}줄, "
            f"가격DB {len(kb['price_db'])}건, "
            f"출처메모 {len(kb['source_notes'])}건)"
        )
    except ImportError:
        print("[excel-kb] pandas/openpyxl 미설치 (pip install pandas openpyxl)")
    except Exception as e:
        print(f"[excel-kb] 엑셀 로드 오류({e})")

    return kb


EXCEL_KB = load_excel_knowledge_base(EXCEL_PATH)


def load_market_prices() -> dict:
    """엑셀 파일에서 검색/비교용 게임 시세를 로드."""
    excel_file = Path(EXCEL_PATH)
    if not excel_file.exists():
        return {}

    try:
        import pandas as pd

        xls = pd.ExcelFile(excel_file)
        target_sheet = "가격DB_150" if "가격DB_150" in xls.sheet_names else EXCEL_SHEET
        df = pd.read_excel(excel_file, sheet_name=target_sheet)

        kw_col = EXCEL_KEYWORD_COL if EXCEL_KEYWORD_COL in df.columns else "상품명"
        price_candidates = [
            EXCEL_PRICE_COL,
            "칩 단품 산정 기준가",
            "케이스 포함 산정 기준가",
            "시세",
        ]
        price_col = next((c for c in price_candidates if c in df.columns), None)

        if kw_col in df.columns and price_col:
            excel_market = {}
            for _, row in df.iterrows():
                kw = str(row[kw_col] or "").strip()
                clean_kw = re.sub(r"\s*\([^)]*\)", "", kw).strip()
                raw_price = row[price_col]
                if not clean_kw or pd.isna(raw_price):
                    continue
                cleaned = re.sub(r"[^\d.]", "", str(raw_price))
                if not cleaned:
                    continue
                clean_price = int(float(cleaned))
                if clean_price > 0:
                    excel_market[clean_kw] = clean_price
            if excel_market:
                print(f"[excel] '{excel_file}'({price_col})에서 {len(excel_market)}개 시세 로드 완료")
                return excel_market
        else:
            print(f"[excel-skip] '{kw_col}' 또는 시세 열이 없어 빈 시세 테이블 사용")
    except ImportError:
        print("[excel-skip] pandas/openpyxl 미설치 (pip install pandas openpyxl)")
    except Exception as e:
        print(f"[excel-skip] 엑셀 읽기 실패({e})")

    return {}


MARKET = load_market_prices()


def _walk_dicts(obj):
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from _walk_dicts(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk_dicts(v)


def _extract_images(raw_imgs):
    urls = []
    if not raw_imgs:
        return urls
    if isinstance(raw_imgs, str):
        raw_imgs = [raw_imgs]
    for item in raw_imgs:
        u = ""
        if isinstance(item, str):
            u = item
        elif isinstance(item, dict):
            u = (
                item.get("url")
                or item.get("imageUrl")
                or item.get("imgUrl")
                or item.get("src")
                or item.get("path")
                or ""
            )
        if isinstance(u, str) and u.startswith("http") and u not in urls:
            urls.append(u)
    return urls


def bunjang(q, max_pages=MAX_PAGES_BUNJANG):
    """번개장터 검색 결과 페이지네이션(무한 스크롤 대응)."""
    out = []
    seen_ids = set()

    for page in range(max_pages):
        r = requests.get(
            "https://api.bunjang.co.kr/api/1/find_v2.json",
            params={
                "q": q,
                "order": "date",
                "page": page,
                "n": 60,
                "req_ref": "search",
            },
            headers=_auth_headers(),
            timeout=15,
        )
        r.raise_for_status()
        items = r.json().get("list") or []
        if not items:
            break

        new_in_page = 0
        for p in items:
            pid = p.get("pid")
            if not pid:
                continue
            item_id = f"bj{pid}"
            if item_id in seen_ids:
                continue
            seen_ids.add(item_id)
            new_in_page += 1

            img = (p.get("product_image") or "").replace("{cnt}", "1").replace("{res}", "400")
            out.append(
                dict(
                    id=item_id,
                    source="번개장터",
                    title=p.get("name", ""),
                    price=int(p.get("price") or 0),
                    images=[img] if img else [],
                    url=f"https://m.bunjang.co.kr/products/{pid}",
                    location=p.get("location", ""),
                    seller="번개장터 판매자",
                    description="",
                )
            )

        if new_in_page == 0 or len(items) < 60:
            break

        time.sleep(1.0)

    return out


def daangn(q, max_pages=MAX_PAGES_DAANGN):
    """당근마켓 검색 결과 수집(SSR + 추가 페이지 파라미터 대응)."""
    out = []
    seen_ids = set()

    def walk(o):
        if isinstance(o, dict):
            if "title" in o and "price" in o and "href" in o:
                yield o
            for v in o.values():
                yield from walk(v)
        elif isinstance(o, list):
            for v in o:
                yield from walk(v)

    for page in range(1, max_pages + 1):
        params = {"search": q}
        if page > 1:
            params["page"] = page

        r = requests.get(
            "https://www.daangn.com/kr/buy-sell/",
            params=params,
            headers=_auth_headers(),
            timeout=15,
        )
        r.raise_for_status()
        m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
        if not m:
            break

        data = json.loads(m.group(1))
        arts = data.get("props", {}).get("pageProps", {}).get("dehydratedState", {})

        new_in_page = 0
        for a in walk(arts):
            try:
                item_id = "dg" + re.sub(r"\W", "", a["href"])[-12:]
                if item_id in seen_ids:
                    continue
                seen_ids.add(item_id)
                new_in_page += 1

                out.append(
                    dict(
                        id=item_id,
                        source="당근마켓",
                        title=a["title"],
                        price=int(float(a["price"])),
                        images=[a["thumbnail"]] if a.get("thumbnail") else [],
                        url=a["href"]
                        if a["href"].startswith("http")
                        else "https://www.daangn.com" + a["href"],
                        location=(a.get("region") or {}).get("name", "")
                        if isinstance(a.get("region"), dict)
                        else "",
                        seller="당근 이웃",
                        description=a.get("content", ""),
                    )
                )
            except Exception:
                continue

        if new_in_page == 0:
            break

        time.sleep(1.0)

    return out


def joongna(q, max_pages=MAX_PAGES_JOONGNA):
    """중고나라 검색 API 페이지네이션(무한 스크롤 대응)."""
    out = []
    seen_ids = set()

    for page in range(1, max_pages + 1):
        r = requests.post(
            "https://search-api.joongna.com/v3/search/all",
            json={
                "searchWord": q,
                "page": page,
                "quantity": 50,
                "sort": "RECOMMEND_SORT",
                "osType": 2,
                "firstQuantity": 50,
                "jnPayYn": "ALL",
                "adjustSearchKeyword": True,
                "categoryFilter": [{"categoryDepth": 0, "categorySeq": 0}],
                "keywordSource": "INPUT_KEYWORD",
                "parcelFeeYn": "ALL",
                "priceFilter": {"minPrice": 0, "maxPrice": 100000000},
                "registPeriod": "ALL",
                "saleYn": "SALE_N",
            },
            headers={
                **_auth_headers(),
                "Content-Type": "application/json",
                "Origin": "https://web.joongna.com",
                "Referer": "https://web.joongna.com/",
            },
            timeout=15,
        )
        r.raise_for_status()
        items = r.json().get("data", {}).get("items") or []
        if not items:
            break

        new_in_page = 0
        for p in items:
            seq = p.get("seq")
            if not seq:
                continue
            item_id = f"jn{seq}"
            if item_id in seen_ids:
                continue
            seen_ids.add(item_id)
            new_in_page += 1

            out.append(
                dict(
                    id=item_id,
                    source="중고나라",
                    title=p.get("title", ""),
                    price=int(p.get("price") or 0),
                    images=[p["url"]] if p.get("url") else [],
                    url=f"https://web.joongna.com/product/{seq}",
                    location="",
                    seller="중고나라 판매자",
                    description="",
                )
            )

        if new_in_page == 0 or len(items) < 50:
            break

        time.sleep(1.0)

    return out


def joongna_detail(url):
    """중고나라 상세 페이지(https://web.joongna.com/product/{seq})에서 판매자·제목·내용·이미지 추출.
    웹 구조가 바뀌면 이 함수만 수정하면 됨.
    """
    m_seq = re.search(r"/product/(\d+)", url)
    seq_num = int(m_seq.group(1)) if m_seq else None

    r = requests.get(
        url,
        headers={**_auth_headers(), "Referer": "https://web.joongna.com/"},
        timeout=15,
    )
    r.raise_for_status()
    html = r.text

    detail = {}

    m_next = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
    if m_next:
        try:
            nd = json.loads(m_next.group(1))
            for d in _walk_dicts(nd):
                same_id = seq_num is not None and (
                    d.get("seq") == seq_num
                    or d.get("productSeq") == seq_num
                    or str(d.get("id")) == str(seq_num)
                )
                has_desc = any(k in d for k in ("description", "contents", "content", "detail"))
                if (same_id or has_desc) and ("title" in d or "productTitle" in d):
                    title = d.get("title") or d.get("productTitle")
                    desc = (
                        d.get("description")
                        or d.get("contents")
                        or d.get("content")
                        or d.get("detail")
                        or ""
                    )
                    seller = (
                        d.get("memberNickname")
                        or d.get("sellerNickname")
                        or d.get("nickname")
                        or d.get("sellerName")
                        or (d.get("seller") or {}).get("nickname")
                        if isinstance(d.get("seller"), dict)
                        else d.get("seller")
                    )
                    imgs = _extract_images(
                        d.get("images")
                        or d.get("productImages")
                        or d.get("imgList")
                        or d.get("imageList")
                    )
                    loc = d.get("regionName") or d.get("location") or d.get("address") or ""
                    if isinstance(loc, dict):
                        loc = loc.get("name", "")

                    if title:
                        detail["title"] = str(title).strip()
                    if isinstance(desc, str) and desc.strip():
                        detail["description"] = desc.strip()
                    if isinstance(seller, str) and seller.strip():
                        detail["seller"] = seller.strip()
                    if imgs:
                        detail["images"] = imgs
                    if isinstance(loc, str) and loc.strip():
                        detail["location"] = loc.strip()
                    if detail.get("description") and detail.get("images"):
                        break
        except Exception:
            pass

    if not detail.get("title"):
        m_og_t = re.search(
            r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\'](.*?)["\']',
            html,
            re.I,
        )
        if m_og_t:
            detail["title"] = m_og_t.group(1).strip()

    if not detail.get("description"):
        m_og_d = re.search(
            r'<meta[^>]+property=["\']og:description["\'][^>]+content=["\'](.*?)["\']',
            html,
            re.I,
        )
        if m_og_d and m_og_d.group(1).strip():
            detail["description"] = m_og_d.group(1).strip()

    if not detail.get("images"):
        m_og_i = re.findall(
            r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\'](https?://[^"\']+)["\']',
            html,
            re.I,
        )
        if m_og_i:
            detail["images"] = list(dict.fromkeys(m_og_i))

    if not detail.get("images"):
        cdn_imgs = re.findall(
            r'https?://[a-zA-Z0-9.-]*(?:joongna|jnimg|cdn)[a-zA-Z0-9./_-]*(?:\.jpg|\.jpeg|\.png|\.webp)',
            html,
            re.I,
        )
        filtered = [
            u for u in dict.fromkeys(cdn_imgs) if "logo" not in u.lower() and "icon" not in u.lower()
        ]
        if filtered:
            detail["images"] = filtered

    return detail


def enrich_detail(it):
    """선별된 매물에 한해 출처별 상세 페이지 정보를 보강."""
    if it.get("source") == "중고나라" and it.get("url"):
        info = joongna_detail(it["url"])
        if info.get("title"):
            it["title"] = info["title"]
        if info.get("seller"):
            it["seller"] = info["seller"]
        if info.get("description"):
            it["description"] = info["description"]
        if info.get("images"):
            it["images"] = info["images"]
        if info.get("location"):
            it["location"] = info["location"]
    return it


def _norm_text(s: str) -> str:
    return re.sub(r"[^가-힣a-z0-9]", "", s.lower())


def market_price(title):
    """제목에서 가장 길게 일치하는 게임 시세를 반환(본체 키워드 포함 시 LLM 평가로 넘기기 위해 매물가 기준값 반환)."""
    t_raw = title.lower()
    t_norm = _norm_text(title)

    best_len = 0
    best_price = 0

    for k, v in MARKET.items():
        clean_k = k.replace("닌텐도 ", "").strip()
        words = [w for w in clean_k.lower().split() if w]
        k_norm = _norm_text(clean_k)

        matched = False
        if words and all(w in t_raw for w in words):
            matched = True
        elif len(k_norm) >= 2 and k_norm in t_norm:
            matched = True

        if matched and len(k_norm) > best_len:
            best_len = len(k_norm)
            best_price = int(v)

    if best_price > 0:
        return best_price

    # 엑셀 게임명과 매칭되지 않았어도 본체 키워드가 보이면 LLM 프롬프트 기준가 판단으로 넘김
    if any(w in t_raw for w in ("oled", "라이트", "스위치1", "닌텐도 스위치")):
        return -1

    return 0


def _select_relevant_db_rows(title: str, price_db: list, max_rows: int = LLM_MAX_DB_ROWS) -> list:
    """매물 제목과 연관된 가격DB_150 행을 우선 추출."""
    if not price_db:
        return []
    if LLM_FULL_DB or len(price_db) <= max_rows:
        return price_db

    tokens = [w.lower() for w in re.findall(r"[가-힣A-Za-z0-9]+", title) if len(w) >= 2]
    scored = []
    for row in price_db:
        game = str(row.get("게임명") or "").lower()
        platform = str(row.get("기종") or "").lower()
        score = sum(1 for tok in tokens if tok in game)
        if "switch 2" in title.lower() and "switch 2" in platform:
            score += 1
        if score > 0:
            scored.append((score, row))

    scored.sort(key=lambda x: x[0], reverse=True)
    matched = [r for _, r in scored[:max_rows]]
    return matched if matched else price_db[:max_rows]


def build_llm_prompt(item: dict, kb: dict = EXCEL_KB) -> str:
    """엑셀 기준 및 프롬프트 본체 기준가(OLED 20만, 라이트 10만, 스위치1 12만)를 반영해 프롬프트 생성."""
    relevant_db = _select_relevant_db_rows(item.get("title", ""), kb.get("price_db", []))
    source_notes = kb.get("source_notes", [])[:10]

    rules_text = kb.get("prompt_rules") or (
        "- 1차 제안가 = 기준 판매 호가 × 0.40 (1,000원 단위 내림)\n"
        "- 절대 매입 상한 = 기준 판매 호가 × 0.50 (1,000원 단위 내림)\n"
        "- 케이스 포함 기준가가 없으면 정상 정품 케이스에 한해 칩 단품 기준가 +2,000원 추정\n"
        "- 칩 단품 기준가가 없으면 케이스 포함 기준가 -2,000원 추정\n"
        "- 일괄판매, 본체 포함, DLC/계정, 미끼 매물, 신뢰도 C/저수익 매물은 보수적으로 판단"
    )

    console_lines = "\n".join(
        f"- {name} 기준가: {price:,}원" for name, price in CONSOLE_GUIDE_PRICES.items()
    )

    payload = {
        "crawled_item": {
            "id": item.get("id"),
            "source": item.get("source"),
            "title": item.get("title"),
            "price": item.get("price"),
            "location": item.get("location"),
            "seller": item.get("seller"),
            "description": (item.get("description") or "")[:1000],
            "url": item.get("url"),
            "min_profit_target": MIN_PROFIT,
        },
        "console_reference_prices": CONSOLE_GUIDE_PRICES,
        "matched_price_db": relevant_db,
        "source_verification_notes": source_notes,
    }

    return f"""너는 대한민국 중고거래 시장에서 Nintendo Switch 1·2 실물 게임 카드 및 본체를 전문적으로 매입·재판매하는 가격 분석 AI다.
아래 [엑셀 매입 기준 및 원칙], [본체 기준가 지침], [엑셀 가격DB 및 출처 메모]를 엄격히 적용해 [크롤링 매물]을 분석하라.

[엑셀 매입 기준 및 원칙]
{rules_text}
- 추가 운영 기준: 최소 목표 순이익은 {MIN_PROFIT:,}원이다.
- 시세가 불확실하거나 구성/판본/일괄/미끼가 의심되면 보수적으로 '판단 보류' 또는 '매입 비추천'으로 판정하라.

[본체 기준가 지침 (프롬프트 직접 반영)]
{console_lines}
- 매물이 본체(OLED / 라이트 / 닌텐도 스위치1)인 경우 위 기준가를 참고가로 삼아 매입가와 예상 순이익을 계산하라.
- 게임칩과 본체가 함께 섞인 매물이면 구성품을 명확히 분리해 보수적으로 판정하라.

[엑셀 가격DB 및 출처 메모 + 크롤링 매물 데이터]
{json.dumps(payload, ensure_ascii=False, indent=2)}

반드시 아래 JSON 스키마로만 응답하라(마크다운 코드블록 없이 순수 JSON 권장):
{{
  "buy_decision": "적극 매입 | 매입 추천 | 조건부 매입 | 매입 비추천 | 판단 보류",
  "matched_game": "매칭된 정식 게임명 또는 본체명/미확인",
  "platform": "Switch 1 | Switch 2 | OLED | 라이트 | 불명",
  "package_type": "칩 단품 | 케이스 포함 | 본체 | 일괄/기타 | 불명",
  "reference_market_price": 0,
  "first_offer_price": 0,
  "max_buy_price": 0,
  "estimated_sell_price": 0,
  "estimated_cost": 0,
  "estimated_profit": 0,
  "confidence": "A | B | C | 불명",
  "reason": "판정 근거 및 주의사항 요약"
}}
"""


def _parse_llm_json(raw_text: str) -> dict:
    """LLM 응답 텍스트에서 JSON 객체를 안전하게 추출."""
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text.strip(), flags=re.S)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", cleaned, re.S)
        if m:
            return json.loads(m.group(0))
        raise


def evaluate_item_with_llm(item: dict) -> dict:
    """엑셀 + 본체 기준가 프롬프트로 단일 매물을 LLM에 질의하고 평가 결과를 반환."""
    if not GEMINI_API_KEY:
        raise RuntimeError("GEMINI_API_KEY 환경변수가 설정되지 않았습니다.")

    prompt = build_llm_prompt(item, EXCEL_KB)
    endpoint = (
        f"https://generativelanguage.googleapis.com/v1beta/models/"
        f"{GEMINI_MODEL}:generateContent?key={GEMINI_API_KEY}"
    )

    resp = requests.post(
        endpoint,
        headers={"Content-Type": "application/json"},
        json={
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {
                "temperature": 0.1,
                "responseMimeType": "application/json",
            },
        },
        timeout=30,
    )
    resp.raise_for_status()
    data = resp.json()

    candidates = data.get("candidates") or []
    parts = (
        (candidates[0].get("content") or {}).get("parts") or []
        if candidates
        else []
    )
    text = "".join(p.get("text", "") for p in parts if isinstance(p, dict)).strip()
    if not text:
        raise ValueError("LLM 응답에 텍스트가 비어 있습니다.")

    return _parse_llm_json(text)


def main():
    found = {}
    queries = SEARCH_QUERIES if SEARCH_QUERIES else ["닌텐도 칩"]
    print(f"[search] 검색 키워드: {queries} / 엑셀 시세 DB: {len(MARKET)}종")

    for q in queries:
        for fn in (bunjang, daangn, joongna):
            try:
                items = fn(q)
                print(f"[fetch] {fn.__name__} '{q}': {len(items)}건")
                for it in items:
                    found[it["id"]] = it
            except Exception as e:
                print(f"[skip] {fn.__name__} '{q}': {e}")
            time.sleep(1.5)

    print(f"[total] 중복 제거 후 총 {len(found)}건 수집")

    good = []
    matched_count = 0
    for it in found.values():
        if any(w in it["title"] for w in BAD_WORDS) or it["price"] < MIN_PRICE:
            continue

        mp = market_price(it["title"])
        if mp == 0:
            continue
        matched_count += 1

        # 엑셀 기준가(mp > 0)가 있으면 1차 가격 차이를 확인하고, 본체 후보(mp == -1)는 LLM으로 넘김
        if mp > 0 and mp - it["price"] < MIN_PROFIT:
            continue

        it.update(market_price=max(mp, 0), deal_count=0, manner=0)

        try:
            enrich_detail(it)
            time.sleep(1.0)
        except Exception as e:
            print(f"[detail-skip] {it['id']} {it['url']}: {e}")

        if GEMINI_API_KEY:
            try:
                llm_eval = evaluate_item_with_llm(it)
                it["llm_eval"] = llm_eval

                decision = str(llm_eval.get("buy_decision") or "").strip()
                est_profit = int(float(llm_eval.get("estimated_profit") or 0))
                ref_price = int(float(llm_eval.get("reference_market_price") or 0))

                if ref_price > 0:
                    it["market_price"] = ref_price
                it["estimated_profit"] = est_profit

                if decision not in LLM_APPROVED_DECISIONS or est_profit < MIN_PROFIT:
                    print(
                        f"[llm-skip] {it['id']} '{it['title']}' -> "
                        f"{decision} (예상순이익 {est_profit:,}원)"
                    )
                    continue

                time.sleep(0.5)
            except Exception as e:
                print(f"[llm-error] {it['id']} '{it['title']}': {e}")
                continue
        else:
            if mp <= 0:
                continue
            it["estimated_profit"] = mp - it["price"]

        good.append(it)

    print(f"[summary] 후보 매칭 {matched_count}건 -> 최종 통과 {len(good)}건")
    good.sort(
        key=lambda x: x.get("estimated_profit", x["market_price"] - x["price"]),
        reverse=True,
    )
    Path("items.json").write_text(
        json.dumps(good, ensure_ascii=False, indent=1),
        encoding="utf-8",
    )
    print(f"{len(good)}개 저장")


if __name__ == "__main__":
    main()
