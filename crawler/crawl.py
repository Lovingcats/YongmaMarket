"""매물 크롤러: 조건(시세 대비 싼 매물)에 맞는 것만 items.json 으로 저장.
GitHub Actions에서 주기적으로 실행됨. 사이트 구조가 바뀌면 각 함수만 고치면 됨.
"""
import json
import re
import time
import requests

UA = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
}

CFG = json.load(open("config.json", encoding="utf-8"))
MARKET = CFG["market"]
MIN_PROFIT = CFG["min_profit"]
BAD_WORDS = CFG["bad_words"]
MIN_PRICE = CFG.get("min_price", 30000)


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


def bunjang(q):
    r = requests.get(
        "https://api.bunjang.co.kr/api/1/find_v2.json",
        params={"q": q, "order": "date", "page": 0, "n": 60, "req_ref": "search"},
        headers=UA,
        timeout=15,
    )
    out = []
    for p in r.json().get("list", []):
        pid = p["pid"]
        img = (p.get("product_image") or "").replace("{cnt}", "1").replace("{res}", "400")
        out.append(
            dict(
                id=f"bj{pid}",
                source="번개장터",
                title=p["name"],
                price=int(p["price"] or 0),
                images=[img] if img else [],
                url=f"https://m.bunjang.co.kr/products/{pid}",
                location=p.get("location", ""),
                seller="번개장터 판매자",
                description="",
            )
        )
    return out


def daangn(q):
    r = requests.get(
        "https://www.daangn.com/kr/buy-sell/",
        params={"search": q},
        headers=UA,
        timeout=15,
    )
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
    out = []
    if not m:
        return out
    data = json.loads(m.group(1))
    arts = data.get("props", {}).get("pageProps", {}).get("dehydratedState", {})

    def walk(o):
        if isinstance(o, dict):
            if "title" in o and "price" in o and "href" in o:
                yield o
            for v in o.values():
                yield from walk(v)
        elif isinstance(o, list):
            for v in o:
                yield from walk(v)

    for a in walk(arts):
        try:
            out.append(
                dict(
                    id="dg" + re.sub(r"\W", "", a["href"])[-12:],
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
    return out


def joongna(q):
    r = requests.post(
        "https://search-api.joongna.com/v3/search/all",
        json={
            "searchWord": q,
            "page": 1,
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
            **UA,
            "Content-Type": "application/json",
            "Origin": "https://web.joongna.com",
            "Referer": "https://web.joongna.com/",
        },
        timeout=15,
    )
    out = []
    for p in r.json().get("data", {}).get("items", []):
        seq = p["seq"]
        out.append(
            dict(
                id=f"jn{seq}",
                source="중고나라",
                title=p["title"],
                price=int(p["price"] or 0),
                images=[p["url"]] if p.get("url") else [],
                url=f"https://web.joongna.com/product/{seq}",
                location="",
                seller="중고나라 판매자",
                description="",
            )
        )
    return out


def joongna_detail(url):
    """중고나라 상세 페이지(https://web.joongna.com/product/{seq})에서 판매자·제목·내용·이미지 추출.
    웹 구조가 바뀌면 이 함수만 수정하면 됨.
    """
    m_seq = re.search(r"/product/(\d+)", url)
    seq_num = int(m_seq.group(1)) if m_seq else None

    r = requests.get(
        url,
        headers={**UA, "Referer": "https://web.joongna.com/"},
        timeout=15,
    )
    r.raise_for_status()
    html = r.text

    detail = {}

    # 1) __NEXT_DATA__ 내 상품 객체 탐색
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

    # 2) OpenGraph 메타태그 fallback
    if not detail.get("title"):
        m_og_t = re.search(r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\'](.*?)["\']', html, re.I)
        if m_og_t:
            detail["title"] = m_og_t.group(1).strip()

    if not detail.get("description"):
        m_og_d = re.search(r'<meta[^>]+property=["\']og:description["\'][^>]+content=["\'](.*?)["\']', html, re.I)
        if m_og_d and m_og_d.group(1).strip():
            detail["description"] = m_og_d.group(1).strip()

    if not detail.get("images"):
        m_og_i = re.findall(r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\'](https?://[^"\']+)["\']', html, re.I)
        if m_og_i:
            detail["images"] = list(dict.fromkeys(m_og_i))

    # 3) HTML 본문 내 상품 이미지 URL 보완 (CDN 이미지 패턴)
    if not detail.get("images"):
        cdn_imgs = re.findall(
            r'https?://[a-zA-Z0-9.-]*(?:joongna|jnimg|cdn)[a-zA-Z0-9./_-]*(?:\.jpg|\.jpeg|\.png|\.webp)',
            html,
            re.I,
        )
        filtered = [u for u in dict.fromkeys(cdn_imgs) if "logo" not in u.lower() and "icon" not in u.lower()]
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


def market_price(title):
    t = title.lower()
    for k, v in MARKET.items():
        if all(w in t for w in k.replace("닌텐도 ", "").split()):
            return v
    return 0


def main():
    found = {}
    for q in MARKET:
        for fn in (bunjang, daangn, joongna):
            try:
                for it in fn(q):
                    found[it["id"]] = it
            except Exception as e:
                print(f"[skip] {fn.__name__} '{q}': {e}")
            time.sleep(1.5)

    good = []
    for it in found.values():
        if any(w in it["title"] for w in BAD_WORDS) or it["price"] < MIN_PRICE:
            continue
        mp = market_price(it["title"])
        if mp and mp - it["price"] >= MIN_PROFIT:
            it.update(market_price=mp, deal_count=0, manner=0)
            try:
                enrich_detail(it)
                time.sleep(1.0)
            except Exception as e:
                print(f"[detail-skip] {it['id']} {it['url']}: {e}")
            good.append(it)

    good.sort(key=lambda x: x["market_price"] - x["price"], reverse=True)
    json.dump(good, open("items.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"{len(good)}개 저장")


if __name__ == "__main__":
    main()
