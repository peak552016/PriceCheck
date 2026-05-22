"""
snkrdunk_scraper.py  (v6)
==========================
ตัวดึงราคาการ์ดจาก SNKRDUNK Global (snkrdunk.com/en/) — ราคาเป็น USD

อ้างอิง response จริงจาก DevTools:
  - /v1/apparels?productNumber=...                                → หา apparel_id + ชื่อ
  - /v1/apparels/{apparel_id}                                     → JPY data (usedMinPrice)
  - /en/v1/trading-cards/{apparel_id}/min-prices-by-conditions    → USD min ask by condition
  - /en/v1/trading-cards/{apparel_id}/used-listings?...           → USD listings (sold + active)

flow:
  1. หา apparel_id ผ่าน /v1/apparels?productNumber=...
  2. ดึง /v1/apparels/{id} → ได้ usedMinPrice (JPY)
  3. ดึง /en/v1/trading-cards/{id}/min-prices-by-conditions (USD by condition)
  4. ดึง /en/v1/trading-cards/{id}/used-listings filter isSold=true (USD by condition)

condition mapping:
  API คืน "PSA 10" (มี space) → ใน Excel ใช้ label "PSA10"
"""

from __future__ import annotations

import csv
import json
import logging
import random
import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# =============================================================================
# CONFIG — ปรับตรงนี้ที่เดียว
# =============================================================================

# URL หลักของ SNKRDUNK
BASE_URL = "https://snkrdunk.com"

# URL หน้า EN — ใช้สำหรับ link ใน Excel (ให้ผู้ใช้คลิกแล้วเปิดหน้า EN ได้)
EN_PAGE_URL_TPL = "https://snkrdunk.com/en/trading-cards/{id}"

# เว้นช่วงระหว่าง request กี่วินาที (random ระหว่าง 2 ค่า) — กันโดน block
MIN_DELAY = 1.5
MAX_DELAY = 3.0

# สลับ User-Agent ลด fingerprint
USER_AGENTS = [
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36",
]

# mapping: "API condition name" → "Excel label"
# API ใช้ "PSA 10" (มี space) แต่เราอยากแสดง "PSA10" ใน Excel
CONDITION_MAP = {
    "PSA 10": "PSA10",
    "A": "A",
    "B": "B",
}

# Condition ที่จะแสดงใน Excel (ตามลำดับใน rows)
TARGET_CONDITIONS = ["PSA10", "A", "B"]

# จำนวนราคา Last sold ต่อ condition
TOP_N_PER_CONDITION = 3


# =============================================================================
# DATA STRUCTURE
# =============================================================================

@dataclass
class CardPrice:
    """ข้อมูลราคาการ์ด 1 ใบ — จะถูกขยายเป็น 3 rows ใน Excel (PSA10/A/B)"""

    item_id: str            # รหัสจาก input CSV
    card_code: str          # รหัสการ์ดดิบ เช่น "SV8 132/106"
    apparel_id: Optional[int]  # SNKRDUNK ID
    name_en: Optional[str]     # ชื่อภาษาอังกฤษ
    jpy_min_price: Optional[int] = None   # ราคา min ขายมือสอง JPY จาก /v1/apparels/{id}
    shop_price: Optional[float] = None    # ราคาขายร้านล่าสุด (user กรอกใน input CSV)

    # min_prices_by_condition = ราคา ask ต่ำสุด USD แยกตาม condition
    # {"PSA10": 833, "A": 483, "B": 453}  (USD)
    # ถ้า condition ไหนไม่มี → ไม่มี key (จะ default เป็น None ใน Excel)
    min_prices_by_condition: dict = field(default_factory=dict)

    # last_sold_by_condition = ราคาขายล่าสุด 3 ตัว แยกตาม condition
    # {"PSA10": [849, 849, 849], "A": [566, None, None], "B": [None]*3}
    last_sold_by_condition: dict = field(default_factory=dict)

    currency: str = "USD"
    status: str = "ok"
    error_msg: Optional[str] = None


# =============================================================================
# HTTP SESSION
# =============================================================================

def build_session() -> requests.Session:
    """สร้าง session + retry policy + warm-up cookies จากหน้า /en/"""
    sess = requests.Session()

    # Retry: ลอง 3 ครั้งกับ 429/5xx, backoff 2 ทวีคูณ
    retry = Retry(
        total=3,
        backoff_factor=2.0,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    adapter = HTTPAdapter(max_retries=retry)
    sess.mount("https://", adapter)
    sess.mount("http://", adapter)

    sess.headers.update({
        "User-Agent": random.choice(USER_AGENTS),
        "Accept-Language": "en-US,en;q=0.9",
    })

    # warm-up — รับ session cookies จาก Cloudflare/Next.js
    try:
        sess.get(f"{BASE_URL}/en/", timeout=15)
    except requests.RequestException:
        pass

    return sess


def _headers_xhr() -> dict:
    """Header สำหรับ JSON API request"""
    return {
        "User-Agent": random.choice(USER_AGENTS),
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": f"{BASE_URL}/en/",
        "X-Requested-With": "XMLHttpRequest",
    }


def _sleep():
    """เว้นช่วงสุ่มก่อน request ถัดไป"""
    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))


# =============================================================================
# CARD CODE NORMALIZATION
# =============================================================================

def normalize_for_product_number(card_code: str) -> str:
    """แปลง card_code ให้ใช้กับ ?productNumber=...

    "SV8 132/106"  → "SV8-132"   (ตัด /106 ออก, ช่องว่างเป็น -)
    "SV-P 098"     → "SV-P-098"
    "OP05-119"     → "OP05-119"  (ไม่เปลี่ยน เพราะมี - อยู่แล้ว)
    """
    code = card_code.strip()
    if "/" in code:
        code = code.split("/")[0].strip()
    code = re.sub(r"\s+", "-", code)
    return code


def card_game_prefix(card_code: str) -> str:
    """เดา prefix เกมจาก card_code
    Pokemon TCG → "pkmn-tcg", One Piece TCG → "op-tcg"
    """
    head = card_code.strip().upper()
    if head.startswith(("OP", "EB", "ST")):
        return "op-tcg"
    return "pkmn-tcg"


# =============================================================================
# STEP 1: หา apparel_id จาก productNumber (เหมือนเดิม)
# =============================================================================

def find_apparel_id_via_product_number(session, card_code, logger):
    """ยิง /v1/apparels?productNumber=... → ได้ id + name

    คืน:
      ("hit",   {id, name_en})
      ("empty", None)
      ("error", "ข้อความ error")
    """
    norm = normalize_for_product_number(card_code)
    prefix = card_game_prefix(card_code)
    product_number = f"{prefix}-{norm}"
    url = f"{BASE_URL}/v1/apparels"
    params = {"productNumber": product_number}

    try:
        r = session.get(url, params=params, headers=_headers_xhr(), timeout=15)
    except requests.RequestException as e:
        return ("error", f"network: {e}")

    if r.status_code == 404:
        return ("empty", None)
    if r.status_code >= 400:
        return ("error", f"HTTP {r.status_code}")

    try:
        data = r.json()
    except ValueError:
        return ("error", "not json")

    # response อาจเป็น list หรือ dict
    if isinstance(data, list):
        items = data
    else:
        items = (data.get("apparels") or data.get("items")
                 or data.get("data") or [])
        if not items and (data.get("id") or data.get("apparelId")):
            items = [data]

    if not items:
        return ("empty", None)

    first = items[0]
    raw_name = first.get("name") or first.get("displayName") or ""
    # ตัด suffix "[code](set)" ที่ API ต่อท้ายเสมอ
    clean_name = re.sub(r"\s*\[.*", "", raw_name).strip() or None

    return ("hit", {
        "id": first.get("id") or first.get("apparelId"),
        "name_en": clean_name,
    })


def find_apparel_id_via_keyword_search(session, card_code, logger):
    """Fallback: ใช้ /en/v1/search?keyword=... สำหรับใบที่ productNumber หาไม่เจอ

    เช่น "SGG 020/019", "001/SV-P", "EB04-061", "OP05-119" ฯลฯ
    (การ์ดที่ไม่ใช่ Pokemon SV จะไม่มี productNumber)

    Response structure:
      {"streetwears": [{"id": 91178, "name": "Gengar VMAX: SA[SGG 020/019]...", ...}]}

    Note: ID ที่ได้คือ apparel_id ปกติ — ใช้กับ endpoint อื่นๆ ได้
    """
    url = f"{BASE_URL}/en/v1/search"
    params = {
        "keyword": card_code,
        "perPage": 21,
        "page": 1,
        "type": "",  # ว่างเปล่า ตามที่เห็นใน DevTools
    }

    try:
        r = session.get(url, params=params, headers=_headers_xhr(), timeout=15)
    except requests.RequestException as e:
        return ("error", f"network: {e}")

    if r.status_code >= 400:
        return ("error", f"HTTP {r.status_code}")

    try:
        data = r.json()
    except ValueError:
        return ("error", "not json")

    # response: {"streetwears": [...], "sneakers": [...], ...}
    items = data.get("streetwears") or []
    if not items:
        return ("empty", None)

    # หา item แรกที่ดูเหมือนการ์ดเดียวกัน
    # heuristic: card_code ปรากฏใน name (เช่น "[SGG 020/019]")
    code_clean = card_code.strip()
    best = None
    for item in items:
        name = item.get("name") or ""
        # ถ้า name มี "[card_code]" เป็น exact match
        if f"[{code_clean}]" in name:
            best = item
            break
    # ไม่มี exact match → ใช้ตัวแรก
    if best is None:
        best = items[0]

    raw_name = best.get("name") or ""
    clean_name = re.sub(r"\s*\[.*", "", raw_name).strip() or None

    return ("hit", {
        "id": best.get("id"),
        "name_en": clean_name,
    })


def find_apparel_id(session, card_code, logger):
    """Strategy รวม:
      1. ลอง productNumber ก่อน (เร็วและแม่นยำ สำหรับ Pokemon SV)
      2. ถ้าไม่เจอ → fallback ใช้ keyword search (รองรับการ์ดทุกเซต)
    """
    kind, payload = find_apparel_id_via_product_number(session, card_code, logger)
    if kind == "hit":
        return kind, payload

    # ถ้า empty หรือ error ลองหา fallback
    if kind == "empty":
        logger.info("  productNumber not found, trying keyword search...")
    elif kind == "error":
        logger.info("  productNumber failed (%s), trying keyword search...", payload)

    _sleep()
    return find_apparel_id_via_keyword_search(session, card_code, logger)


# =============================================================================
# STEP 1b: ดึง JPY detail จาก /v1/apparels/{id}
# =============================================================================

def fetch_apparel_detail(session, apparel_id, logger):
    """ยิง /v1/apparels/{id} → ได้ usedMinPrice (JPY)

    Response มี field สำคัญ:
      - usedMinPrice:  58000      → ราคา min ขายมือสอง (JPY)
      - usedListingCount: 136
      - minPrice: 0               → regular price (ใหม่)

    คืน: {"jpy_min_price": 58000}  หรือ {} ถ้าดึงไม่ได้
    """
    url = f"{BASE_URL}/v1/apparels/{apparel_id}"

    try:
        r = session.get(url, headers=_headers_xhr(), timeout=15)
        if r.status_code != 200:
            logger.warning("apparel detail HTTP %s id=%s", r.status_code, apparel_id)
            return {}
        data = r.json()
    except (requests.RequestException, ValueError) as e:
        logger.warning("apparel detail failed id=%s err=%s", apparel_id, e)
        return {}

    return {
        "jpy_min_price": data.get("usedMinPrice"),
    }


# =============================================================================
# STEP 2: ดึง min-prices-by-conditions
# =============================================================================

def fetch_min_prices_by_conditions(session, apparel_id, logger):
    """ยิง /en/v1/trading-cards/{id}/min-prices-by-conditions
    → ดึงราคา ask ต่ำสุดต่อ condition

    Response structure (จาก DevTools):
      {"conditionPrices": [
          {"conditionId": 22, "conditionName": "PSA 10", "minPrice": 833, ...},
          {"conditionId": 18, "conditionName": "A", "minPrice": 483, ...},
          ...
      ]}

    คืน: {"PSA10": 833, "A": 483, "B": 453}  (key เป็น label จาก CONDITION_MAP)
    """
    url = f"{BASE_URL}/en/v1/trading-cards/{apparel_id}/min-prices-by-conditions"

    try:
        r = session.get(url, headers=_headers_xhr(), timeout=15)
        if r.status_code != 200:
            logger.warning("min-prices HTTP %s id=%s", r.status_code, apparel_id)
            return {}
        data = r.json()
    except (requests.RequestException, ValueError) as e:
        logger.warning("min-prices failed id=%s err=%s", apparel_id, e)
        return {}

    result = {}
    for cp in data.get("conditionPrices", []):
        cond_name_api = cp.get("conditionName")  # เช่น "PSA 10"
        # map "PSA 10" → "PSA10" (Excel label)
        cond_label = CONDITION_MAP.get(cond_name_api)
        if cond_label and cp.get("minPrice"):
            result[cond_label] = int(cp["minPrice"])
    return result


# =============================================================================
# STEP 3: ดึง used-listings → filter เฉพาะ isSold=true
# =============================================================================

def fetch_used_listings(session, apparel_id, logger, per_page=50):
    """ยิง /en/v1/products/SW---{id}/used-listings → listings ทั้งที่ขายแล้ว+ยังขายอยู่

    Response structure:
      {"usedListings": [
          {"id": ..., "priceAmount": 566, "condition": "A",
           "isSold": true, "version": 2, ...},
          ...
      ], "product": {"id": ..., "name": ..., "code": "SW---408333"}}

    Note: URL ใช้ product code "SW---{apparel_id}" ไม่ใช่ apparel_id ตรงๆ
          (พบจาก inspect DevTools รอบที่ผ่านมา)

    คืน list ของ {price, condition (mapped label), is_sold}
    """
    # product code format: "SW---{apparel_id}" (3 dashes)
    product_code = f"SW---{apparel_id}"
    url = f"{BASE_URL}/en/v1/products/{product_code}/used-listings"

    # query params (ชื่อ exact ตาม DevTools):
    # - perPage      = จำนวนต่อหน้า
    # - page         = หน้าที่
    # - sortType     = latest (เรียงใหม่→เก่า)
    # - isOnlyOnSale = false (รวมทั้งที่ขายไปแล้วและยังขายอยู่)
    params = {
        "perPage": per_page,
        "page": 1,
        "sortType": "latest",
        "isOnlyOnSale": "false",
    }

    try:
        r = session.get(url, params=params, headers=_headers_xhr(), timeout=15)
        if r.status_code != 200:
            logger.warning("used-listings HTTP %s id=%s", r.status_code, apparel_id)
            return []
        data = r.json()
    except (requests.RequestException, ValueError) as e:
        logger.warning("used-listings failed id=%s err=%s", apparel_id, e)
        return []

    # normalize ทุก record
    out = []
    for item in data.get("usedListings", []):
        price = item.get("priceAmount")
        cond_api = item.get("condition")  # "PSA 10", "A", "B", ...
        cond_label = CONDITION_MAP.get(cond_api)  # → "PSA10"/"A"/"B" หรือ None
        is_sold = item.get("isSold", False)
        if price and cond_label:
            out.append({
                "price": int(price),
                "condition": cond_label,
                "is_sold": is_sold,
            })
    return out


def filter_last_sold(listings, target_conditions, top_n):
    """เอาเฉพาะรายการที่ขายแล้ว (isSold=true) แยกตาม condition เอา top_n ล่าสุด

    Args:
        listings: list จาก fetch_used_listings (เรียงจากใหม่ → เก่า)
        target_conditions: ["PSA10", "A", "B"]
        top_n: 3

    Returns:
        {"PSA10": [849, 849, 849], "A": [566, None, None], "B": [None]*3}
    """
    result = {}
    for cond in target_conditions:
        # filter เฉพาะ isSold=True ของ condition นี้
        matches = [item["price"] for item in listings
                   if item["condition"] == cond and item["is_sold"]]
        # เอา top_n ล่าสุด (listings เรียงจากใหม่ → เก่า โดย sortType=latest)
        prices = matches[:top_n]
        # pad ด้วย None ถ้าได้น้อยกว่า top_n
        while len(prices) < top_n:
            prices.append(None)
        result[cond] = prices
    return result


# =============================================================================
# ORCHESTRATION — scrape การ์ด 1 ใบ
# =============================================================================

def scrape_one(session, item_id, card_code, id_cache, logger):
    """Scrape การ์ด 1 ใบ — รวมทุกขั้นตอน"""

    # ----- ขั้น 1: หา apparel_id (cache ถ้าเคยเจอแล้ว) -----
    cached = id_cache.get(card_code)
    if cached:
        apparel_id = cached["apparel_id"]
        name_en = cached.get("name_en")
    else:
        # ใช้ strategy รวม: productNumber ก่อน → fallback keyword search
        kind, payload = find_apparel_id(session, card_code, logger)
        _sleep()
        if kind == "empty":
            return CardPrice(
                item_id=item_id, card_code=card_code,
                apparel_id=None, name_en=None,
                status="not_found",
                error_msg="search returned 0 results")
        if kind == "error":
            return CardPrice(
                item_id=item_id, card_code=card_code,
                apparel_id=None, name_en=None,
                status="error",
                error_msg=f"search failed: {payload}")

        apparel_id = payload["id"]
        name_en = payload["name_en"]
        id_cache[card_code] = {"apparel_id": apparel_id, "name_en": name_en}

    # ----- ขั้น 2: ดึง JPY detail จาก /v1/apparels/{id} -----
    apparel_detail = fetch_apparel_detail(session, apparel_id, logger)
    _sleep()
    jpy_min_price = apparel_detail.get("jpy_min_price")

    # ----- ขั้น 3: ดึง min-prices-by-conditions (USD) -----
    min_prices = fetch_min_prices_by_conditions(session, apparel_id, logger)
    _sleep()

    # ----- ขั้น 4: ดึง used-listings → filter เฉพาะที่ขายแล้ว (USD) -----
    listings = fetch_used_listings(session, apparel_id, logger, per_page=50)
    _sleep()
    last_sold = filter_last_sold(listings, TARGET_CONDITIONS, TOP_N_PER_CONDITION)

    # ----- ตรวจ status -----
    has_any = bool(min_prices) or bool(jpy_min_price) or any(
        p is not None for prices in last_sold.values() for p in prices
    )
    status = "ok" if has_any else "error"

    return CardPrice(
        item_id=item_id, card_code=card_code,
        apparel_id=apparel_id, name_en=name_en,
        jpy_min_price=jpy_min_price,
        min_prices_by_condition=min_prices,
        last_sold_by_condition=last_sold,
        status=status,
        error_msg=None if status == "ok" else "no price data found",
    )


# =============================================================================
# CACHE I/O
# =============================================================================

def load_id_cache(path: Path) -> dict:
    """โหลด id_cache.json — ไม่มีคืน dict ว่าง"""
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def save_id_cache(path: Path, cache: dict):
    """บันทึก cache เป็น JSON"""
    path.write_text(json.dumps(cache, ensure_ascii=False, indent=2),
                    encoding="utf-8")


# =============================================================================
# MAIN ENTRY (เรียกจาก run_daily.py)
# =============================================================================

def scrape_all(input_csv: Path, id_cache_path: Path,
               logger: logging.Logger):
    """Scrape การ์ดทุกใบใน input_csv

    คืน tuple (results, timing_info)
      results = list ของ CardPrice
      timing_info = {"total_seconds": float, "avg_seconds": float, "count": int}
    """
    import time as _time
    session = build_session()
    cache = load_id_cache(id_cache_path)
    results: list[CardPrice] = []

    with open(input_csv, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))

    total = len(rows)
    logger.info("starting scrape: %d cards", total)

    # เริ่มจับเวลารวม
    t_start = _time.monotonic()
    scraped_count = 0

    for i, row in enumerate(rows, 1):
        item_id = (row.get("item_id") or "").strip()
        card_code = (row.get("card_code") or "").strip()
        if not card_code:
            continue

        # อ่านราคาขายร้านล่าสุด (column ที่ user กรอกเอง)
        # รองรับหลายชื่อ column: "shop_price", "ราคาขายร้านล่าสุด", "shop_last_price"
        shop_price = None
        for key in ("shop_price", "shop_last_price", "ราคาขายร้านล่าสุด",
                    "Shop Price", "last_shop_price"):
            val = (row.get(key) or "").strip()
            if val:
                try:
                    # ลบ comma และสัญลักษณ์สกุลเงิน
                    shop_price = float(val.replace(",", "").replace("฿", "")
                                       .replace("$", "").replace("¥", "").strip())
                    break
                except ValueError:
                    pass

        logger.info("[%d/%d] item=%s code=%s", i, total, item_id, card_code)
        cp = scrape_one(session, item_id, card_code, cache, logger)
        cp.shop_price = shop_price  # แนบราคาร้านล่าสุดเข้าไป
        results.append(cp)
        scraped_count += 1

        # log ผลย่อ
        cond_summary = " | ".join(
            f"{c}=min:${cp.min_prices_by_condition.get(c, '-')}/"
            f"sold:${cp.last_sold_by_condition.get(c, [None]*3)[0] or '-'}"
            for c in TARGET_CONDITIONS
        )
        logger.info("  -> id=%s name=%s JPY=¥%s USD[%s] status=%s",
                    cp.apparel_id,
                    (cp.name_en or "")[:30],
                    cp.jpy_min_price or '-',
                    cond_summary,
                    cp.status)

        # save cache ทุก 25 ใบ
        if i % 25 == 0:
            save_id_cache(id_cache_path, cache)

    save_id_cache(id_cache_path, cache)

    # คำนวณเวลา
    total_seconds = _time.monotonic() - t_start
    avg_seconds = (total_seconds / scraped_count) if scraped_count else 0.0
    timing_info = {
        "total_seconds": total_seconds,
        "avg_seconds": avg_seconds,
        "count": scraped_count,
    }
    logger.info("timing: total=%.1fs avg=%.1fs/card count=%d",
                total_seconds, avg_seconds, scraped_count)

    return results, timing_info
