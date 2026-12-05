"""
성분 검색기 API — /ingredient/*
================================

SSO'S HUB `🧪 성분 검색기`(ingredient.html)가 쓰는 엔드포인트에요.

  GET  /ingredient/search-product?q=&field=cosmetic|food|supplement|drug&limit=
        제품명 검색 → 전성분/원재료 목록 · 핵심 성분 배지 · (의약품) 효능·용법·주의사항
  GET  /ingredient/search-by-ingredient?q=&field=&limit=
        성분명 검색 → 성분 사전 카드 + 그 성분이 든 제품 목록
  GET  /ingredient/analyze?text=&field=
        전성분 텍스트 분석 (POST /ingredient/analyze 도 같은 일을 해요)
  GET  /ingredient/status
        어떤 공개 자료를 쓰는지 · 지금 연결되는지

자료 순서
  화장품      Open Beauty Facts → 성분 사전 → 한국 제품 시드
  식품        Open Food Facts(Search-a-licious) → 성분 사전 → 한국 제품 시드
  영양제      Open Food Facts → 성분 사전 → 한국 제품 시드
  의약품      식약처 의약품안전나라(nedrug.mfds.go.kr) 실시간 검색 + 상세(효능효과·용법용량·주의사항)

API 키가 필요 없는 공개 자료만 씁니다.
"""

from __future__ import annotations

import gzip
import html as _html
import json
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor

from fastapi import APIRouter, HTTPException, Query
from fastapi.responses import JSONResponse

from ingredient_data import ALIAS_EXTRA, DEMOS, INGREDIENTS, KEY_INGREDIENTS, SEED_PRODUCTS

router = APIRouter()

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/125.0 Safari/537.36")
FIELDS = ("cosmetic", "food", "supplement", "drug")
FIELD_LABEL = {"cosmetic": "화장품", "food": "식품", "supplement": "영양제", "drug": "의약품"}

# ------------------------------------------------------------
# 작은 캐시 (같은 검색을 다시 하면 외부 요청을 아낀다)
# ------------------------------------------------------------
_CACHE: dict[str, tuple[float, object]] = {}
_CACHE_LOCK = threading.Lock()


def _cache_get(key: str, ttl: float):
    with _CACHE_LOCK:
        hit = _CACHE.get(key)
    if not hit:
        return None
    at, value = hit
    if time.time() - at > ttl:
        return None
    return value


def _cache_put(key: str, value):
    with _CACHE_LOCK:
        if len(_CACHE) > 400:
            _CACHE.clear()
        _CACHE[key] = (time.time(), value)
    return value


def _get(url: str, timeout: int = 9, accept: str = "application/json"):
    req = urllib.request.Request(url, headers={
        "User-Agent": UA,
        "Accept": accept,
        "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.8",
    })
    with urllib.request.urlopen(req, timeout=timeout) as res:
        raw = res.read()
        if (res.headers.get("Content-Encoding") or "").lower() == "gzip":
            raw = gzip.decompress(raw)
        enc = res.headers.get("Content-Type", "")
        charset = "utf-8"
        m = re.search(r"charset=([\w-]+)", enc)
        if m:
            charset = m.group(1)
        return raw.decode(charset, "ignore")


def _get_json(url: str, timeout: int = 9):
    return json.loads(_get(url, timeout, "application/json"))


# ------------------------------------------------------------
# 성분 사전
# ------------------------------------------------------------
def _norm(s: str) -> str:
    s = _html.unescape(str(s or ""))
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"\s+", "", s)
    return s.lower().strip(" .,:：·-*")


_INDEX: dict[str, dict] = {}
_ALIAS: dict[str, dict] = {}
_KEY_ORDER = sorted(KEY_INGREDIENTS, key=len, reverse=True)


def _build_index():
    for row in INGREDIENTS:
        name, en, role, level, flags, desc, fields, aliases = row
        entry = {
            "name": name, "en": en, "role": role, "level": level,
            "allergy": "a" in flags, "avoid": "v" in flags,
            "desc": desc, "fields": fields,
        }
        _INDEX[_norm(name)] = entry
        for alias in [a for a in str(aliases or "").split(",") if a.strip()]:
            _ALIAS.setdefault(_norm(alias), entry)
        if en:
            _ALIAS.setdefault(_norm(en), entry)
    for alias, target in ALIAS_EXTRA.items():
        hit = _INDEX.get(_norm(target))
        if hit:
            _ALIAS.setdefault(_norm(alias), hit)


_build_index()


def _lookup(name: str):
    key = _norm(name)
    if not key:
        return None
    if key in _INDEX:
        return _INDEX[key]
    if key in _ALIAS:
        return _ALIAS[key]
    # 이름이 조금 더 길게 적힌 경우 (예: '퓨시드산수화물')
    for k, entry in _INDEX.items():
        if len(k) >= 2 and (key.startswith(k) or key.endswith(k)):
            return entry
    for k, entry in _ALIAS.items():
        if len(k) >= 3 and k in key:
            return entry
    return None


def _ingredient_view(name: str, amount: str = "") -> dict:
    hit = _lookup(name)
    clean = re.sub(r"\s+", " ", str(name or "")).strip()
    if hit:
        out = dict(hit)
        out["known"] = True
    else:
        out = {"name": clean, "en": "", "role": "", "level": "unknown",
               "allergy": False, "avoid": False,
               "desc": "아직 사전에 없는 성분이에요. 이름으로 더 찾아볼 수 있어요.",
               "fields": "", "known": False}
    out["label"] = clean
    if amount:
        out["amount"] = amount
    return out


# ------------------------------------------------------------
# 전성분 텍스트 읽기
# ------------------------------------------------------------
_AMOUNT = re.compile(r"(\d+(?:[.,]\d+)?)\s*(%|mg|g|ml|IU|CFU|억|밀리그램|그램|미리그램)", re.I)


def _split_text(text: str) -> list[tuple[str, str]]:
    """쉼표·줄바꿈·가운뎃점으로 나누되 '1,2-헥산다이올'처럼 숫자 사이 쉼표는 지킨다."""
    text = _html.unescape(str(text or ""))
    text = text.replace("\u00a0", " ").replace("\r", "\n")
    text = re.sub(r"(?i)^\s*(전\s*성\s*분|원\s*재\s*료\s*명|원\s*재\s*료|ingredients?)\s*[:：]?\s*", "", text.strip())
    parts = re.split(r",(?!\d)|[\n;、|•]", text)
    out: list[tuple[str, str]] = []
    seen = set()
    for raw in parts:
        item = re.sub(r"\s+", " ", raw).strip(" .·-–—*")
        if not item:
            continue
        amount = ""
        m = _AMOUNT.search(item)
        if m:
            amount = (m.group(1) + m.group(2)).replace(" ", "")
            if m.group(2) == "%":
                item = (item[:m.start()] + item[m.end():]).strip(" ,")
        item = re.sub(r"^[\d]+[).]\s*", "", item)
        if len(item) < 1 or len(item) > 60:
            continue
        key = _norm(item)
        if not key or key in seen:
            continue
        seen.add(key)
        out.append((item, amount))
        if len(out) >= 80:
            break
    return out


def _key_badges(field: str, items: list[tuple[str, str]], name: str = "") -> list[dict]:
    """카드 맨 위에 강조할 핵심 성분 배지 — 함량(%)·mg 이 있으면 그 값을 같이."""
    badges: list[dict] = []
    used = set()
    for idx, (label, amount) in enumerate(items):
        key = _norm(label)
        is_key = any(_norm(k) in key for k in _KEY_ORDER[:40])
        if not (amount or (is_key and idx < 3)):
            continue
        if key in used:
            continue
        used.add(key)
        show = re.sub(r"\([^)]*\)", "", label).strip()
        badges.append({"label": show, "value": amount})
        if len(badges) >= 3:
            break
    if not badges and field == "food" and items:
        badges.append({"label": "주원료", "value": re.sub(r"\([^)]*\)", "", items[0][0]).strip()})
    if not badges and field == "drug" and name:
        inner = re.search(r"\(([^)]+)\)", name)
        if inner:
            badges.append({"label": "주성분", "value": inner.group(1)})
    return badges


def _counts(items: list[dict]) -> dict:
    c = {"safe": 0, "caution": 0, "risk": 0, "unknown": 0, "total": len(items)}
    for it in items:
        lv = it.get("level") or "unknown"
        c[lv] = c.get(lv, 0) + 1
    return c


# ------------------------------------------------------------
# 공개 자료 ① Open Beauty Facts / Open Food Facts
# ------------------------------------------------------------
def _obf_search(q: str, limit: int):
    """Open Beauty Facts 공개 검색 (search_terms 로 실제 걸러 주는 cgi 경로를 써요)."""
    key = "obf:" + q + str(limit)
    data = _cache_get(key, 1800)
    if data is not None:
        return data
    products: list[dict] = []
    try:
        url = ("https://world.openbeautyfacts.org/cgi/search.pl?"
               + urllib.parse.urlencode({
                   "search_terms": q, "search_simple": 1, "action": "process",
                   "json": 1, "page_size": max(limit * 3, 12),
               }))
        products = (_get_json(url) or {}).get("products") or []
    except Exception:
        products = []
    if not products:
        try:
            url = ("https://world.openbeautyfacts.org/api/v2/search?"
                   + urllib.parse.urlencode({
                       "search_terms": q, "page_size": max(limit * 2, 10),
                       "fields": "code,product_name,brands,ingredients_text,ingredients_text_ko,"
                                 "quantity,image_small_url,url,categories_tags",
                   }))
            products = (_get_json(url) or {}).get("products") or []
        except Exception:
            products = []
    return _cache_put(key, products)


_OFF_FIELDS = ("code,product_name,brands,ingredients_text,ingredients_text_ko,quantity,"
               "image_small_url,url,nutriments,countries_tags")


def _off_search(q: str, limit: int):
    key = "off:" + q + str(limit)
    data = _cache_get(key, 1800)
    if data is not None:
        return data
    hits = []
    try:
        url = ("https://search.openfoodfacts.org/search?"
               + urllib.parse.urlencode({"q": q, "page_size": max(limit * 2, 10),
                                         "fields": _OFF_FIELDS}))
        hits = (_get_json(url) or {}).get("hits") or []
    except Exception:
        hits = []
    if not hits:
        try:
            url = ("https://world.openfoodfacts.org/api/v2/search?"
                   + urllib.parse.urlencode({"search_terms": q,
                                             "page_size": max(limit * 2, 10),
                                             "fields": _OFF_FIELDS}))
            hits = (_get_json(url) or {}).get("products") or []
        except Exception:
            hits = []
    return _cache_put(key, hits)


def _product_from_open(field: str, p: dict) -> dict | None:
    name = (p.get("product_name") or p.get("product_name_ko") or "").strip()
    brands = (p.get("brands") or "").strip()
    if isinstance(brands, list):
        brands = ", ".join([str(b) for b in brands[:2]])
    text = (p.get("ingredients_text_ko") or p.get("ingredients_text") or "").strip()
    if not name and not text:
        return None
    if not text:
        return {
            "id": "of-" + str(p.get("code") or name),
            "brand": brands or "제품",
            "name": name or "(이름 없음)",
            "meta": (p.get("quantity") or "").strip(),
            "source": "openbeautyfacts" if field == "cosmetic" else "openfoodfacts",
            "sourceLabel": "Open Beauty Facts" if field == "cosmetic" else "Open Food Facts",
            "url": p.get("url") or ("https://world.openbeautyfacts.org/product/" + str(p.get("code"))
                                    if field == "cosmetic" else
                                    "https://world.openfoodfacts.org/product/" + str(p.get("code"))),
            "image": p.get("image_small_url") or "",
            "ingredients": [],
            "missing": "이 제품은 공개 DB에 전성분이 아직 없어요.",
            "counts": {"safe": 0, "caution": 0, "risk": 0, "unknown": 0, "total": 0},
            "keyBadges": [],
        }
    pairs = _split_text(text)
    items = [_ingredient_view(n, a) for n, a in pairs]
    return {
        "id": "of-" + str(p.get("code") or name),
        "brand": brands or "제품",
        "name": name or "(이름 없음)",
        "meta": (p.get("quantity") or "").strip(),
        "source": "openbeautyfacts" if field == "cosmetic" else "openfoodfacts",
        "sourceLabel": "Open Beauty Facts" if field == "cosmetic" else "Open Food Facts",
        "url": p.get("url") or "",
        "image": p.get("image_small_url") or "",
        "ingredients": items,
        "keyBadges": _key_badges(field, pairs, name),
        "counts": _counts(items),
    }


# ------------------------------------------------------------
# 공개 자료 ② 식약처 의약품안전나라 (nedrug.mfds.go.kr)
# ------------------------------------------------------------
def _clean_html(fragment: str) -> str:
    s = re.sub(r"<!--.*?-->", " ", fragment, flags=re.S)
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</(p|div|li|tr|h\d)>", "\n", s)
    s = re.sub(r"<[^>]+>", " ", s)
    s = _html.unescape(s).replace("\xa0", " ")
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n\s*\n+", "\n", s)
    return s.strip()


def _short(text: str, limit: int = 900) -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    if len(text) <= limit:
        return text
    cut = text[:limit]
    dot = max(cut.rfind(". "), cut.rfind("다. "))
    if dot > limit * 0.5:
        cut = cut[:dot + 1]
    return cut.strip()


def _nedrug_search(q: str, by: str, limit: int):
    key = "ned:" + by + ":" + q
    hit = _cache_get(key, 900)
    if hit is not None:
        return hit
    param = "ingrName1" if by == "ingredient" else "itemName"
    url = ("https://nedrug.mfds.go.kr/searchDrug?"
           + urllib.parse.urlencode({"searchYn": "Y", param: q}))
    page = _get(url, timeout=12, accept="text/html")
    rows = []
    for tr in re.findall(r"<tr>(.*?)</tr>", page, flags=re.S):
        m = re.search(r'getItemDetail\?itemSeq=(\d+)[^>]*>(.*?)</a>', tr, flags=re.S)
        if not m:
            continue
        seq = m.group(1)
        name = _clean_html(m.group(2))
        if not name:
            continue
        fields = {}
        for lm in re.finditer(r'<span class="s-th">([^<]{1,12})</span>\s*<span[^>]*>(.*?)</span>',
                              tr, flags=re.S):
            fields[lm.group(1).strip()] = _clean_html(lm.group(2))
        rows.append({
            "seq": seq,
            "name": name,
            "company": fields.get("업체명", ""),
            "main": fields.get("주성분", ""),
            "add": fields.get("첨가제", ""),
        })
        if len(rows) >= max(limit * 3, 12):
            break
    return _cache_put(key, rows)


def _drug_detail(seq: str) -> dict:
    key = "drugdet:" + seq
    hit = _cache_get(key, 86400)
    if hit is not None:
        return hit
    url = "https://nedrug.mfds.go.kr/pbp/CCBBB01/getItemDetail?itemSeq=" + str(seq)
    page = _get(url, timeout=14, accept="text/html")
    out = {}
    for doc, keep in (("_ee_doc", "efficacy"), ("_ud_doc", "dosage"), ("_nb_doc", "precautions")):
        m = re.search(r'id="' + doc + r'"[^>]*>(.*?)(?:</div>\s*</div>|\Z)', page, flags=re.S)
        out[keep] = _clean_html(m.group(1)) if m else ""
    out["url"] = url
    return _cache_put(key, out)


_NAME_DOSE = re.compile(r"(\d+(?:\.\d+)?)\s*(밀리그램|mg|그램|g|밀리리터|mL|ml|IU|%)", re.I)


def _drug_product(row: dict, with_detail: bool = True) -> dict:
    name = row["name"]
    inner = re.search(r"\(([^)]+)\)", name)
    main = row.get("main") or (inner.group(1) if inner else "")
    main_first = re.split(r"[,，]", main)[0].strip()
    dose = ""
    dm = _NAME_DOSE.search(name)
    if dm:
        dose = dm.group(1) + dm.group(2)
    ing = [_ingredient_view(main_first)] if main_first else []
    add = [a.strip() for a in re.split(r"[,，]", row.get("add") or "") if a.strip()]
    for a in add[:14]:
        ing.append(_ingredient_view(a))
    badges = []
    if main_first:
        badges.append({"label": re.sub(r"(수화물|나트륨|칼슘|염산염)$", "", main_first), "value": dose})
    if len(badges) < 2:
        badges.append({"label": "첨가제", "value": str(len(add)) + "개"})
    out = {
        "id": "drug-" + row["seq"],
        "brand": row.get("company") or "의약품",
        "name": name,
        "meta": ("주성분 · " + main) if main else "의약품",
        "source": "mfds",
        "sourceLabel": "식약처 의약품안전나라",
        "url": "https://nedrug.mfds.go.kr/pbp/CCBBB01/getItemDetail?itemSeq=" + row["seq"],
        "ingredients": ing,
        "keyBadges": badges,
        "counts": _counts(ing),
    }
    if with_detail:
        try:
            d = _drug_detail(row["seq"])
            out["efficacy"] = _short(d.get("efficacy", ""), 900)
            out["dosage"] = _short(d.get("dosage", ""), 700)
            out["precautions"] = _short(d.get("precautions", ""), 900)
        except Exception:
            out["efficacy"] = out["dosage"] = out["precautions"] = ""
            out["detailError"] = "상세 정보를 잠시 못 불러왔어요."
    return out


# ------------------------------------------------------------
# 시드 제품 검색
# ------------------------------------------------------------
def _seed_match(field: str, q: str):
    nq = _norm(q)
    tokens = [t for t in re.split(r"\s+", str(q).strip()) if t]
    scored = []
    for p in SEED_PRODUCTS:
        if p["field"] != field:
            continue
        hay = _norm(p["name"] + " " + p["brand"] + " " + " ".join(p.get("keywords", [])))
        score = 0
        if nq and nq in hay:
            score += 6
        for t in tokens:
            nt = _norm(t)
            if nt and nt in hay:
                score += 3 if len(nt) > 1 else 1
        if field == "food":
            for alias, canon in (("소세지", "소시지"),):
                if alias in nq and canon in hay:
                    score += 4
        if score:
            scored.append((score, p))
    scored.sort(key=lambda x: -x[0])
    return [p for _, p in scored]


def _seed_product(p: dict) -> dict:
    pairs = []
    for row in p.get("ing", []):
        if isinstance(row, (list, tuple)):
            pairs.append((str(row[0]), str(row[1]) if len(row) > 1 else ""))
        else:
            pairs.append((str(row), ""))
    items = [_ingredient_view(n, a) for n, a in pairs]
    return {
        "id": p["id"],
        "brand": p.get("brand", ""),
        "name": p.get("name", ""),
        "meta": p.get("meta", ""),
        "source": "curated",
        "sourceLabel": p.get("src", "제품 표시"),
        "url": p.get("url", ""),
        "ingredients": items,
        "keyBadges": _key_badges(p["field"], pairs, p.get("name", "")),
        "counts": _counts(items),
    }


# ------------------------------------------------------------
# 검색 조합
# ------------------------------------------------------------
def _dedupe(products: list[dict]) -> list[dict]:
    out, seen = [], set()
    for p in products:
        key = _norm(p.get("name", ""))[:24]
        if not key or key in seen:
            continue
        seen.add(key)
        out.append(p)
    return out


def _search_product(q: str, field: str, limit: int):
    q = (q or "").strip()
    if field == "drug":
        rows = _nedrug_search(q, "name", limit)
        uniq, seen = [], set()
        nq = _norm(q)
        for r in rows:
            if r["seq"] in seen:
                continue
            seen.add(r["seq"])
            uniq.append(r)
        def drug_rank(r):
            nm = r["name"]
            nn = _norm(nm)
            bulk = 1 if ("원료" in nm or "수입" in nm) else 0
            has_main = 0 if re.search(r"\([^)]+\)", nm) else 1
            form = 0 if re.search(r"(정|캡슐|연고|크림|시럽|겔|액|산|좌제|패치|주)", nm) else 1
            return (bulk, has_main, 0 if nq and nn.startswith(nq) else 1,
                    0 if nq and nq in nn else 1, form, len(nm))

        uniq.sort(key=drug_rank)
        top = uniq[:max(1, min(limit, 4))]
        with ThreadPoolExecutor(max_workers=4) as ex:
            products = list(ex.map(_drug_product, top))
        return products, ("식약처 의약품안전나라에서 실시간으로 찾았어요."
                          if products else "검색 결과가 없어요. 제품 이름을 조금 더 짧게 넣어 보세요.")

    products: list[dict] = []
    note = ""
    if field == "cosmetic":
        try:
            rows = _obf_search(q, limit)
            products = [x for x in (_product_from_open("cosmetic", p) for p in rows) if x]
        except Exception:
            note = "공개 화장품 DB가 잠시 응답하지 않았어요."
    else:
        try:
            rows = _off_search(q, limit)
            products = [x for x in (_product_from_open(field, p) for p in rows) if x]
        except Exception:
            note = "공개 식품 DB가 잠시 응답하지 않았어요."

    # 공개 DB가 엉뚱한 제품을 섞어 줄 때가 있어 검색어가 실제로 들어 있는 것만 남긴다
    tokens = [t for t in re.split(r"\s+", q) if len(t) >= 2]
    korean = bool(re.search(r"[가-힣]", q))

    def relevant(p):
        hay = _norm(p.get("name", "") + " " + p.get("brand", "") + " " +
                    " ".join(i["label"] for i in p.get("ingredients", [])))
        return any(_norm(t) in hay for t in tokens) if tokens else True

    if korean:
        # 한글 검색은 외국 제품 DB가 엉뚱한 결과를 섞어 주기 때문에 실제로 걸리는 것만 남긴다
        products = [p for p in products if relevant(p)]

    seeds = [_seed_product(p) for p in _seed_match(field, q)]
    merged = _dedupe(seeds + products)
    merged = merged[: max(limit, 4)]
    if not merged:
        note = note or "찾지 못했어요. 성분명으로 찾거나 전성분을 붙여넣어 보세요."
    return merged, note


def _search_by_ingredient(q: str, field: str, limit: int):
    q = (q or "").strip()
    hit = _lookup(q)
    if hit:
        card = {
            "name": hit["name"], "en": hit["en"], "role": hit["role"],
            "level": hit["level"], "desc": hit["desc"],
            "allergy": hit["allergy"], "avoid": hit["avoid"],
            "tags": [t for t in [hit["role"]] if t],
            "source": "dictionary",
            "known": True,
            "indication": "",
        }
    else:
        card = {
            "name": q, "en": "", "role": "", "level": "unknown",
            "desc": "아직 사전에 없는 성분이에요. 아래 제품 목록에서 단서를 찾아보세요.",
            "allergy": False, "avoid": False, "tags": [], "source": "", "known": False,
            "indication": "",
        }

    products: list[dict] = []
    note = ""

    if field == "drug":
        rows = _nedrug_search(q, "ingredient", limit)
        uniq, seen = [], set()
        for r in rows:
            if r["seq"] in seen:
                continue
            seen.add(r["seq"])
            uniq.append(r)
        # 완제품 → 이름에 성분이 들어간 것 → 원료 · 수입 순
        nq = _norm(q)

        def rank(r):
            nm = r["name"]
            bulk = 1 if ("원료" in nm or "수입" in nm) else 0
            form = 0 if re.search(r"(정|캡슐|연고|크림|시럽|겔|액|좌제|패치)", nm) else 1
            return (bulk, 0 if nq and nq in _norm(nm) else 1, form, len(nm))

        uniq.sort(key=rank)
        top = uniq[:max(1, min(limit, 6))]
        with ThreadPoolExecutor(max_workers=4) as ex:
            products = list(ex.map(lambda r: _drug_product(r, with_detail=False), top))
        if products:
            try:
                d = _drug_detail(top[0]["seq"])
                eff = _short(d.get("efficacy", ""), 700)
                card["indication"] = eff
                if not card["desc"] or card["level"] == "unknown":
                    card["desc"] = eff or card["desc"]
                if card["level"] == "unknown":
                    card["level"] = "safe"
            except Exception:
                pass
        return card, products, "식약처 의약품안전나라에서 유효성분으로 찾았어요."

    seeds = [_seed_product(p) for p in _seed_match(field, q)]
    live: list[dict] = []
    if field != "supplement":
        try:
            rows = (_obf_search(q, limit) if field == "cosmetic" else _off_search(q, limit))
            for p in rows:
                prod = _product_from_open(field, p)
                if not prod:
                    continue
                names = [_norm(i["label"]) for i in prod.get("ingredients", [])]
                if any(_norm(q) in n for n in names):
                    live.append(prod)
        except Exception:
            note = "공개 DB가 잠시 응답하지 않았어요."
    products = _dedupe(seeds + live)
    products = products[: max(limit, 4)]
    if not products and not note:
        note = "이 성분이 든 제품을 찾지 못했어요. 제품명으로 검색해 보세요."
    return card, products, note


def _analyze(text: str, field: str):
    pairs = _split_text(text)
    items = [_ingredient_view(n, a) for n, a in pairs]
    return items


# ------------------------------------------------------------
# 라우트
# ------------------------------------------------------------
def _check_field(field: str) -> str:
    f = (field or "cosmetic").strip().lower()
    if f not in FIELDS:
        raise HTTPException(status_code=400, detail="분야는 cosmetic · food · supplement · drug 중 하나예요.")
    return f


@router.get("/ingredient/search-product")
def ingredient_search_product(
    q: str = Query("", min_length=0, max_length=60),
    field: str = Query("cosmetic"),
    limit: int = Query(6, ge=1, le=12),
):
    f = _check_field(field)
    q = (q or "").strip()
    try:
        products, note = _search_product(q, f, limit)
    except Exception as exc:  # 외부 자료가 모두 막혔을 때도 앱은 살아 있게
        products, note = [], "검색 중 문제가 생겼어요: " + str(exc)[:80]
    return JSONResponse({
        "ok": True, "field": f, "fieldLabel": FIELD_LABEL[f], "query": q,
        "count": len(products), "results": products, "note": note, "demos": DEMOS[f],
    })


@router.get("/ingredient/search-by-ingredient")
def ingredient_search_by_ingredient(
    q: str = Query("", max_length=60),
    field: str = Query("cosmetic"),
    limit: int = Query(8, ge=1, le=12),
):
    f = _check_field(field)
    q = (q or "").strip()
    if not q:
        raise HTTPException(status_code=400, detail="찾을 성분 이름을 넣어 주세요.")
    try:
        card, products, note = _search_by_ingredient(q, f, limit)
    except Exception as exc:
        card, products, note = ({"name": q, "level": "unknown", "desc": "", "tags": [],
                                 "known": False}, [], "검색 중 문제가 생겼어요: " + str(exc)[:80])
    return JSONResponse({
        "ok": True, "field": f, "fieldLabel": FIELD_LABEL[f], "query": q,
        "ingredient": card, "count": len(products), "products": products,
        "note": note, "demos": DEMOS[f],
    })


@router.get("/ingredient/analyze")
def ingredient_analyze_get(
    text: str = Query("", max_length=6000),
    field: str = Query("cosmetic"),
):
    f = _check_field(field)
    if not (text or "").strip():
        raise HTTPException(status_code=400, detail="분석할 전성분을 붙여넣어 주세요.")
    items = _analyze(text, f)
    return JSONResponse({"ok": True, "field": f, "count": len(items),
                         "items": items, "counts": _counts(items)})


@router.post("/ingredient/analyze")
async def ingredient_analyze_post(body: dict):
    text = str((body or {}).get("text") or "")
    field = str((body or {}).get("field") or "cosmetic")
    f = _check_field(field)
    if not text.strip():
        raise HTTPException(status_code=400, detail="분석할 전성분을 붙여넣어 주세요.")
    items = _analyze(text, f)
    return JSONResponse({"ok": True, "field": f, "count": len(items),
                         "items": items, "counts": _counts(items)})


@router.get("/ingredient/status")
def ingredient_status():
    return JSONResponse({
        "ok": True,
        "fields": list(FIELDS),
        "sources": {
            "cosmetic": "Open Beauty Facts + 성분 사전 + 한국 제품 표시",
            "food": "Open Food Facts + 성분 사전 + 한국 제품 표시",
            "supplement": "성분 사전 + 한국 제품 표시 + Open Food Facts",
            "drug": "식약처 의약품안전나라 (nedrug.mfds.go.kr)",
        },
        "dictionary": len(INGREDIENTS),
        "seeds": len(SEED_PRODUCTS),
        "demos": DEMOS,
    })


# ------------------------------------------------------------
# app.py 가 그대로 불러 쓰는 함수 (라우터 등록이 안 되는 환경에서도 동작)
# ------------------------------------------------------------
def api_search_product(q: str, field: str, limit: int = 6) -> dict:
    f = field if field in FIELDS else "cosmetic"
    q = (q or "").strip()
    try:
        products, note = _search_product(q, f, limit)
    except Exception as exc:
        products, note = [], "검색 중 문제가 생겼어요: " + str(exc)[:80]
    return {"ok": True, "field": f, "fieldLabel": FIELD_LABEL[f], "query": q,
            "count": len(products), "results": products, "note": note, "demos": DEMOS[f]}


def api_search_ingredient(q: str, field: str, limit: int = 8) -> dict:
    f = field if field in FIELDS else "cosmetic"
    q = (q or "").strip()
    if not q:
        raise ValueError("찾을 성분 이름을 넣어 주세요.")
    try:
        card, products, note = _search_by_ingredient(q, f, limit)
    except Exception as exc:
        card, products, note = ({"name": q, "en": "", "role": "", "level": "unknown",
                                 "desc": "", "allergy": False, "avoid": False, "tags": [],
                                 "known": False, "indication": ""},
                                [], "검색 중 문제가 생겼어요: " + str(exc)[:80])
    return {"ok": True, "field": f, "fieldLabel": FIELD_LABEL[f], "query": q,
            "ingredient": card, "count": len(products), "products": products,
            "note": note, "demos": DEMOS[f]}


def api_analyze(text: str, field: str) -> dict:
    f = field if field in FIELDS else "cosmetic"
    items = _analyze(text or "", f)
    return {"ok": True, "field": f, "count": len(items), "items": items,
            "counts": _counts(items)}


def api_status() -> dict:
    return {
        "ok": True,
        "fields": list(FIELDS),
        "sources": {
            "cosmetic": "Open Beauty Facts + 성분 사전 + 한국 제품 표시",
            "food": "Open Food Facts + 성분 사전 + 한국 제품 표시",
            "supplement": "성분 사전 + 한국 제품 표시 + Open Food Facts",
            "drug": "식약처 의약품안전나라 (nedrug.mfds.go.kr)",
        },
        "dictionary": len(INGREDIENTS),
        "seeds": len(SEED_PRODUCTS),
        "demos": DEMOS,
    }
