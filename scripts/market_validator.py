#!/usr/bin/env python3
"""
Post-registry market-price validator, structured offer evaluator, Pareto scope calculator,
and queue exporter for kac-audit.

Supports:
- Structured v2 market_prices.json (items[] / by_id{}) with per-offer supplier, URL,
  price_vat, unit (plus optional explicit pack_qty conversion), checked_at (<= audit_date),
  and programmatic average/range/note generation.
- Five explicit search statuses (+ outside_pareto / skipped_by_mode for pareto/none modes):
    verified        -> 🟢 Проверено (>= 3 independent sellers/base domains -> cell fill H/I/L)
    partial         -> 🟡 Частично проверено (1-2 valid offers -> no cell fill)
    on_request      -> 🟠 Цена по запросу (requires evidence_url -> no cell fill)
    not_found       -> 🔴 Цена не найдена (requires queries[] + note/result + checked_at -> no cell fill)
    not_searched    -> ⚪ Поиск не выполнен (blocks release under --strict-coverage)
    outside_pareto  -> ➖ Вне отсечки Парето (only in --market-scope pareto for idx > pareto_count)
    skipped_by_mode -> ➖ Проверка отключена (only in --market-scope none)
- Legacy v1 format (by_pos / by_name / unverified_by_pos / bespoke_rules) ONLY when
  --strict-coverage is NOT enabled (and invalid entries never receive 'verified' or a price).
"""
from __future__ import annotations

import hashlib
import json
import math
import os
import re
from datetime import datetime, timedelta
from urllib.parse import urlparse

MARKET_STATUS_LABELS = {
    "verified": "🟢 Проверено",
    "partial": "🟡 Частично проверено",
    "on_request": "🟠 Цена по запросу",
    "not_found": "🔴 Цена не найдена",
    "not_searched": "⚪ Поиск не выполнен",
    "outside_pareto": "➖ Вне отсечки Парето",
    "skipped_by_mode": "➖ Проверка отключена",
}

DOCUMENTED_STATUSES = frozenset({"verified", "partial", "on_request", "not_found"})
VALID_EXPLICIT_STATUSES = frozenset({"verified", "partial", "on_request", "not_found", "not_searched"})

_TWO_LEVEL_SUFFIXES = frozenset({
    "spb.ru", "msk.ru", "com.ru", "org.ru", "net.ru", "pp.ru", "edu.ru", "gov.ru",
    "co.uk", "org.uk", "ac.uk", "com.ua", "org.ua", "net.ua",
    "com.kz", "org.kz", "com.by", "com.cn", "co.jp", "com.au", "com.tr",
})

_SEARCH_ENGINE_DOMAINS = frozenset({
    "yandex.ru", "ya.ru", "yandex.com", "yandex.by", "yandex.kz",
    "google.com", "google.ru", "bing.com", "duckduckgo.com", "rambler.ru",
})

_SUPPLIER_PREFIX_RE = re.compile(
    r"^(?:ооо|зао|оао|пао|ао|ип|тд|гк|нпо|нпф|пк|ск|фирма|компания|торговый\s+дом|группа\s+компаний)\b\s*",
    re.IGNORECASE,
)

_URL_DOMAIN_RE = re.compile(
    r"https?://([a-zA-Z0-9а-яА-ЯёЁ-]+(?:\.[a-zA-Z0-9а-яА-ЯёЁ-]+)+)",
    re.IGNORECASE,
)
_BARE_DOMAIN_RE = re.compile(
    r"(?<![@/\w.-])(?:www\.)?([a-zA-Z0-9а-яА-ЯёЁ-]+(?:\.[a-zA-Z0-9а-яА-ЯёЁ-]+)*\."
    r"(?:ru|su|rf|com|net|org|shop|pro|market|store|online|info|biz|io|by|kz|example|рф))(?![\w-])",
    re.IGNORECASE,
)

_MARKET_SLOP_PATTERNS = [
    (re.compile(r"по\s+данным\s+открыт(?:ых|ым)\s+(?:источник|интернет-магазин|площадк)", re.IGNORECASE),
     "обезличенная ссылка «по данным открытых источников/магазинов»"),
    (re.compile(r"по\s+открытым\s+данным|по\s+данным\s+рынка", re.IGNORECASE),
     "обезличенная ссылка «по открытым данным / данным рынка»"),
    (re.compile(r"требуется\s+дополнительн(?:ый|ая)\s+(?:анализ|проработка)", re.IGNORECASE),
     "размытая формулировка «требуется дополнительный анализ/проработка»"),
    (re.compile(r"не\s+удалось\s+найти\s+достаточно\s+информации", re.IGNORECASE),
     "размытая формулировка без числа найденных открытых цен"),
    (re.compile(r"(?:цена\s+)?представляется\s+(?:завышенн|заниженн|адекватн)", re.IGNORECASE),
     "размытая оценка «представляется завышенной/адекватной»"),
    (re.compile(r"в\s+целом\s+(?:соответствует|в\s+рынке|адекватн)", re.IGNORECASE),
     "размытая оценка «в целом соответствует/в рынке»"),
    (re.compile(r"в\s+текущих\s+рыночных\s+условиях", re.IGNORECASE),
     "водная вводная «в текущих рыночных условиях»"),
]

_UNIT_SYNONYMS = {
    "шт": "шт", "штука": "шт", "штук": "шт", "ед": "шт", "изд": "шт",
    "м": "м", "пм": "м", "погм": "м", "метр": "м", "мп": "м",
    "м2": "м2", "м²": "м2", "квм": "м2",
    "м3": "м3", "м³": "м3", "кубм": "м3",
    "кг": "кг", "килограмм": "кг",
    "т": "т", "тн": "т", "тонна": "т",
    "л": "л", "литр": "л",
    "компл": "компл", "комплект": "компл", "кт": "компл", "к-т": "компл",
    "уп": "уп", "упак": "уп", "упаковка": "уп",
    "рул": "рул", "рулон": "рул",
    "бух": "бух", "бухта": "бух",
    "пач": "пач", "пачка": "пач",
    "секц": "секц", "секция": "секц",
    "набор": "набор", "пара": "пара",
    "км": "км", "километр": "км", "1000м": "км",
    "100м": "100м", "1000шт": "1000шт", "тысшт": "1000шт",
}


def _norm_text(s):
    if not s:
        return ""
    return " ".join(str(s).replace("\t", " ").replace("\n", " ").split())


def _norm_key(s):
    return _norm_text(s).lower().replace("ё", "е")


def _norm_supplier(s):
    t = _norm_key(s)
    t = re.sub(r"[«»\"'().,]", " ", t)
    t = " ".join(t.split())
    while True:
        nt = _SUPPLIER_PREFIX_RE.sub("", t).strip()
        if nt == t:
            break
        t = nt
    return t


def normalize_unit(u):
    """Normalize Russian measurement unit for compatibility checks (e.g. 'м²' == 'кв. м.')."""
    s = _norm_key(u)
    s = s.replace("²", "2").replace("³", "3")
    s_compact = re.sub(r"[\s.,/]+", "", s)
    return _UNIT_SYNONYMS.get(s_compact, s_compact)


def subtract_calendar_months(dt, months=6):
    """Subtract exact calendar months, clamping day to the last day of target month."""
    y = dt.year
    m = dt.month - months
    while m <= 0:
        m += 12
        y -= 1
    last_day = 31 if m == 12 else (datetime(y, m + 1, 1) - timedelta(days=1)).day
    return datetime(y, m, min(dt.day, last_day))


def compute_item_id(name, unit, supplier, unit_price_no_vat):
    """Deterministic 10-char hex ID for a unique aggregated registry item."""
    raw = f"{_norm_key(name)}|{_norm_key(unit)}|{_norm_key(supplier)}|{round(float(unit_price_no_vat), 2):.2f}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:10]


def extract_base_domain(host):
    """Collapse subdomains to registrable base domain (e.g. city1.shop.example -> shop.example)."""
    raw = str(host or "").strip()
    if "://" in raw:
        raw = extract_url_domain(raw)
    h = raw.lower().strip(".")
    if h.startswith("www."):
        h = h[4:]
    if not h or "." not in h:
        return ""
    parts = [p for p in h.split(".") if p]
    if len(parts) <= 2:
        return ".".join(parts)
    last_two = ".".join(parts[-2:])
    if last_two in _TWO_LEVEL_SUFFIXES and len(parts) >= 3:
        return ".".join(parts[-3:])
    return last_two


def extract_url_domain(url):
    """Extract normalized host (without www.) from an http(s) URL, or '' if invalid."""
    raw = str(url or "").strip()
    if not re.match(r"^https?://", raw, re.IGNORECASE):
        return ""
    try:
        parsed = urlparse(raw)
    except ValueError:
        return ""
    host = (parsed.hostname or "").lower().strip(".")
    if host.startswith("www."):
        host = host[4:]
    if not host or "." not in host:
        return ""
    return host


def has_non_root_url_target(url):
    """Return True if URL points to a specific path or query (not bare domain homepage '/')."""
    raw = str(url or "").strip()
    if not re.match(r"^https?://", raw, re.IGNORECASE):
        return False
    try:
        parsed = urlparse(raw)
    except ValueError:
        return False
    path_clean = (parsed.path or "").strip("/")
    return bool(path_clean or parsed.query)


def extract_market_domains(note):
    """Extract unique registrable supplier domains (without www./subdomains) from free-text note."""
    text = str(note or "")
    seen = set()
    domains = []
    for regex in (_URL_DOMAIN_RE, _BARE_DOMAIN_RE):
        for m in regex.finditer(text):
            dom = extract_base_domain(m.group(1))
            if dom and dom not in seen:
                seen.add(dom)
                domains.append(dom)
    return domains


def _parse_iso_date(val):
    s = str(val or "").strip()
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d")
    except ValueError:
        return None


def _parse_positive_finite_float(raw):
    """Parse finite positive float, explicitly rejecting bool, NaN, inf, <=0."""
    if isinstance(raw, bool) or raw in (None, ""):
        return None
    try:
        val = float(raw)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(val) or val <= 0:
        return None
    return val


def _fmt_price(val):
    return f"{val:,.2f}".replace(",", " ")


def _check_slop(text, location, warnings):
    s = str(text or "")
    for pat, desc in _MARKET_SLOP_PATTERNS:
        if pat.search(s):
            warnings.append({
                "code": "vague_slop",
                "location": location,
                "message": desc,
            })


def _validate_queries_list(raw_queries, location, errors, required=False):
    """Validate queries[] strictly as a list of meaningful non-empty strings (never a bare str!)."""
    if raw_queries is None:
        if required:
            errors.append({
                "code": "unsubstantiated_not_found",
                "location": location,
                "message": "статус 'not_found' требует непустой массив поисковых запросов queries[]",
            })
        return []
    if not isinstance(raw_queries, list):
        errors.append({
            "code": "invalid_queries_type",
            "location": location,
            "message": f"queries должен быть массивом строк (list), получено {type(raw_queries).__name__}",
        })
        return []
    cleaned = []
    for qi, q in enumerate(raw_queries):
        if not isinstance(q, str):
            errors.append({
                "code": "invalid_query_item",
                "location": f"{location}.queries[{qi}]",
                "message": "элемент queries[] должен быть строкой",
            })
            continue
        qn = _norm_text(q)
        if len(qn) < 3:
            errors.append({
                "code": "query_too_short",
                "location": f"{location}.queries[{qi}]",
                "message": f"поисковый запрос {qn!r} слишком короткий (нужно >= 3 символов)",
            })
            continue
        cleaned.append(qn)
    if required and not cleaned:
        errors.append({
            "code": "unsubstantiated_not_found",
            "location": location,
            "message": "статус 'not_found' требует минимум 1 осмысленный запрос в queries[]",
        })
    return cleaned


def _validate_checked_date(raw_dt, audit_dt, location, errors, warnings, required=True, strict_coverage=False):
    """Validate ISO checked_at date: format YYYY-MM-DD, not in the future, and within 6 months of audit_dt."""
    s = str(raw_dt or "").strip()
    if not s:
        if required:
            errors.append({
                "code": "missing_date",
                "location": location,
                "message": "не указана дата проверки checked_at (ожидается YYYY-MM-DD)",
            })
        return ""
    dt = _parse_iso_date(s)
    if dt is None:
        errors.append({
            "code": "invalid_date",
            "location": location,
            "message": f"некорректная дата checked_at={raw_dt!r} (ожидается YYYY-MM-DD)",
        })
        return ""
    if audit_dt is not None:
        if dt > audit_dt:
            errors.append({
                "code": "future_date",
                "location": location,
                "message": f"дата проверки {s} позже даты аудита {audit_dt.strftime('%Y-%m-%d')} (будущая дата)",
            })
            return ""
        min_dt = subtract_calendar_months(audit_dt, 6)
        if dt < min_dt:
            msg = f"дата проверки {s} старше 6 календарных месяцев от даты аудита ({audit_dt.strftime('%Y-%m-%d')})"
            if strict_coverage:
                errors.append({"code": "stale_date", "location": location, "message": msg})
            else:
                warnings.append({"code": "stale_date", "location": location, "message": msg})
    return s


def compute_pareto_scope(agg_list, budget_pct=0.80, min_sum_no_vat=50000.0):
    """Compute Pareto vs Full market check coverage on agg_list (sorted descending by total_no_vat).

    Pareto rule: cover up to `budget_pct` of total budget OR all positions with
    `total_no_vat >= min_sum_no_vat` — whichever covers MORE positions.
    """
    total_count = len(agg_list)
    total_budget = sum(float(x.get("total_no_vat") or 0.0) for x in agg_list)
    if total_count == 0 or total_budget <= 0:
        return {
            "total_count": total_count,
            "total_budget": total_budget,
            "pareto_count": 0,
            "pareto_sum": 0.0,
            "pareto_pct": 0.0,
            "by_budget_count": 0,
            "by_threshold_count": 0,
            "minor_count": total_count,
            "minor_sum": 0.0,
            "minor_pct": 0.0,
            "budget_pct": budget_pct,
            "min_sum_no_vat": min_sum_no_vat,
        }

    target_sum = total_budget * budget_pct
    cum = 0.0
    by_budget_count = 0
    for idx, item in enumerate(agg_list, 1):
        cum += float(item.get("total_no_vat") or 0.0)
        by_budget_count = idx
        if cum >= target_sum - 1e-6:
            break

    by_threshold_count = sum(
        1 for item in agg_list if float(item.get("total_no_vat") or 0.0) >= min_sum_no_vat
    )
    pareto_count = min(total_count, max(by_budget_count, by_threshold_count))
    pareto_sum = sum(float(x.get("total_no_vat") or 0.0) for x in agg_list[:pareto_count])
    minor_count = total_count - pareto_count
    minor_sum = max(0.0, total_budget - pareto_sum)
    return {
        "total_count": total_count,
        "total_budget": total_budget,
        "pareto_count": pareto_count,
        "pareto_sum": pareto_sum,
        "pareto_pct": pareto_sum / total_budget * 100.0,
        "by_budget_count": by_budget_count,
        "by_threshold_count": by_threshold_count,
        "minor_count": minor_count,
        "minor_sum": minor_sum,
        "minor_pct": minor_sum / total_budget * 100.0,
        "budget_pct": budget_pct,
        "min_sum_no_vat": min_sum_no_vat,
    }


def export_market_queue(agg_list, pareto_info, vat_rate, out_path, audit_date=""):
    """Export sorted market-search queue JSON with stable item_id for batch processing."""
    vat_mult = round(1.0 + vat_rate, 4)
    items = []
    for idx, item in enumerate(agg_list, 1):
        item_id = item.get("item_id") or compute_item_id(
            item["name"], item["unit"], item["supplier"], item["unit_price_no_vat"]
        )
        items.append({
            "pos": idx,
            "item_id": item_id,
            "name": item["name"],
            "supplier": item["supplier"],
            "unit": item["unit"],
            "qty": round(float(item["qty"]), 4),
            "unit_price_no_vat": round(float(item["unit_price_no_vat"]), 2),
            "unit_price_vat": round(float(item["unit_price_no_vat"]) * vat_mult, 2),
            "total_no_vat": round(float(item["total_no_vat"]), 2),
            "in_pareto": idx <= pareto_info["pareto_count"],
            "sections": sorted(item.get("sections") or []),
        })
    payload = {
        "schema_version": 2,
        "generated_at": audit_date or datetime.now().strftime("%Y-%m-%d"),
        "vat_rate": vat_rate,
        "pareto_scope": {
            "total_count": pareto_info["total_count"],
            "pareto_count": pareto_info["pareto_count"],
            "pareto_pct": round(pareto_info["pareto_pct"], 2),
            "budget_pct": pareto_info["budget_pct"],
            "min_sum_no_vat": pareto_info["min_sum_no_vat"],
        },
        "items": items,
    }
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return out_path


def validate_offer(offer, est_unit, location, audit_dt=None, strict_coverage=False):
    """Validate a single structured offer dict.

    Enforces:
    - non-empty supplier & valid http(s) URL (tracks both host and registrable base_domain)
    - finite positive price_vat (rejects NaN, inf, bool, <=0)
    - unit compatibility with est_unit (if unit differs, requires numeric pack_qty > 0
      to convert programmatically to estimate unit; text-only unit_conversion_note is NOT enough!)
    - valid YYYY-MM-DD checked_at not in the future relative to audit_dt
    """
    errors = []
    warnings = []
    if not isinstance(offer, dict):
        return None, [{"code": "invalid_offer", "location": location, "message": "предложение должно быть объектом JSON"}], []

    supplier = _norm_text(offer.get("supplier"))
    url = str(offer.get("url") or "").strip()
    host = extract_url_domain(url)
    base_domain = extract_base_domain(host) if host else ""
    unit = _norm_text(offer.get("unit"))
    raw_price = offer.get("price_vat")
    price_vat = _parse_positive_finite_float(raw_price)

    if not supplier:
        errors.append({"code": "offer_missing_supplier", "location": location, "message": "не указан supplier"})
    if not base_domain:
        errors.append({"code": "offer_invalid_url", "location": location, "message": f"некорректный прямой URL ({url!r})"})
    elif base_domain in _SEARCH_ENGINE_DOMAINS or host.startswith("go.mail."):
        errors.append({
            "code": "offer_search_engine_url",
            "location": location,
            "message": f"ссылка ведет на поисковую систему '{host}' вместо карточки товара поставщика",
        })
    elif not has_non_root_url_target(url):
        errors.append({
            "code": "offer_root_url",
            "location": location,
            "message": f"указана главная страница сайта '{url}' вместо прямой ссылки на карточку товара или прайс-лист",
        })
    if price_vat is None:
        errors.append({"code": "offer_invalid_price", "location": location, "message": f"некорректная конечная положительная price_vat={raw_price!r}"})

    checked_at = _validate_checked_date(
        offer.get("checked_at"), audit_dt, location, errors, warnings,
        required=True, strict_coverage=strict_coverage,
    )

    converted_price = price_vat
    source_unit = unit
    pack_qty = None
    if not unit:
        errors.append({"code": "offer_missing_unit", "location": location, "message": "не указана ед. изм. (unit)"})
    elif est_unit and normalize_unit(unit) != normalize_unit(est_unit):
        raw_pq = offer.get("pack_qty")
        pq = _parse_positive_finite_float(raw_pq)
        if pq is not None and price_vat is not None:
            pack_qty = pq
            converted_price = round(price_vat / pq, 2)
            warnings.append({
                "code": "offer_unit_converted",
                "location": location,
                "message": f"цена {_fmt_price(price_vat)}/{unit} пересчитана по pack_qty={pq:g} -> {_fmt_price(converted_price)}/{est_unit}",
            })
        else:
            errors.append({
                "code": "offer_unit_mismatch",
                "location": location,
                "message": (
                    f"ед. изм. предложения '{unit}' не совпадает с ед. изм. сметы '{est_unit}' "
                    f"(укажите числовой pack_qty > 0 для пересчета или приведите цену к '{est_unit}')"
                ),
            })

    if errors:
        return None, errors, warnings

    return {
        "supplier": supplier,
        "supplier_norm": _norm_supplier(supplier),
        "url": url,
        "domain": host,
        "base_domain": base_domain,
        "price_vat": round(converted_price, 2),
        "source_price_vat": round(price_vat, 2),
        "source_unit": source_unit,
        "pack_qty": pack_qty,
        "unit": est_unit or unit,
        "checked_at": checked_at,
    }, [], warnings


def _format_offers_note(status, offers, est_unit, extra_note="", queries=None):
    """Build deterministic, zero-slop note from structured offers[] for column N."""
    if not offers:
        return extra_note
    prices = [o["price_vat"] for o in offers]
    min_p, max_p = min(prices), max(prices)
    latest_dt = max(o["checked_at"] for o in offers)
    unit_lbl = est_unit or offers[0]["unit"]
    parts = []
    for o in offers:
        if o.get("pack_qty"):
            parts.append(
                f"{o['supplier']} — {o['url']} ({_fmt_price(o['price_vat'])}/{unit_lbl}, "
                f"из {_fmt_price(o['source_price_vat'])}/{o['source_unit']} ÷ {o['pack_qty']:g})"
            )
        else:
            parts.append(f"{o['supplier']} — {o['url']} ({_fmt_price(o['price_vat'])})")
    if status == "verified":
        rng = f"{_fmt_price(min_p)}–{_fmt_price(max_p)}" if abs(max_p - min_p) >= 0.01 else _fmt_price(min_p)
        base = f"Средняя по {len(offers)} поставщикам ({rng} руб./{unit_lbl} с НДС, {latest_dt}): {', '.join(parts)}."
    else:
        base = f"Частично ({len(offers)} из 3 поставщиков, без заливки, {latest_dt}): {', '.join(parts)}."
    if queries:
        base += f" Запросы: {'; '.join(queries)}."
    if extra_note:
        base += f" {extra_note}"
    return base


def _is_v2_record(rec):
    if not isinstance(rec, dict):
        return False
    return any(k in rec for k in ("status", "offers", "evidence_url", "evidence_urls", "queries"))


def evaluate_market_record(rec, item, location, strict_coverage=False, audit_dt=None):
    """Validate and resolve a single item's market record (structured v2 or legacy v1).

    Returns dict:
        status, avg_price_vat, note, offers_count, unique_domains, is_legacy, errors, warnings
    """
    errors = []
    warnings = []
    est_unit = item.get("unit", "")

    if not isinstance(rec, dict):
        # Legacy unverified_by_pos string
        raw_note = _norm_text(rec)
        if strict_coverage:
            errors.append({
                "code": "legacy_format_rejected",
                "location": location,
                "message": "в режиме --strict-coverage запрещены строковые unverified_by_pos без status и evidence_url/queries",
            })
            return {
                "status": "not_searched", "avg_price_vat": None, "note": raw_note,
                "offers_count": 0, "unique_domains": 0, "is_legacy": True,
                "errors": errors, "warnings": warnings,
            }
        if not raw_note:
            warnings.append({"code": "empty_unverified_note", "location": location, "message": "пустая причина непроверки"})
        else:
            _check_slop(raw_note, location, warnings)
        doms = extract_market_domains(raw_note)
        inferred = "on_request" if ("запрос" in raw_note.lower() or doms) else "not_found"
        return {
            "status": inferred, "avg_price_vat": None, "note": raw_note,
            "offers_count": 0, "unique_domains": len(doms), "is_legacy": True,
            "errors": errors, "warnings": warnings,
        }

    # Structured v2 record
    if _is_v2_record(rec):
        raw_status = str(rec.get("status") or "").strip().lower()
        raw_offers = rec.get("offers")
        extra_note = _norm_text(rec.get("note") or rec.get("result") or "")
        if extra_note:
            _check_slop(extra_note, location, warnings)

        # Infer status if omitted
        if not raw_status:
            if isinstance(raw_offers, list) and len(raw_offers) >= 3:
                raw_status = "verified"
            elif isinstance(raw_offers, list) and 1 <= len(raw_offers) <= 2:
                raw_status = "partial"
            elif rec.get("evidence_url") or rec.get("evidence_urls"):
                raw_status = "on_request"
            elif rec.get("queries"):
                raw_status = "not_found"
            else:
                raw_status = "not_searched"
            if strict_coverage:
                warnings.append({"code": "inferred_status", "location": location, "message": f"status не задан явно, определен как '{raw_status}'"})

        if raw_status not in VALID_EXPLICIT_STATUSES:
            errors.append({
                "code": "invalid_status",
                "location": location,
                "message": f"неизвестный статус {raw_status!r} (допустимы: {', '.join(sorted(VALID_EXPLICIT_STATUSES))})",
            })
            return {
                "status": "not_searched", "avg_price_vat": None, "note": extra_note,
                "offers_count": 0, "unique_domains": 0, "is_legacy": False,
                "errors": errors, "warnings": warnings,
            }

        if raw_status == "not_searched":
            return {
                "status": "not_searched", "avg_price_vat": None,
                "note": extra_note or "Поиск не выполнен (требуется рыночная проверка)",
                "offers_count": 0, "unique_domains": 0, "is_legacy": False,
                "errors": errors, "warnings": warnings,
            }

        # Validate structured offers for verified / partial
        if raw_status in ("verified", "partial"):
            if not isinstance(raw_offers, list) or not raw_offers:
                errors.append({
                    "code": "missing_offers",
                    "location": location,
                    "message": f"статус '{raw_status}' требует непустой массив offers[] (supplier, url, price_vat, unit, checked_at)",
                })
                return {
                    "status": "not_searched",
                    "avg_price_vat": None, "note": extra_note,
                    "offers_count": 0, "unique_domains": 0, "is_legacy": False,
                    "errors": errors, "warnings": warnings,
                }

            valid_offers = []
            seen_base_domains = set()
            seen_suppliers = set()
            for oi, off in enumerate(raw_offers):
                clean, o_errs, o_warns = validate_offer(
                    off, est_unit, f"{location}.offers[{oi}]",
                    audit_dt=audit_dt, strict_coverage=strict_coverage,
                )
                errors.extend(o_errs)
                warnings.extend(o_warns)
                if clean:
                    dup_dom = clean["base_domain"] in seen_base_domains
                    dup_sup = bool(clean["supplier_norm"]) and clean["supplier_norm"] in seen_suppliers
                    if dup_dom:
                        errors.append({
                            "code": "duplicate_offer_domain",
                            "location": f"{location}.offers[{oi}]",
                            "message": f"дублирующийся базовый домен поставщика '{clean['base_domain']}' (поддомены одного сайта считаются одним продавцом)",
                        })
                    if dup_sup:
                        errors.append({
                            "code": "duplicate_offer_supplier",
                            "location": f"{location}.offers[{oi}]",
                            "message": f"дублирующийся продавец '{clean['supplier']}' в пределах одной позиции",
                        })
                    if not dup_dom and not dup_sup:
                        seen_base_domains.add(clean["base_domain"])
                        if clean["supplier_norm"]:
                            seen_suppliers.add(clean["supplier_norm"])
                        valid_offers.append(clean)

            n_valid = len(valid_offers)
            if raw_status == "verified":
                # Any offer error or <3 independent valid offers disqualifies 'verified'
                if n_valid < 3 or errors:
                    if n_valid < 3:
                        errors.append({
                            "code": "insufficient_offers",
                            "location": location,
                            "message": f"для статуса 'verified' требуется >=3 валидных независимых предложения, получено {n_valid}",
                        })
                    return {
                        "status": "partial" if n_valid > 0 else "not_searched",
                        "avg_price_vat": None,
                        "note": _format_offers_note("partial", valid_offers, est_unit, extra_note) if valid_offers else extra_note,
                        "offers_count": n_valid, "unique_domains": n_valid, "is_legacy": False,
                        "errors": errors, "warnings": warnings,
                    }
                # Programmatic average calculation from validated offers[]
                computed_avg = round(sum(o["price_vat"] for o in valid_offers) / n_valid, 2)
                if rec.get("avg_price_vat") not in (None, ""):
                    manual_avg = _parse_positive_finite_float(rec.get("avg_price_vat"))
                    if manual_avg is not None and abs(manual_avg - computed_avg) > max(1.0, computed_avg * 0.01):
                        warnings.append({
                            "code": "avg_price_overridden",
                            "location": location,
                            "message": f"ручная avg_price_vat={manual_avg:.2f} расходится с расчетным средним {computed_avg:.2f}; использовано расчетное",
                        })
                note_full = _format_offers_note("verified", valid_offers, est_unit, extra_note)
                return {
                    "status": "verified",
                    "avg_price_vat": computed_avg,
                    "note": note_full,
                    "offers_count": n_valid, "unique_domains": n_valid, "is_legacy": False,
                    "errors": errors, "warnings": warnings,
                }

            # raw_status == "partial"
            queries_clean = _validate_queries_list(rec.get("queries"), location, errors, required=False)
            if n_valid == 0:
                errors.append({
                    "code": "insufficient_offers",
                    "location": location,
                    "message": "для статуса 'partial' требуется 1–2 валидных предложения в offers[]",
                })
            elif n_valid >= 3 and not errors:
                # Auto-upgrade partial -> verified when >=3 valid independent offers are present
                computed_avg = round(sum(o["price_vat"] for o in valid_offers) / n_valid, 2)
                warnings.append({
                    "code": "partial_upgraded_to_verified",
                    "location": location,
                    "message": f"найдено {n_valid} валидных независимых предложений — статус автоматически повышен с 'partial' до 'verified' (средняя {computed_avg:.2f} руб.)",
                })
                note_full = _format_offers_note("verified", valid_offers, est_unit, extra_note, queries=queries_clean)
                return {
                    "status": "verified",
                    "avg_price_vat": computed_avg,
                    "note": note_full,
                    "offers_count": n_valid, "unique_domains": n_valid, "is_legacy": False,
                    "errors": errors, "warnings": warnings,
                }
            note_full = _format_offers_note("partial", valid_offers, est_unit, extra_note, queries=queries_clean)
            return {
                "status": "partial" if n_valid > 0 else "not_searched",
                "avg_price_vat": None,
                "note": note_full,
                "offers_count": n_valid, "unique_domains": n_valid, "is_legacy": False,
                "errors": errors, "warnings": warnings,
            }

        if raw_status == "on_request":
            urls = []
            if rec.get("evidence_url"):
                urls.append(str(rec["evidence_url"]).strip())
            if rec.get("evidence_urls") is not None:
                if isinstance(rec.get("evidence_urls"), list):
                    for u in rec["evidence_urls"]:
                        if str(u or "").strip():
                            urls.append(str(u).strip())
                else:
                    errors.append({"code": "invalid_evidence_urls", "location": location, "message": "evidence_urls должен быть массивом URL"})
            valid_urls = []
            for u in urls:
                h = extract_url_domain(u)
                bd = extract_base_domain(h) if h else ""
                if not bd:
                    continue
                if bd in _SEARCH_ENGINE_DOMAINS or h.startswith("go.mail."):
                    errors.append({
                        "code": "evidence_search_engine_url",
                        "location": location,
                        "message": f"evidence_url ведет на поисковую систему '{h}' вместо страницы поставщика/производителя",
                    })
                    continue
                valid_urls.append(u)
            if not valid_urls:
                errors.append({
                    "code": "unsubstantiated_on_request",
                    "location": location,
                    "message": "статус 'on_request' требует подтверждающую прямую ссылку evidence_url (http(s)://...)",
                })
            checked_at = _validate_checked_date(
                rec.get("checked_at"), audit_dt, location, errors, warnings,
                required=False, strict_coverage=strict_coverage,
            )
            if strict_coverage and not checked_at:
                warnings.append({
                    "code": "missing_date_on_request",
                    "location": location,
                    "message": "рекомендуется указывать дату проверки checked_at (YYYY-MM-DD) для статуса 'on_request'",
                })
            dt_part = f", {checked_at}" if checked_at else ""
            url_part = ", ".join(valid_urls) if valid_urls else "ссылка не указана"
            note_full = (
                f"Цена по запросу ({extra_note}; подтверждение: {url_part}{dt_part})."
                if extra_note
                else f"Цена по запросу (подтверждение: {url_part}{dt_part})."
            )
            return {
                "status": "on_request" if not errors else "not_searched",
                "avg_price_vat": None, "note": note_full,
                "offers_count": 0, "unique_domains": len({extract_base_domain(extract_url_domain(u)) for u in valid_urls}),
                "is_legacy": False, "errors": errors, "warnings": warnings,
            }

        if raw_status == "not_found":
            queries_clean = _validate_queries_list(rec.get("queries"), location, errors, required=True)
            checked_at = _validate_checked_date(
                rec.get("checked_at"), audit_dt, location, errors, warnings,
                required=True, strict_coverage=strict_coverage,
            )
            if not extra_note:
                errors.append({
                    "code": "unsubstantiated_not_found",
                    "location": location,
                    "message": "статус 'not_found' требует фиксации результата поиска (note/result) одновременно с queries[] и checked_at",
                })
            dt_part = f"; дата: {checked_at}" if checked_at else ""
            res_part = f"; результат: {extra_note}" if extra_note else ""
            q_part = "; ".join(queries_clean) if queries_clean else "не указаны"
            note_full = f"Цена не найдена (запросы: {q_part}{res_part}{dt_part})."
            return {
                "status": "not_found" if not errors else "not_searched",
                "avg_price_vat": None, "note": note_full,
                "offers_count": 0, "unique_domains": 0, "is_legacy": False,
                "errors": errors, "warnings": warnings,
            }

    # Legacy v1 dict record (avg_price_vat + note, without offers[] or status)
    if strict_coverage:
        errors.append({
            "code": "legacy_format_rejected",
            "location": location,
            "message": "в режиме --strict-coverage требуется структурированный формат v2 (status + offers[] / evidence_url / queries)",
        })
        return {
            "status": "not_searched", "avg_price_vat": None, "note": _norm_text(rec.get("note")),
            "offers_count": 0, "unique_domains": 0, "is_legacy": True,
            "errors": errors, "warnings": warnings,
        }

    raw_avg = rec.get("avg_price_vat")
    note = _norm_text(rec.get("note"))
    if note:
        _check_slop(note, location, warnings)
    if raw_avg not in (None, "", 0, 0.0):
        avg_val = _parse_positive_finite_float(raw_avg)
        if avg_val is None:
            errors.append({"code": "invalid_price", "location": location, "message": f"некорректная avg_price_vat={raw_avg!r}"})
            return {
                "status": "not_searched", "avg_price_vat": None, "note": note,
                "offers_count": 0, "unique_domains": 0, "is_legacy": True,
                "errors": errors, "warnings": warnings,
            }
        doms = extract_market_domains(note)
        if not note:
            errors.append({"code": "empty_note", "location": location, "message": "пустое примечание при заданной рыночной цене avg_price_vat"})
        elif len(doms) < 3:
            errors.append({
                "code": "insufficient_sources",
                "location": location,
                "domains": doms,
                "message": f"найдено {len(doms)} уник. доменов из 3 требуемых ({', '.join(doms) if doms else 'нет ссылок'})",
            })
        # NEVER award 'verified' or pass avg_price_vat to Excel when evidence has errors (W28)
        if errors:
            return {
                "status": "partial" if len(doms) > 0 else "not_searched",
                "avg_price_vat": None,
                "note": note,
                "offers_count": len(doms), "unique_domains": len(doms), "is_legacy": True,
                "errors": errors, "warnings": warnings,
            }
        return {
            "status": "verified", "avg_price_vat": round(avg_val, 2), "note": note,
            "offers_count": len(doms), "unique_domains": len(doms), "is_legacy": True,
            "errors": errors, "warnings": warnings,
        }

    # Legacy dict without avg_price_vat (note only)
    doms = extract_market_domains(note)
    inferred = "on_request" if ("запрос" in note.lower() or doms) else "not_found"
    return {
        "status": inferred, "avg_price_vat": None, "note": note,
        "offers_count": 0, "unique_domains": len(doms), "is_legacy": True,
        "errors": errors, "warnings": warnings,
    }


def validate_market_json(mj, audit_date=""):
    """Standalone pre-validation of market_prices.json (v1 & v2)."""
    errors = []
    warnings = []
    checked_priced = 0
    valid_priced = 0
    audit_dt = _parse_iso_date(audit_date) if audit_date else None

    def _check_entry(loc, entry):
        nonlocal checked_priced, valid_priced
        if isinstance(entry, dict) and _is_v2_record(entry):
            res = evaluate_market_record(entry, {"unit": ""}, loc, strict_coverage=False, audit_dt=audit_dt)
            errors.extend(res["errors"])
            warnings.extend(res["warnings"])
            if str(entry.get("status") or "").lower() == "verified" or (
                not entry.get("status") and isinstance(entry.get("offers"), list) and len(entry["offers"]) >= 3
            ):
                checked_priced += 1
                if not res["errors"] and res["avg_price_vat"]:
                    valid_priced += 1
            return

        if not isinstance(entry, dict):
            return
        avg_p = entry.get("avg_price_vat")
        if avg_p in (None, "", 0, 0.0):
            return
        if _parse_positive_finite_float(avg_p) is None:
            errors.append({"code": "invalid_price", "location": loc, "message": f"некорректная avg_price_vat={avg_p!r}"})
            return

        checked_priced += 1
        note = str(entry.get("note") or "").strip()
        domains = extract_market_domains(note)
        entry_ok = True
        if not note:
            entry_ok = False
            errors.append({"code": "empty_note", "location": loc, "domains": [], "message": "пустое примечание при заданной рыночной цене avg_price_vat"})
        elif len(domains) < 3:
            entry_ok = False
            errors.append({
                "code": "insufficient_sources",
                "location": loc,
                "domains": domains,
                "message": f"найдено {len(domains)} уник. доменов из 3 требуемых ({', '.join(domains) if domains else 'нет ссылок'})",
            })
        _check_slop(note, loc, warnings)
        if entry_ok:
            valid_priced += 1

    for i, rec in enumerate(mj.get("items") or []):
        loc = f"items[{rec.get('item_id') or rec.get('pos') or i}]" if isinstance(rec, dict) else f"items[{i}]"
        _check_entry(loc, rec)
    for k, v in (mj.get("by_id") or {}).items():
        _check_entry(f"by_id[{k}]", v)
    for k, v in (mj.get("by_pos") or {}).items():
        _check_entry(f"by_pos[{k}]", v)
    for k, v in (mj.get("by_name") or {}).items():
        _check_entry(f"by_name[{k}]", v)

    for k, note_val in (mj.get("unverified_by_pos") or {}).items():
        note = str(note_val or "").strip()
        if not note:
            warnings.append({"code": "empty_unverified_note", "location": f"unverified_by_pos[{k}]", "message": "пустая причина непроверки"})
        else:
            _check_slop(note, f"unverified_by_pos[{k}]", warnings)

    for idx, rule in enumerate(mj.get("bespoke_rules") or []):
        if not isinstance(rule, dict):
            continue
        note = str(rule.get("note") or "").strip()
        if not note:
            warnings.append({"code": "empty_bespoke_note", "location": f"bespoke_rules[{idx}]", "message": "пустое пояснение в bespoke_rules"})
        else:
            _check_slop(note, f"bespoke_rules[{idx}]", warnings)

    return {
        "checked_priced": checked_priced,
        "valid_priced": valid_priced,
        "errors": errors,
        "warnings": warnings,
    }


def reconcile_market_coverage(
    agg_list,
    mj,
    market_scope,
    pareto_info,
    minor_note="",
    strict_coverage=False,
    strict_market=False,
    audit_date="",
):
    """Post-registry reconciliation of every item in agg_list against market_prices.json.

    Must run AFTER agg_list is completely built and sorted.
    """
    errors = []
    warnings = []
    mj = mj or {}
    audit_dt = _parse_iso_date(audit_date) if audit_date else datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    # Ensure every item has a deterministic item_id
    by_id_to_idx = {}
    by_name_to_idxs = {}
    for idx, item in enumerate(agg_list, 1):
        iid = item.get("item_id") or compute_item_id(
            item["name"], item["unit"], item["supplier"], item["unit_price_no_vat"]
        )
        item["item_id"] = iid
        by_id_to_idx[iid] = idx
        nk = _norm_key(item["name"])
        by_name_to_idxs.setdefault(nk, []).append(idx)

    # Empty registry protection (W18): NEVER claim 100% coverage on 0/0!
    if len(agg_list) == 0:
        if market_scope != "none" and (strict_coverage or strict_market):
            errors.append({
                "code": "empty_registry",
                "location": "registry",
                "message": "в исходных ЛСР не найдено ни одной распознанной позиции ТЦ (0/0 — подтверждение полноты невозможно)",
            })
        return {
            "per_item": {},
            "errors": errors,
            "warnings": warnings,
            "missing_in_scope": [],
            "summary": {
                "market_scope": market_scope,
                "empty_registry": True,
                "total_items": 0,
                "scope_items": 0,
                "total_budget": 0.0,
                "scope_budget": 0.0,
                "documented_in_scope": 0,
                "documented_sum": 0.0,
                "remaining_in_scope": 0,
                "coverage_pct": 0.0,
                "status_counts": {},
                "status_sums": {},
                "release_allowed": (market_scope == "none" and not strict_coverage),
                "checked_priced": 0,
                "valid_priced": 0,
            },
        }

    # Shortcut for market_scope == "none"
    if market_scope == "none":
        per_item = {}
        total_budget = sum(float(x.get("total_no_vat") or 0.0) for x in agg_list)
        for idx, item in enumerate(agg_list, 1):
            per_item[idx] = {
                "status": "skipped_by_mode",
                "status_label": MARKET_STATUS_LABELS["skipped_by_mode"],
                "avg_price_vat": None,
                "note": "",
                "offers_count": 0,
                "unique_domains": 0,
                "in_scope": False,
                "is_legacy": False,
            }
        return {
            "per_item": per_item,
            "errors": [],
            "warnings": [],
            "missing_in_scope": [],
            "summary": {
                "market_scope": "none",
                "empty_registry": False,
                "total_items": len(agg_list),
                "scope_items": 0,
                "total_budget": total_budget,
                "scope_budget": 0.0,
                "documented_in_scope": 0,
                "documented_sum": 0.0,
                "remaining_in_scope": 0,
                "coverage_pct": 0.0,
                "status_counts": {"skipped_by_mode": len(agg_list)},
                "status_sums": {"skipped_by_mode": total_budget},
                "release_allowed": True,
                "checked_priced": 0,
                "valid_priced": 0,
            },
        }

    # Ban mass rules under --strict-coverage
    bespoke_sups = set(mj.get("bespoke_suppliers") or [])
    bespoke_rules = list(mj.get("bespoke_rules") or [])
    if strict_coverage and (bespoke_sups or bespoke_rules):
        errors.append({
            "code": "mass_rule_forbidden",
            "location": "bespoke_suppliers/bespoke_rules",
            "message": "в режиме --strict-coverage запрещено массовое присвоение статусов по поставщику/правилам (нужна запись на каждую позицию с evidence_url или queries)",
        })
    elif bespoke_rules:
        for bi, rule in enumerate(bespoke_rules):
            if isinstance(rule, dict):
                rn = _norm_text(rule.get("note"))
                if not rn:
                    warnings.append({"code": "empty_bespoke_note", "location": f"bespoke_rules[{bi}]", "message": "пустое пояснение в bespoke_rules"})
                else:
                    _check_slop(rn, f"bespoke_rules[{bi}]", warnings)

    # Map all explicit records to 1-based registry idx, detecting duplicates, dangling entries & mismatches
    matched_records = {}  # idx -> (location, rec)

    def _register(idx, loc, rec):
        if idx in matched_records:
            prev_loc, _ = matched_records[idx]
            errors.append({
                "code": "duplicate_entry",
                "location": loc,
                "message": f"дублирующаяся запись для поз. {idx} (id={agg_list[idx - 1]['item_id']}); ранее задана в {prev_loc}",
            })
            return
        # Consistency check if rec explicitly supplies name or unit alongside item_id/pos (M07)
        if isinstance(rec, dict):
            item_ref = agg_list[idx - 1]
            rec_name = _norm_text(rec.get("name"))
            if rec_name and _norm_key(rec_name) != _norm_key(item_ref["name"]):
                errors.append({
                    "code": "name_mismatch",
                    "location": loc,
                    "message": f"наименование в market_prices.json ({rec_name!r}) не совпадает с реестром ({item_ref['name']!r})",
                })
                return
            rec_unit = _norm_text(rec.get("unit"))
            if rec_unit and item_ref.get("unit") and normalize_unit(rec_unit) != normalize_unit(item_ref["unit"]):
                errors.append({
                    "code": "unit_mismatch",
                    "location": loc,
                    "message": f"ед. изм. в записи ({rec_unit!r}) не совпадает с реестром ({item_ref['unit']!r})",
                })
                return
        matched_records[idx] = (loc, rec)

    # 1) Structured items[]
    for i, rec in enumerate(mj.get("items") or []):
        if not isinstance(rec, dict):
            errors.append({"code": "invalid_record", "location": f"items[{i}]", "message": "элемент items[] должен быть объектом JSON"})
            continue
        iid = str(rec.get("item_id") or "").strip()
        pos_raw = rec.get("pos")
        name_raw = _norm_text(rec.get("name"))
        loc = f"items[{iid or pos_raw or i}]"

        # Under --strict-coverage, require explicit item_id from queue (blocks pos-only M07!)
        if strict_coverage and not iid:
            errors.append({
                "code": "missing_item_id",
                "location": loc,
                "message": "в режиме --strict-coverage каждая запись items[] обязана содержать уникальный item_id из актуальной очереди",
            })
            continue

        idx_from_id = by_id_to_idx.get(iid) if iid else None
        idx_from_pos = None
        if pos_raw not in (None, ""):
            try:
                p_int = int(pos_raw)
                if 1 <= p_int <= len(agg_list):
                    idx_from_pos = p_int
                else:
                    errors.append({"code": "dangling_entry", "location": loc, "message": f"позиция pos={p_int} вне реестра (1..{len(agg_list)})"})
                    continue
            except (TypeError, ValueError):
                errors.append({"code": "invalid_pos", "location": loc, "message": f"некорректный pos={pos_raw!r}"})
                continue

        if iid and idx_from_id is None:
            errors.append({"code": "dangling_entry", "location": loc, "message": f"item_id={iid!r} отсутствует в актуальном реестре"})
            continue
        if idx_from_id is not None and idx_from_pos is not None and idx_from_id != idx_from_pos:
            errors.append({
                "code": "id_pos_mismatch",
                "location": loc,
                "message": f"item_id={iid} соответствует поз. {idx_from_id}, но указан pos={idx_from_pos}",
            })
            continue

        resolved_idx = idx_from_id or idx_from_pos
        if resolved_idx is None and name_raw:
            cands = by_name_to_idxs.get(_norm_key(name_raw)) or []
            if len(cands) == 1:
                resolved_idx = cands[0]
            elif len(cands) > 1:
                errors.append({"code": "ambiguous_name", "location": loc, "message": f"наименование {name_raw!r} совпадает с {len(cands)} позициями; укажите item_id"})
                continue
        if resolved_idx is None:
            errors.append({"code": "dangling_entry", "location": loc, "message": "не удалось сопоставить запись ни с одной позицией реестра (укажите item_id)"})
            continue
        _register(resolved_idx, loc, rec)

    # 2) Structured by_id{}
    for iid, rec in (mj.get("by_id") or {}).items():
        loc = f"by_id[{iid}]"
        idx = by_id_to_idx.get(str(iid).strip())
        if idx is None:
            errors.append({"code": "dangling_entry", "location": loc, "message": f"item_id={iid!r} отсутствует в актуальном реестре"})
            continue
        _register(idx, loc, rec)

    # 3) Legacy by_pos{} — forbidden under --strict-coverage (require unique item_id!)
    if mj.get("by_pos"):
        if strict_coverage:
            errors.append({
                "code": "legacy_key_forbidden",
                "location": "by_pos",
                "message": "в режиме --strict-coverage запрещен раздел by_pos (используйте items[] или by_id{} с уникальным item_id)",
            })
        else:
            for k, rec in (mj.get("by_pos") or {}).items():
                loc = f"by_pos[{k}]"
                try:
                    p_int = int(k)
                except (TypeError, ValueError):
                    errors.append({"code": "invalid_pos", "location": loc, "message": f"некорректный ключ позиции {k!r}"})
                    continue
                if not (1 <= p_int <= len(agg_list)):
                    warnings.append({"code": "dangling_entry", "location": loc, "message": f"позиция {p_int} вне реестра (1..{len(agg_list)})"})
                    continue
                _register(p_int, loc, rec)

    # 4) Legacy by_name{} — forbidden under --strict-coverage (prevents M01/W27 multi-match!)
    if mj.get("by_name"):
        if strict_coverage:
            errors.append({
                "code": "legacy_key_forbidden",
                "location": "by_name",
                "message": "в режиме --strict-coverage запрещен раздел by_name (одно наименование не может закрывать разные позиции; используйте уникальные item_id в items[] / by_id{})",
            })
        else:
            for raw_name, rec in (mj.get("by_name") or {}).items():
                loc = f"by_name[{raw_name}]"
                cands = by_name_to_idxs.get(_norm_key(raw_name)) or []
                if not cands:
                    warnings.append({"code": "dangling_entry", "location": loc, "message": f"позиция {raw_name!r} не найдена в реестре"})
                    continue
                if len(cands) > 1:
                    warnings.append({"code": "ambiguous_by_name", "location": loc, "message": f"by_name[{raw_name!r}] совпало с {len(cands)} разными позициями; перейдите на item_id"})
                for c_idx in cands:
                    if c_idx not in matched_records:
                        _register(c_idx, loc, rec)

    # 5) Legacy unverified_by_pos{}
    if mj.get("unverified_by_pos"):
        if strict_coverage:
            errors.append({
                "code": "legacy_key_forbidden",
                "location": "unverified_by_pos",
                "message": "в режиме --strict-coverage запрещен раздел unverified_by_pos (используйте items[] с status='on_request'/'not_found' и evidence_url/queries)",
            })
        else:
            for k, note_val in (mj.get("unverified_by_pos") or {}).items():
                loc = f"unverified_by_pos[{k}]"
                try:
                    p_int = int(k)
                except (TypeError, ValueError):
                    errors.append({"code": "invalid_pos", "location": loc, "message": f"некорректный ключ позиции {k!r}"})
                    continue
                if not (1 <= p_int <= len(agg_list)):
                    warnings.append({"code": "dangling_entry", "location": loc, "message": f"позиция {p_int} вне реестра (1..{len(agg_list)})"})
                    continue
                _register(p_int, loc, note_val)

    # Evaluate every position in agg_list
    per_item = {}
    missing_in_scope = []
    status_counts = {}
    status_sums = {}
    total_budget = 0.0
    scope_budget = 0.0
    documented_sum = 0.0
    scope_items = 0
    documented_in_scope = 0
    remaining_in_scope = 0
    checked_priced = 0
    valid_priced = 0
    has_any_market_data = bool(matched_records or bespoke_rules or bespoke_sups)

    for idx, item in enumerate(agg_list, 1):
        tot = float(item.get("total_no_vat") or 0.0)
        total_budget += tot
        in_scope = (market_scope == "all") or (market_scope == "pareto" and idx <= pareto_info["pareto_count"])
        if in_scope:
            scope_items += 1
            scope_budget += tot

        if idx in matched_records:
            loc, rec = matched_records[idx]
            res = evaluate_market_record(rec, item, loc, strict_coverage=strict_coverage, audit_dt=audit_dt)
            errors.extend(res["errors"])
            warnings.extend(res["warnings"])

            is_priced_attempt = (
                res["status"] == "verified"
                or (isinstance(rec, dict) and str(rec.get("status") or "").lower() == "verified")
                or (isinstance(rec, dict) and not _is_v2_record(rec) and rec.get("avg_price_vat") not in (None, "", 0, 0.0))
            )
            if is_priced_attempt:
                checked_priced += 1
                if not res["errors"] and res["avg_price_vat"] is not None:
                    valid_priced += 1

            st = res["status"]
            if in_scope:
                if st in DOCUMENTED_STATUSES and not res["errors"]:
                    documented_in_scope += 1
                    documented_sum += tot
                else:
                    remaining_in_scope += 1
                    reason = "; ".join(e["message"] for e in res["errors"]) if res["errors"] else "статус 'not_searched'"
                    if st == "not_searched" and not res["errors"]:
                        errors.append({
                            "code": "not_searched_in_scope",
                            "location": loc,
                            "message": f"поз. {idx} (id={item['item_id']}, {tot:,.0f} руб.) имеет статус 'not_searched'",
                        })
                    missing_in_scope.append({
                        "pos": idx,
                        "item_id": item["item_id"],
                        "name": item["name"],
                        "supplier": item["supplier"],
                        "total_no_vat": round(tot, 2),
                        "reason": reason,
                    })

            per_item[idx] = {
                "status": st,
                "status_label": MARKET_STATUS_LABELS[st],
                "avg_price_vat": res["avg_price_vat"],
                "note": res["note"],
                "offers_count": res["offers_count"],
                "unique_domains": res["unique_domains"],
                "in_scope": in_scope,
                "is_legacy": res["is_legacy"],
            }
        else:
            # Legacy mass rules fallback ONLY when strict_coverage is False
            matched_bespoke = None
            if not strict_coverage:
                for rule in bespoke_rules:
                    if not isinstance(rule, dict):
                        continue
                    sup_match = (not rule.get("supplier")) or (item["supplier"] == rule["supplier"])
                    kw_list = rule.get("keywords", [])
                    kw_match = (not kw_list) or any(kw in item["name"] for kw in kw_list)
                    if sup_match and kw_match:
                        matched_bespoke = _norm_text(rule.get("note"))
                        break
                if not matched_bespoke and item["supplier"] in bespoke_sups:
                    matched_bespoke = f"Не проверено ({item['supplier']} - индивидуальный расчет / цена по запросу)"

            if matched_bespoke:
                st = "on_request"
                if in_scope:
                    documented_in_scope += 1
                    documented_sum += tot
                per_item[idx] = {
                    "status": st,
                    "status_label": MARKET_STATUS_LABELS[st],
                    "avg_price_vat": None,
                    "note": matched_bespoke,
                    "offers_count": 0,
                    "unique_domains": len(extract_market_domains(matched_bespoke)),
                    "in_scope": in_scope,
                    "is_legacy": True,
                }
            elif in_scope:
                st = "not_searched"
                remaining_in_scope += 1
                missing_in_scope.append({
                    "pos": idx,
                    "item_id": item["item_id"],
                    "name": item["name"],
                    "supplier": item["supplier"],
                    "total_no_vat": round(tot, 2),
                    "reason": "отсутствует запись в market_prices.json",
                })
                if strict_coverage or (strict_market and market_scope == "all"):
                    errors.append({
                        "code": "missing_in_scope",
                        "location": f"pos[{idx}]",
                        "message": f"поз. {idx} (id={item['item_id']}, {tot:,.0f} руб., '{item['name'][:50]}') не обработана (⚪ Поиск не выполнен)",
                    })
                elif has_any_market_data:
                    warnings.append({
                        "code": "missing_in_scope",
                        "location": f"pos[{idx}]",
                        "message": f"поз. {idx} (id={item['item_id']}, {tot:,.0f} руб.) в зоне '{market_scope}' отсутствует в market_prices.json",
                    })
                per_item[idx] = {
                    "status": st,
                    "status_label": MARKET_STATUS_LABELS[st],
                    "avg_price_vat": None,
                    "note": "Поиск не выполнен (позиция входит в выбранный охват — требуется допроверка)",
                    "offers_count": 0,
                    "unique_domains": 0,
                    "in_scope": True,
                    "is_legacy": False,
                }
            else:
                st = "outside_pareto"
                per_item[idx] = {
                    "status": st,
                    "status_label": MARKET_STATUS_LABELS[st],
                    "avg_price_vat": None,
                    "note": minor_note if has_any_market_data else "",
                    "offers_count": 0,
                    "unique_domains": 0,
                    "in_scope": False,
                    "is_legacy": False,
                }

        st_final = per_item[idx]["status"]
        status_counts[st_final] = status_counts.get(st_final, 0) + 1
        status_sums[st_final] = status_sums.get(st_final, 0.0) + tot

    coverage_pct = (documented_in_scope / scope_items * 100.0) if scope_items > 0 else 0.0
    release_allowed = (scope_items > 0) and (len(errors) == 0) and (remaining_in_scope == 0)

    return {
        "per_item": per_item,
        "errors": errors,
        "warnings": warnings,
        "missing_in_scope": missing_in_scope,
        "summary": {
            "market_scope": market_scope,
            "empty_registry": False,
            "total_items": len(agg_list),
            "scope_items": scope_items,
            "total_budget": total_budget,
            "scope_budget": scope_budget,
            "documented_in_scope": documented_in_scope,
            "documented_sum": documented_sum,
            "remaining_in_scope": remaining_in_scope,
            "coverage_pct": coverage_pct,
            "status_counts": status_counts,
            "status_sums": status_sums,
            "release_allowed": release_allowed,
            "checked_priced": checked_priced,
            "valid_priced": valid_priced,
        },
    }
