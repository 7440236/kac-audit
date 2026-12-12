#!/usr/bin/env python3
"""
Build the complete 5-sheet 11pt executive Excel audit workbook for LSR + KAC + KP PDFs + Open-Source Market Check.
Follows Приказ Минстроя РФ № 421/пр (kac-checker) + 8-point checklist + market deviation cell-level highlighting.
"""
import argparse
import json
import math
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from market_validator import (
    MARKET_STATUS_LABELS,
    compute_item_id,
    compute_pareto_scope,
    export_market_queue,
    extract_market_domains,
    normalize_unit,
    reconcile_market_coverage,
    subtract_calendar_months,
    validate_market_json,
)

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass


def norm_text(s):
    if not s:
        return ""
    return " ".join(str(s).replace("\t", " ").replace("\n", " ").split())


def norm_key(s):
    return norm_text(s).lower().replace("ё", "е")


def _norm_sup_key(s):
    cleaned = re.sub(r"[«»\"']+", " ", str(s or ""))
    return norm_key(cleaned)


def classify_doc_type(doc_file):
    """Classify justifying document type from KAC col 32 with or without square brackets."""
    s_raw = norm_text(doc_file)
    if not s_raw:
        return "warn", "Замечание (вид не указан)"
    m_dt = re.search(r"\[([^\[\]]+)\]", s_raw)
    bracket_head = m_dt.group(1).split("№")[0].strip() if m_dt else ""
    candidates = [bracket_head, s_raw] if bracket_head else [s_raw]
    for cand in candidates:
        low = cand.lower().replace("ё", "е")
        if re.search(r"коммерческ[а-я]+\s+предложен|(?<![а-яa-z0-9])(?:ткп|кп)(?![а-яa-z])", low):
            return "ok", "Да (КП)"
        if re.search(r"прейскурант|прайс[\s\-_]*лист|(?<![а-яa-z0-9])прайс(?![а-яa-z])|каталог\s+цен", low):
            return "ok", "Да (Прейскурант)"
        if re.search(r"счет[\s\-_]*оферт|(?<![а-яa-z0-9])оферт[аы](?![а-яa-z])", low):
            return "ok", "Да (Счет-оферта)"
        if re.search(r"(?<![а-яa-z0-9])счет(?![а-яa-z])", low):
            return "warn", "Замечание (Счет - проверить оферту)"
    return "warn", f"Замечание ({bracket_head or 'вид не указан'})"


_LATIN_TO_CYR_HOMOGLYPHS = str.maketrans({
    "a": "а", "b": "в", "c": "с", "e": "е", "h": "н",
    "k": "к", "m": "м", "o": "о", "p": "р", "t": "т",
    "x": "х", "y": "у",
})

_SUPPLIER_STOPWORDS = frozenset({
    "ооо", "зао", "оао", "пао", "ао", "ип", "тд", "гк", "ск", "пк", "нпо", "нпф", "пф",
    "торговый", "дом", "компания", "группа", "групп", "завод", "фирма", "предприятие",
    "центр", "сервис", "строй", "трейд", "рус", "спб", "россия", "москва", "санкт", "петербург",
    "коммерческое", "предложение", "прайс", "лист", "прейскурант", "счет", "оферта",
    "письмо", "ответ", "запрос", "файл", "документ", "приложение", "копия", "скан",
    "для", "без", "или", "при", "под", "над", "про", "кп", "pdf", "doc", "docx", "xlsx", "бн",
})

_SECTION_STOPWORDS = frozenset({
    "раздел", "подраздел", "пд", "рд", "кац", "кп", "конъюнктурный", "анализ", "цен",
    "сводный", "сводная", "таблица", "книга", "том", "часть", "см", "пл", "титул",
    "сборник", "обосновывающие", "документы", "обоснование", "прайсы", "прайс", "листы",
    "этап", "корр", "испр", "изм", "финал", "итог", "new", "final", "pdf", "xlsx",
})


def fold_homoglyphs(s):
    """Fold Cyrillic/Latin lookalikes and ё->е so 'СС', 'СC' and 'CC' match."""
    return str(s or "").lower().replace("ё", "е").translate(_LATIN_TO_CYR_HOMOGLYPHS)


def norm_bm(s):
    s = str(s or "").replace("\u200e", "").strip()
    s = s.replace("/", "\\")
    if "\\" in s:
        s = s.split("\\")[-1]
    if s.lower().endswith(".pdf"):
        s = s[:-4]
    s = re.sub(r"коммерческое предложение", "кп", s, flags=re.I)
    s = re.sub(r"№\s*", "№ ", s)
    return " ".join(fold_homoglyphs(s).split())


def norm_bm_loose(s):
    """Punctuation-tolerant normalized key for matching filenames and bookmarks."""
    base = norm_bm(s)
    base = re.sub(r"[^a-zа-я0-9]+", " ", base)
    return " ".join(base.split())


def extract_doc_num(doc_file):
    m = re.search(r"(?:№|#|N(?=\s*\d))\s*([^\s\]\[,;()]+)", str(doc_file or ""))
    if m:
        num = m.group(1).strip().strip(".,;:")
        if num and fold_homoglyphs(num) not in ("б_н", "б/н", "бн", "б.н", "б.н.", "-"):
            return num
    return None


def extract_doc_date(doc_file, fallback_date="", code=""):
    for src in (doc_file, fallback_date, code):
        s = str(src or "")
        m = re.search(r"(?<!\d)(\d{2})[._-](\d{2})[._-](\d{4})(?!\d)", s)
        if m:
            return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
        m_iso = re.search(r"(?<!\d)(\d{4})-(\d{2})-(\d{2})(?!\d)", s)
        if m_iso:
            return f"{m_iso.group(3)}.{m_iso.group(2)}.{m_iso.group(1)}"
    return ""


def _num_in_text(dnum_f, text):
    """Whole-token match for document numbers so '123' never matches '91234'."""
    if not dnum_f or not text:
        return False
    return bool(re.search(rf"(?<![a-zа-я0-9]){re.escape(dnum_f)}(?![a-zа-я0-9])", text))


def _text_has_any_date(text):
    return bool(re.search(r"(?<!\d)(?:\d{2}[._-]\d{2}[._-]\d{4}|\d{4}-\d{2}-\d{2})(?!\d)", str(text or "")))


_TC_CODE_STRUCTURE_RE = re.compile(
    r"^ТЦ_\d{2}\.\d+\.\d{2}\.\d{2}_\d{2}_\d{10,12}_\d{2}\.\d{2}\.\d{4}_\d{2}_[0-9A-Za-zА-Яа-яЁё./-]+$"
)

_ITEM_STOPWORDS = frozenset({
    "для", "или", "без", "при", "под", "над", "про", "типа", "тип", "вид", "серии", "серия",
    "гост", "ту", "исп", "исполнение", "марки", "марка", "модель", "арт", "артикул",
    "мм", "см", "кг", "шт", "компл", "м2", "м3", "квт", "вт", "бар", "мпа", "па", "об", "мин",
    "с", "в", "на", "по", "от", "до", "из", "и", "к", "не",
})

_NON_SPB_REGIONS = (
    "московск", "москва", "краснодарск", "свердловск", "новосибирск", "татарстан",
    "самарск", "ростовск", "нижегородск", "челябинск", "воронежск", "пермск",
    "красноярск", "омск", "волгоградск", "башкортостан", "казан", "екатеринбург",
    "тольятти", "калуг", "твер", "ярослав", "тульск", "рязан", "владимирск",
    "брянск", "курск", "липецк", "белгород", "калининград", "мурманск", "архангельск",
    "вологодск", "новгородск", "псковск", "карел", "иркутск", "хабаровск", "приморск",
)


def _is_valid_tc_code(code):
    return bool(_TC_CODE_STRUCTURE_RE.match(str(code or "").strip()))


def _parse_cell_float(val):
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else None
    s = str(val).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not s or s.startswith("="):
        return None
    try:
        f = float(s)
        return f if math.isfinite(f) else None
    except ValueError:
        return None


def _item_meaningful_tokens(text):
    t = norm_key(text)
    toks = set()
    for w in re.findall(r"[а-яa-z0-9]+", t):
        if len(w) < 3 or w.isdigit() or w in _ITEM_STOPWORDS:
            continue
        # Light Russian stem (first 5 chars for Cyrillic words >= 6 chars) to match inflection forms
        toks.add(w[:5] if (len(w) >= 6 and re.match(r"^[а-я]+$", w)) else w)
    return toks


def _names_seem_incompatible(name_pd, name_doc):
    """Return True when name_pd and name_doc are both populated yet share zero meaningful tokens."""
    t_pd = _item_meaningful_tokens(name_pd)
    t_doc = _item_meaningful_tokens(name_doc)
    if not t_pd or not t_doc:
        return False
    return len(t_pd & t_doc) == 0


def _matches_local_region(city, local_tokens):
    """Word-boundary local region matcher preventing 'Пушкино, Московская обл.' matching 'Пушкин' (СПб)."""
    low = norm_key(city)
    if not low:
        return False
    # If local_tokens represents SPb/LO, reject explicit foreign oblast/city markers
    is_spb_target = any(t in ("санкт-петербург", "ленинградск") for t in local_tokens)
    if is_spb_target:
        for foreign in _NON_SPB_REGIONS:
            if re.search(rf"(?<![а-яa-z]){re.escape(foreign)}", low):
                # Ensure foreign marker wasn't explicitly listed in local_tokens
                if not any(foreign in lt or lt in foreign for lt in local_tokens):
                    return False
    for tok in local_tokens:
        t = norm_key(tok)
        if not t:
            continue
        if t.endswith("ск") and len(t) >= 6:
            # Adjective stem like 'ленинградск' -> matches 'ленинградская/ленинградской'
            if re.search(rf"(?<![а-яa-z]){re.escape(t)}[а-я]*", low):
                return True
        else:
            if re.search(rf"(?<![а-яa-z]){re.escape(t)}(?![а-яa-z])", low):
                return True
    return False


_LEVEL_RANK = {"ok": 0, "warn": 1, "crit": 2}
_STATUS_RANK = {"✅ Принято": 0, "⚠️ Требует уточнения": 1, "❌ Критическая ошибка": 2}


def merge_row_audits(row_audits, row_sums):
    """Order-invariant aggregation of per-row audits for an aggregated Sheet 1 group.

    Worst status wins (crit > warn > ok); all unique KAC refs, documents, issues, and recs
    are deterministically sorted and preserved.
    """
    if len(row_audits) == 1:
        return row_audits[0]

    worst_status = max((a["status"] for a in row_audits), key=lambda s: _STATUS_RANK.get(s, 0))
    ch_levels = {}
    merged = {}
    for i in range(1, 12):
        k = f"ch{i}"
        lvls = [a["ch_levels"][k] for a in row_audits]
        wl = max(lvls, key=lambda l: _LEVEL_RANK.get(l, 0))
        ch_levels[k] = wl
        # Pick deterministic text among rows matching worst level
        texts = sorted({a[k] for a in row_audits if a["ch_levels"][k] == wl})
        merged[k] = " | ".join(texts[:2]) + (f" (+{len(texts) - 2})" if len(texts) > 2 else "")

    kac_refs = sorted({a["kac_ref"] for a in row_audits if a.get("kac_ref")})
    doc_files = sorted({a["doc_file"] for a in row_audits if a.get("doc_file")})

    # Collect unique issues & recs deterministically
    issue_list = sorted({
        a["issues"] for a in row_audits
        if a.get("issues") and a["issues"] != "Несоответствий не выявлено"
    })
    rec_set = []
    for a in sorted(row_audits, key=lambda x: (-_STATUS_RANK.get(x["status"], 0), x.get("kac_ref", ""), x.get("doc_file", ""))):
        r_txt = a.get("recs", "")
        if r_txt and r_txt != "Исправления не требуются" and r_txt not in rec_set:
            rec_set.append(r_txt)

    # Annotate affected sum when group mixes clean and flagged rows
    affected_rows = [s for a, s in zip(row_audits, row_sums) if a["status"] != "✅ Принято"]
    affected_prefix = ""
    if affected_rows and len(affected_rows) < len(row_audits):
        aff_sum = sum(affected_rows)
        affected_prefix = f"[Группа: затронуто {len(affected_rows)} из {len(row_audits)} строк на сумму {aff_sum:,.2f} руб.] "

    merged.update({
        "kac_ref": "; ".join(kac_refs) if kac_refs else "Нет в КАЦ",
        "doc_file": "; ".join(doc_files) if doc_files else "Нет КАЦ",
        "ch_levels": ch_levels,
        "status": worst_status,
        "issues": (affected_prefix + " ".join(issue_list)) if issue_list else "Несоответствий не выявлено",
        "recs": " ".join(rec_set) if rec_set else "Исправления не требуются",
    })
    return merged


def _date_in_text(doc_date, text):
    if not doc_date or not text:
        return False
    if doc_date in text:
        return True
    parts = doc_date.split(".")
    if len(parts) == 3:
        d, m, y = parts
        return (
            f"{d}_{m}_{y}" in text
            or f"{d}-{m}-{y}" in text
            or f"{y}-{m}-{d}" in text
            or f"{d} {m} {y}" in text
        )
    return False


def extract_supplier_tokens(supplier, doc_file=""):
    """Extract distinctive supplier/brand tokens (homoglyph-folded) for disambiguation."""
    tokens = []
    seen = set()
    for raw in (supplier, doc_file):
        text = fold_homoglyphs(raw)
        text = re.sub(r"\[[^\]]*\]", " ", text)  # skip [КП № ... от ...]
        for tok in re.findall(r"[a-zа-я0-9]+", text):
            if len(tok) < 3 or tok.isdigit():
                continue
            if tok in _SUPPLIER_STOPWORDS:
                continue
            if tok not in seen:
                seen.add(tok)
                tokens.append(tok)
    return tokens


def _extract_section_tokens(filename):
    stem = re.sub(r"\.(xlsx|pdf)$", "", str(filename or ""), flags=re.I)
    folded = fold_homoglyphs(stem)
    tokens = []
    for tok in re.findall(r"[a-zа-я0-9]+", folded):
        if tok.isdigit() or len(tok) < 2:
            continue
        if re.fullmatch(r"(?:см|пл|пд|рд|т)\d+", tok):
            continue
        if tok in _SECTION_STOPWORDS:
            continue
        if tok not in tokens:
            tokens.append(tok)
    return tokens


def clean_section_pd(osnovanie, filename):
    s = norm_text(osnovanie)
    m = re.search(r"-ПД-([A-Za-zА-Яа-я0-9.]+)", s)
    sec = m.group(1) if m else (s.split("/")[0].strip() if s else "Не указан")
    m2 = re.search(r"_([А-Яа-яA-Za-z0-9]+)\.xlsx$", filename)
    disc = m2.group(1) if m2 else ""
    if disc and disc not in sec:
        return f"{sec} ({disc})"
    return sec


def detect_pdf_for_kac(kac_filename, pdf_source):
    """Find the most likely preferred PDF bundle for a KAC Excel file (any naming).

    Accepts either `pdf_idx` (dict) or `available_pdfs` (iterable of names).
    Handles Cyrillic/Latin homoglyphs (e.g. 'СС' vs 'СC'), arbitrary PDF names
    (not limited to 'КП_*.pdf'), section token overlap, and single project-wide
    bundles. Returning '' never blocks cross-PDF or individual-file matching.
    """
    if isinstance(pdf_source, dict):
        available_pdfs = list(pdf_source.keys())
        meta = pdf_source
    else:
        available_pdfs = list(pdf_source)
        meta = {}

    if not available_pdfs:
        return ""

    def _is_title_sheet(name):
        if "титул" not in fold_homoglyphs(name):
            return False
        info = meta.get(name)
        return not isinstance(info, dict) or info.get("num_pages", 0) <= 3

    candidates = [p for p in available_pdfs if not _is_title_sheet(p)] or available_pdfs

    # 1. Explicit section suffix after КАЦ_ / СМx.y_ (homoglyph-folded)
    kac_folded = fold_homoglyphs(kac_filename)
    suffix = ""
    for pat in (r"кац[_\s\-]+(.+)\.xlsx$", r"см\d+(?:\.\d+)*[_\s\-]+(.+)\.xlsx$"):
        m = re.search(pat, kac_folded)
        if m:
            suffix = m.group(1).strip()
            break

    if suffix:
        suffix_tokens = _extract_section_tokens(suffix)
        best_p, best_score = "", 0
        for p in candidates:
            p_folded = fold_homoglyphs(p)
            p_tokens = set(_extract_section_tokens(p))
            score = 0
            if len(suffix) >= 2 and re.search(
                rf"(?<![a-zа-я0-9]){re.escape(suffix)}(?![a-zа-я0-9])", p_folded
            ):
                score += 100
            elif len(suffix) >= 3 and suffix in p_folded:
                score += 60
            if suffix_tokens:
                overlap = sum(1 for t in suffix_tokens if t in p_tokens)
                if overlap:
                    score += overlap * 25
            if score > 0 and isinstance(meta.get(p), dict):
                # Prefer multi-page section bundles over tiny individual files
                if meta[p].get("num_pages", 0) > 10 or meta[p].get("outline_count", 0) >= 2:
                    score += 10
            if score > best_score:
                best_score = score
                best_p = p
        if best_p:
            return best_p

    # 2. General token overlap when KAC file has no 'КАЦ_' prefix
    kac_tokens = _extract_section_tokens(kac_filename)
    if kac_tokens:
        best_p, best_score = "", 0
        for p in candidates:
            p_tokens = set(_extract_section_tokens(p))
            overlap = sum(1 for t in kac_tokens if t in p_tokens)
            if overlap <= 0:
                continue
            score = overlap * 20
            if isinstance(meta.get(p), dict) and (
                meta[p].get("num_pages", 0) > 10 or meta[p].get("outline_count", 0) >= 2
            ):
                score += 5
            if score > best_score:
                best_score = score
                best_p = p
        if best_p:
            return best_p

    # 3. Single project-wide PDF bundle (arbitrary name like 'Обоснования.pdf')
    if meta:
        bundles = [
            p for p in candidates
            if isinstance(meta.get(p), dict)
            and (meta[p].get("outline_count", 0) >= 2 or meta[p].get("num_pages", 0) > 15)
        ]
        if len(bundles) == 1:
            return bundles[0]
    elif len(candidates) == 1:
        return candidates[0]

    return ""


def _select_page_span(matched_pages, prefer_pages=None):
    """Select tight contiguous page span (prevents merging distant hits across a big bundle)."""
    if not matched_pages:
        return None, None
    pages = sorted(set(matched_pages))
    if len(pages) == 1:
        return pages[0], pages[0]
    if pages[-1] - pages[0] <= 12:
        return pages[0], pages[-1]

    # Split into contiguous clusters (gap <= 2 pages)
    clusters = []
    cur = [pages[0]]
    for pg in pages[1:]:
        if pg - cur[-1] <= 2:
            cur.append(pg)
        else:
            clusters.append(cur)
            cur = [pg]
    clusters.append(cur)

    pref = set(prefer_pages or ())
    if pref:
        ranked = sorted(
            clusters,
            key=lambda cl: (sum(1 for pg in cl if pg in pref), len(cl), -cl[0]),
            reverse=True,
        )
        return ranked[0][0], ranked[0][-1]
    return clusters[0][0], clusters[0][-1]


class PdfMatcher:
    """Name-agnostic matcher linking KAC rows to both PDF bundles and individual KP PDFs.

    Resolution order:
      1. Direct individual PDF file match (exact/loose filename, rel_path, or non-bundle
         filename matching doc number / supplier + date) -> full PDF (pages 1..N).
      2. Preferred section bundle (exact/loose bookmark -> doc num -> supplier+date ->
         page text by filename/doc num/INN+date).
      3. Cross-PDF fallback across ALL indexed PDFs in pdf_index.json (bookmarks first,
         then strong page-text signals).
    """

    def __init__(self, pdf_idx):
        self.pdf_idx = pdf_idx or {}
        self.meta = {}
        self._cache = {}
        self._build_index()

    def _build_index(self):
        for pdf_key, data in self.pdf_idx.items():
            out = data.get("outline", [])
            num_p = data.get("num_pages") or len(data.get("pages", [])) or 1
            bookmarks = []
            for i, bm in enumerate(out):
                st = bm["page"]
                cur_depth = bm.get("depth", 0)
                en = num_p
                for j in range(i + 1, len(out)):
                    if out[j].get("depth", 0) <= cur_depth:
                        en = out[j]["page"] - 1
                        break
                if en < st:
                    en = st
                title = bm.get("title", "")
                bookmarks.append((norm_bm(title), norm_bm_loose(title), title, st, en))

            filename = data.get("filename") or os.path.basename(pdf_key)
            rel_path = (data.get("rel_path") or pdf_key).replace("\\", "/")
            pages_all = data.get("pages", [])
            folded_pages = [fold_homoglyphs(pg.get("text", "")) for pg in pages_all]
            is_bundle = bool(len(bookmarks) >= 2 or num_p > 20)

            self.meta[pdf_key] = {
                "filename": filename,
                "rel_path": rel_path,
                "rel_folded": fold_homoglyphs(rel_path),
                "bm_exact": {norm_bm(pdf_key), norm_bm(filename)},
                "bm_loose": {norm_bm_loose(pdf_key), norm_bm_loose(filename)},
                "name_folded": fold_homoglyphs(filename),
                "num_pages": num_p,
                "outline_count": len(bookmarks),
                "is_bundle": is_bundle,
                "has_pdf_sig": bool(data.get("has_pdf_sig")),
                "bookmarks": bookmarks,
                "pages": pages_all,
                "folded_pages": folded_pages,
            }

    def has_bookmarkless_bundle(self, preferred_pdf=""):
        if preferred_pdf and preferred_pdf in self.meta:
            m = self.meta[preferred_pdf]
            return m["outline_count"] == 0 and m["num_pages"] > 10
        return any(
            m["outline_count"] == 0 and m["num_pages"] > 15
            for m in self.meta.values()
        )

    def _empty_result(self, matched_pdf="", ambiguous=False, candidates=None, empty_pdf=False):
        if ambiguous:
            pstr = f"Неоднозначно ({len(candidates or [])} PDF)"
        elif empty_pdf:
            pstr = "Нет страниц (пустой PDF)"
        else:
            pstr = "Не найден в PDF"
        return {
            "found": False, "matched_pdf": matched_pdf, "match_mode": "ambiguous" if ambiguous else "",
            "ambiguous": ambiguous, "candidates": list(candidates or []), "empty_pdf": empty_pdf,
            "pages_str": pstr, "has_text": False,
            "is_scan_only": False, "is_ocr": False, "extractor": "",
            "encoding_issue": False, "blue_px_max": 0, "has_eds": False, "has_no_vat": False,
            "has_fio": False, "has_position": False,
            "has_delivery_incl": False, "has_pickup": False, "has_fx": False,
        }

    def _summarize_span(self, pdf_key, st, en, match_mode):
        meta = self.meta[pdf_key]
        pages_all = meta["pages"]
        if not pages_all or meta["num_pages"] <= 0:
            return self._empty_result(pdf_key, empty_pdf=True)
        st = max(1, min(st, len(pages_all)))
        en = max(st, min(en, len(pages_all)))
        pages = pages_all[st - 1:en]
        all_text = "\n".join(pg.get("text", "") for pg in pages)
        low = all_text.lower()
        has_text = any(pg.get("text_len", len(pg.get("text", ""))) > 40 for pg in pages)
        ocr_pages = [pg for pg in pages if pg.get("ocr_applied")]
        native_pages = [pg for pg in pages if pg.get("text_len", len(pg.get("text", ""))) > 40 and not pg.get("ocr_applied")]
        is_ocr = bool(has_text and ocr_pages and not native_pages)
        methods_cnt = Counter(
            pg.get("extraction_method", "")
            for pg in pages
            if pg.get("extraction_method") and pg.get("extraction_method") != "none"
        )
        extractor = methods_cnt.most_common(1)[0][0] if methods_cnt else ""
        # Separate position title vs actual person's FIO / initials (W10)
        has_position = bool(re.search(
            r"\b(?:директор|менеджер|исполнитель|подготовил|составил|руководитель|начальник|специалист|инженер|и\.п\.|ип)\b",
            low,
        ))
        has_fio = bool(
            re.search(r"[А-ЯЁ][а-яё]{2,}\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.", all_text)
            or re.search(r"[А-ЯЁ]\.\s*[А-ЯЁ]\.\s+[А-ЯЁ][а-яё]{2,}", all_text)
            or re.search(
                r"(?:директор|менеджер|исполнитель|подготовил|составил|руководитель|начальник|специалист|инженер|ип)\s*[:\-–—]?\s+[А-ЯЁ][а-яё]{2,}\s+[А-ЯЁ][а-яё]{2,}",
                all_text,
                flags=re.IGNORECASE,
            )
            and re.search(r"(?:[А-ЯЁ][а-яё]{2,}\s+[А-ЯЁ][а-яё]{2,})", all_text)
        )
        low_e = low.replace("ё", "е")
        has_eds = bool(
            any(pg.get("has_pdf_sig") for pg in pages)
            or (meta.get("has_pdf_sig") and match_mode == "file")
            or re.search(
                r"документ\s+подписан\s+(?:усиленной\s+)?(?:квалифицированной\s+)?электронной\s+подписью"
                r"|подписано\s+(?:усиленной\s+)?(?:квалифицированной\s+)?электронной\s+подписью"
                r"|(?:усиленн[а-я]+\s+)?квалифицированн[а-я]+\s+электронн[а-я]+\s+подпис[а-я]+"
                r"|сертификат\s*(?:эцп|эп|электронной\s+подписи)?\s*[:№#]?\s*[0-9a-fа-я]{8,}[\s\S]{0,200}?(?:владелец|действителен)",
                low_e,
            )
        )
        has_no_vat = bool(re.search(
            r"без\s+ндс|ндс\s+не\s+облагается|(?:^|[^а-яa-z0-9])усн(?:$|[^а-яa-z0-9])"
            r"|упрощенн[а-я]+\s+систем[а-я]+\s+налогообложен|не\s+является\s+плательщиком\s+ндс",
            low_e,
        ))
        has_deliv_pos = bool(re.search(
            r"(?<!без\s)доставк[а-я]*(?:\s+на\s+объект|\s+до\s+объект[а-я]*|\s+до\s+склад[а-я]*)?\s+(?:включ|учтен|бесплатн|за\s+счет\s+поставщик)"
            r"|(?<!без\s)(?<!возможна\s)с\s+доставк[а-я]*\s+(?:до|на)\s+объект"
            r"|(?<!без\s)с\s+учет[а-я]*\s+доставк",
            low_e,
        ))
        has_deliv_neg = bool(re.search(
            r"доставк[а-я]*[^\n.;]{0,65}(?:за\s+счет\s+(?:покупател|заказчик)|силами\s+(?:покупател|заказчик)|оплачивается\s+отдельно|не\s+включ|не\s+входит\s+в\s+(?:цен|стоимост))",
            low_e,
        ))
        return {
            "found": True,
            "matched_pdf": pdf_key,
            "match_mode": match_mode,
            "ambiguous": False,
            "candidates": [],
            "empty_pdf": False,
            "pages_str": f"с. {st}" if st == en else f"с. {st}-{en}",
            "has_text": has_text,
            "is_scan_only": not has_text,
            "is_ocr": is_ocr,
            "extractor": extractor,
            "encoding_issue": any(pg.get("encoding_issue") for pg in pages),
            "blue_px_max": max((pg.get("blue_px", 0) for pg in pages), default=0),
            "has_eds": has_eds,
            "has_no_vat": has_no_vat,
            "has_fio": has_fio,
            "has_position": has_position,
            "has_delivery_incl": has_deliv_pos and not has_deliv_neg,
            "has_pickup": bool(re.search(r"самовывоз|франко-склад|со\s+склада|без\s+учет[а-я]*\s+доставк", low_e)),
            "has_fx": bool(re.search(r"\b(usd|eur|евро|доллар|у\.е\.)\b", low_e)),
        }

    def _disambiguate_candidates(self, cands, inn, doc_date, supplier_tokens):
        """Order-invariant disambiguation of duplicate-basename PDFs using INN, date, and supplier text (P01)."""
        if not cands:
            return None, False
        if len(cands) == 1:
            return cands[0], False
        inn_clean = re.sub(r"\D", "", str(inn or ""))
        scored = []
        for pdf_key in sorted(cands):
            full_text = "\n".join(self.meta[pdf_key]["folded_pages"])
            sc = 0
            if inn_clean and len(inn_clean) >= 10 and inn_clean in full_text:
                sc += 100
            if doc_date and _date_in_text(doc_date, full_text):
                sc += 20
            sc += sum(10 for tok in supplier_tokens if tok in full_text)
            scored.append((sc, pdf_key))
        scored.sort(key=lambda x: (-x[0], x[1]))
        if scored[0][0] > 0 and scored[0][0] > scored[1][0]:
            return scored[0][1], False
        return None, True

    def _match_direct_file(self, doc_file, dnum, doc_date, supplier_tokens, inn=""):
        """Returns (pdf_key_or_None, is_ambiguous, candidates_list)."""
        if not doc_file:
            return None, False, []
        nk_exact = norm_bm(doc_file)
        nk_loose = norm_bm_loose(doc_file)
        doc_rel = fold_homoglyphs(str(doc_file).replace("\\", "/").strip())
        dnum_f = fold_homoglyphs(dnum) if dnum else ""

        # 1a. Relative path suffix match FIRST (disambiguates duplicate basenames across folders)
        if "/" in doc_rel:
            doc_rel_no_ext = doc_rel[:-4] if doc_rel.endswith(".pdf") else doc_rel
            rel_cands = []
            for pdf_key, m in self.meta.items():
                rel_f = m["rel_folded"]
                rel_no_ext = rel_f[:-4] if rel_f.endswith(".pdf") else rel_f
                if (
                    rel_f == doc_rel
                    or doc_rel.endswith("/" + rel_f)
                    or rel_f.endswith("/" + doc_rel)
                    or rel_no_ext == doc_rel_no_ext
                    or doc_rel_no_ext.endswith("/" + rel_no_ext)
                ):
                    rel_cands.append(pdf_key)
            if rel_cands:
                pick, amb = self._disambiguate_candidates(rel_cands, inn, doc_date, supplier_tokens)
                return pick, amb, rel_cands

        # 1b. Exact or loose stem match against any PDF filename / key (disambiguated by INN/date/supplier!)
        if nk_exact:
            ex_cands = [pk for pk, m in self.meta.items() if nk_exact in m["bm_exact"]]
            if ex_cands:
                pick, amb = self._disambiguate_candidates(ex_cands, inn, doc_date, supplier_tokens)
                return pick, amb, ex_cands
        if len(nk_loose) >= 4:
            ls_cands = [pk for pk, m in self.meta.items() if nk_loose in m["bm_loose"]]
            if ls_cands:
                pick, amb = self._disambiguate_candidates(ls_cands, inn, doc_date, supplier_tokens)
                return pick, amb, ls_cands

        # 1c. Non-bundle individual PDF filename match by whole-token doc_num or supplier+date
        scored = []
        for pdf_key, m in self.meta.items():
            if m["is_bundle"]:
                continue
            nf = m["name_folded"]
            has_num = bool(dnum_f and len(dnum_f) >= 3 and _num_in_text(dnum_f, nf))
            has_date = _date_in_text(doc_date, nf)
            sup_hits = sum(1 for tok in supplier_tokens if tok in nf)
            score = 0
            if has_num and (sup_hits > 0 or has_date):
                score = 100 + sup_hits * 10 + (10 if has_date else 0)
            elif sup_hits > 0 and has_date:
                score = 80 + sup_hits * 10
            elif has_num and len(dnum_f) >= 5 and not dnum_f.isdigit():
                score = 60
            if score > 0:
                scored.append((score, pdf_key))
        if scored:
            scored.sort(key=lambda x: (-x[0], x[1]))
            if len(scored) == 1 or scored[0][0] > scored[1][0]:
                return scored[0][1], False, [scored[0][1]]
            tied = [pk for sc, pk in scored if sc == scored[0][0]]
            pick, amb = self._disambiguate_candidates(tied, inn, doc_date, supplier_tokens)
            return pick, amb, tied
        return None, False, []

    def _match_bookmark_in_pdf(self, pdf_key, doc_file, dnum, doc_date, supplier_tokens):
        bms = self.meta[pdf_key]["bookmarks"]
        if not bms:
            return None, None
        nk_exact = norm_bm(doc_file) if doc_file else ""
        nk_loose = norm_bm_loose(doc_file) if doc_file else ""
        dnum_f = fold_homoglyphs(dnum) if dnum else ""

        if nk_exact:
            for bm_ex, _, _, s0, e0 in bms:
                if bm_ex == nk_exact:
                    return s0, e0
        if len(nk_loose) >= 4:
            for _, bm_ls, _, s0, e0 in bms:
                if bm_ls == nk_loose:
                    return s0, e0

        if dnum_f and len(dnum_f) >= 3:
            hits = []
            for bm_ex, bm_ls, _, s0, e0 in bms:
                if _num_in_text(dnum_f, bm_ex) or _num_in_text(dnum_f, bm_ls):
                    sup_score = sum(1 for tok in supplier_tokens if tok in bm_ls)
                    dt_match = _date_in_text(doc_date, bm_ex)
                    # Reject contradictory foreign bookmark (wrong date AND zero supplier overlap)
                    if doc_date and not dt_match and _text_has_any_date(bm_ex) and supplier_tokens and sup_score == 0:
                        continue
                    hits.append((sup_score * 10 + (5 if dt_match else 0), s0, e0))
            if hits:
                hits.sort(key=lambda x: (-x[0], x[1]))
                return hits[0][1], hits[0][2]

        # б/н fallback: bookmark contains supplier token AND document date
        if supplier_tokens and doc_date:
            hits = []
            for bm_ex, bm_ls, _, s0, e0 in bms:
                if _date_in_text(doc_date, bm_ex):
                    sup_score = sum(1 for tok in supplier_tokens if tok in bm_ls)
                    if sup_score > 0:
                        hits.append((sup_score, s0, e0))
            if hits:
                hits.sort(key=lambda x: (-x[0], x[1]))
                return hits[0][1], hits[0][2]

        return None, None

    def _match_text_in_pdf(self, pdf_key, doc_file, dnum, doc_date, supplier_tokens, inn, *, strict=False):
        folded_pages = self.meta[pdf_key]["folded_pages"]
        if not folded_pages:
            return None, None
        dnum_f = fold_homoglyphs(dnum) if dnum else ""
        inn_clean = re.sub(r"\D", "", str(inn or ""))

        def _page_has_supplier(pt):
            if inn_clean and len(inn_clean) >= 10 and inn_clean in pt:
                return True
            return any(tok in pt for tok in supplier_tokens)

        # 1. Exact filename stem in text (only meaningful stems >= 6 chars)
        if doc_file:
            base = norm_bm(doc_file)
            if len(base) >= 6:
                mp = [i + 1 for i, pt in enumerate(folded_pages) if base in pt]
                if mp:
                    return _select_page_span(mp)

        # 2. Whole-token document number in text (narrowed by supplier/INN/date when available)
        if dnum_f and len(dnum_f) >= 3:
            mp = [i + 1 for i, pt in enumerate(folded_pages) if _num_in_text(dnum_f, pt)]
            if mp:
                strong = [
                    pg for pg in mp
                    if _page_has_supplier(folded_pages[pg - 1])
                    or _date_in_text(doc_date, folded_pages[pg - 1])
                ]
                if strong:
                    return _select_page_span(strong, prefer_pages=strong)
                # Do NOT accept weak number-only match if supplier/date contradict the page (P02)
                if not strict and not (supplier_tokens or doc_date):
                    return _select_page_span(mp)
                if len(dnum_f) >= 5 and not dnum_f.isdigit() and not (
                    doc_date and all(_text_has_any_date(folded_pages[pg - 1]) and not _date_in_text(doc_date, folded_pages[pg - 1]) for pg in mp)
                ):
                    return _select_page_span(mp)

        # 3. INN + document date on the same page (rescues bookmarkless bundles & б/н КП)
        if inn_clean and len(inn_clean) >= 10 and doc_date:
            mp = [
                i + 1 for i, pt in enumerate(folded_pages)
                if inn_clean in pt and _date_in_text(doc_date, pt)
            ]
            if mp:
                return _select_page_span(mp)

        return None, None

    def resolve(self, preferred_pdf, doc_file, supplier="", inn="", doc_date="", code=""):
        dnum = extract_doc_num(doc_file)
        dt = extract_doc_date(doc_file, doc_date, code)
        key = (preferred_pdf or "", doc_file or "", norm_key(supplier), str(inn or ""), dt)
        if key in self._cache:
            return self._cache[key]

        if not self.pdf_idx or (not doc_file and not (inn and dt)):
            res = self._empty_result(preferred_pdf or "")
            self._cache[key] = res
            return res

        sup_tokens = extract_supplier_tokens(supplier, doc_file)

        # Tier 1: Direct individual PDF file match (order-invariant + disambiguated by INN/date/supplier!)
        direct_pdf, is_amb, amb_cands = self._match_direct_file(doc_file, dnum, dt, sup_tokens, inn=inn)
        if is_amb:
            res = self._empty_result(preferred_pdf or "", ambiguous=True, candidates=amb_cands)
            self._cache[key] = res
            return res
        if direct_pdf is not None:
            num_p = self.meta[direct_pdf]["num_pages"]
            res = self._summarize_span(direct_pdf, 1, num_p, "file")
            self._cache[key] = res
            return res

        # Tier 2: Search inside preferred section bundle (if matched)
        if preferred_pdf and preferred_pdf in self.meta:
            st, en = self._match_bookmark_in_pdf(preferred_pdf, doc_file, dnum, dt, sup_tokens)
            if st is not None:
                res = self._summarize_span(preferred_pdf, st, en, "bookmark")
                self._cache[key] = res
                return res
            st, en = self._match_text_in_pdf(
                preferred_pdf, doc_file, dnum, dt, sup_tokens, inn, strict=False
            )
            if st is not None:
                res = self._summarize_span(preferred_pdf, st, en, "text")
                self._cache[key] = res
                return res

        # Tier 3: Cross-PDF fallback across ALL other indexed PDFs (sorted for determinism)
        others = sorted(p for p in self.meta if p != preferred_pdf)
        for other_pdf in others:
            st, en = self._match_bookmark_in_pdf(other_pdf, doc_file, dnum, dt, sup_tokens)
            if st is not None:
                res = self._summarize_span(other_pdf, st, en, "bookmark")
                self._cache[key] = res
                return res

        for other_pdf in others:
            st, en = self._match_text_in_pdf(
                other_pdf, doc_file, dnum, dt, sup_tokens, inn, strict=True
            )
            if st is not None:
                res = self._summarize_span(other_pdf, st, en, "text")
                self._cache[key] = res
                return res

        res = self._empty_result(preferred_pdf or "")
        self._cache[key] = res
        return res


def _extract_path_rev_date(rel_path):
    """Extract latest chronological date (YYYY, MM, DD) from folder/file path if present."""
    s = str(rel_path or "")
    dates = []
    for m in re.finditer(r"(?<!\d)(\d{2})[._-](\d{2})[._-](20\d{2})(?!\d)", s):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            dates.append((y, mo, d))
    for m in re.finditer(r"(?<!\d)(20\d{2})[._-](\d{2})[._-](\d{2})(?!\d)", s):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            dates.append((y, mo, d))
    return max(dates) if dates else (0, 0, 0)


def _kac_content_codes(full_path):
    """Collect TC codes and section headers for distinguishing revision duplicates vs different sections."""
    codes = set()
    headers = set()
    try:
        wb = openpyxl.load_workbook(full_path, data_only=True, read_only=True)
        for ws_name in wb.sheetnames:
            ws = wb[ws_name]
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                c1 = norm_text(row[0]) if len(row) > 0 and row[0] is not None else ""
                c2 = norm_text(row[1]) if len(row) > 1 and row[1] is not None else ""
                if r_idx <= 15 and c1:
                    headers.add(norm_key(c1)[:60])
                if c2.startswith("ТЦ"):
                    codes.add(c2)
        wb.close()
    except Exception:
        pass
    return codes, headers


def _lsr_content_identity(rel_path, full_path):
    """Extract estimate identity (lsr_num, obj_name, osnovanie) so distinct sections sharing a basename aren't dropped."""
    lsr_num, obj_name, osnovanie = "", "", ""
    first_tc = ""
    try:
        wb = openpyxl.load_workbook(full_path, data_only=True, read_only=True)
        for ws_name in wb.sheetnames:
            ws = wb[ws_name]
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                c1 = norm_text(row[0]) if len(row) > 0 and row[0] is not None else ""
                c2 = norm_text(row[1]) if len(row) > 1 and row[1] is not None else ""
                if r_idx <= 40:
                    if "ЛОКАЛЬНЫЙ СМЕТНЫЙ РАСЧЕТ" in c1 and not lsr_num:
                        m = re.search(r"№\s*([0-9-]+)", c1)
                        lsr_num = m.group(1) if m else c1
                    if r_idx == 16 and c1 and not obj_name:
                        obj_name = c1
                    if c1 == "Основание" and c2 and not osnovanie:
                        osnovanie = c2
                if c2.startswith("ТЦ") and not first_tc:
                    first_tc = c2
                    break
            if lsr_num or osnovanie or first_tc:
                break
        wb.close()
    except Exception:
        pass
    if lsr_num or obj_name or osnovanie:
        return (norm_key(lsr_num), norm_key(obj_name), norm_key(osnovanie))
    if first_tc:
        return ("tc", first_tc)
    # Empty/unlabeled sheets in distinct non-dated folders stay distinct
    if _extract_path_rev_date(rel_path) != (0, 0, 0):
        return ("dated_rev",)
    return ("rel", norm_key(os.path.dirname(rel_path)))


def discover_unique_kacs(kac_dir, return_excluded=False):
    """Find KAC .xlsx files recursively; deduplicate ONLY true revision copies, keeping distinct section folders."""
    if os.path.isfile(kac_dir):
        fn = os.path.basename(kac_dir)
        res = [(fn, fn, kac_dir)]
        return (res, []) if return_excluded else res
    by_name = defaultdict(list)
    for root, dirs, files in os.walk(kac_dir):
        dirs.sort()
        for fn in sorted(files):
            if fn.endswith(".xlsx") and not fn.startswith("~$"):
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, kac_dir).replace("\\", "/")
                by_name[fn].append((os.path.getmtime(full), rel, full))
    selected = []
    excluded_dups = []
    for fn, entries in sorted(by_name.items()):
        if len(entries) == 1:
            selected.append((entries[0][1], fn, entries[0][2]))
            continue
        # Cluster entries that represent revisions of the SAME KAC table
        infos = [(e, *_kac_content_codes(e[2])) for e in entries]
        clusters = []  # list of lists of (entry, codes, headers)
        for item in infos:
            e_cur, codes_cur, hdrs_cur = item
            placed = False
            for cl in clusters:
                e_rep, codes_rep, hdrs_rep = cl[0]
                same_kac = False
                if codes_cur and codes_rep:
                    overlap = len(codes_cur & codes_rep) / max(1, min(len(codes_cur), len(codes_rep)))
                    if overlap >= 0.30:
                        same_kac = True
                elif not codes_cur and not codes_rep:
                    # Only merge empty/code-less KACs if they sit in dated revision folders
                    if _extract_path_rev_date(e_cur[1]) != (0, 0, 0) and _extract_path_rev_date(e_rep[1]) != (0, 0, 0):
                        if hdrs_cur == hdrs_rep:
                            same_kac = True
                if same_kac:
                    cl.append(item)
                    placed = True
                    break
            if not placed:
                clusters.append([item])
        multi_clusters = len(clusters) > 1
        for cl in clusters:
            cl_entries = [x[0] for x in cl]
            cl_entries.sort(key=lambda x: (_extract_path_rev_date(x[1]), x[0], x[1]))
            win_rel, win_full = cl_entries[-1][1], cl_entries[-1][2]
            disp_fn = win_rel if multi_clusters else fn
            selected.append((win_rel, disp_fn, win_full))
            for old in cl_entries[:-1]:
                excluded_dups.append((fn, old[1], win_rel))
    return (selected, excluded_dups) if return_excluded else selected


def discover_unique_lsrs(lsr_dir):
    """Find all LSR .xlsx files; deduplicate only true revisions of the same estimate, preserving distinct sections."""
    if os.path.isfile(lsr_dir):
        fn = os.path.basename(lsr_dir)
        return [(fn, fn, lsr_dir)], []
    by_name = defaultdict(list)
    for root, dirs, files in os.walk(lsr_dir):
        dirs.sort()
        for fn in sorted(files):
            if fn.endswith(".xlsx") and not fn.startswith("~$"):
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, lsr_dir).replace("\\", "/")
                by_name[fn].append((os.path.getmtime(full), rel, full))
    selected = []
    excluded_dups = []
    for fn, entries in sorted(by_name.items()):
        if len(entries) == 1:
            selected.append((entries[0][1], fn, entries[0][2]))
            continue
        by_ident = defaultdict(list)
        for e in entries:
            ident = _lsr_content_identity(e[1], e[2])
            by_ident[ident].append(e)
        multi_ident = len(by_ident) > 1
        for _ident, grp_entries in sorted(by_ident.items(), key=lambda kv: kv[1][0][1]):
            grp_entries.sort(key=lambda x: (_extract_path_rev_date(x[1]), x[0], x[1]))
            win_rel, win_full = grp_entries[-1][1], grp_entries[-1][2]
            disp_fn = win_rel if multi_ident else fn
            selected.append((win_rel, disp_fn, win_full))
            for old in grp_entries[:-1]:
                excluded_dups.append((fn, old[1], win_rel))
    return selected, excluded_dups


def main():
    p = argparse.ArgumentParser(description="Build 5-sheet 11pt KAC & LSR Audit Excel Workbook.")
    p.add_argument("--lsr-dir", required=True, help="Root folder containing LSR .xlsx files")
    p.add_argument("--kac-dir", required=True, help="Folder containing KAC .xlsx files")
    p.add_argument("--pdf-index", default="", help="Optional pdf_index.json from extract_pdfs.py")
    p.add_argument("--market-json", default="", help="Optional market_prices.json (structured v2 items[]/by_id{} or legacy by_pos{})")
    p.add_argument("--market-scope", choices=("", "pareto", "all", "none"), default="",
                   help="Market check scope: 'pareto' (80%% budget or >=50k RUB), 'all' (100%% of positions incl. minor), or 'none' (421/pr + PDF only)")
    p.add_argument("--pareto-budget-pct", type=float, default=0.80,
                   help="Budget share cutoff for Pareto scope (default: 0.80 = 80%%)")
    p.add_argument("--pareto-min-sum", type=float, default=50000.0,
                   help="Minimum position total without VAT (RUB) included in Pareto scope (default: 50000)")
    p.add_argument("--export-market-queue", default="",
                   help="Optional path to export sorted market-search queue JSON with stable item_id for batch processing")
    p.add_argument("--strict-coverage", action="store_true",
                   help="Post-registry strict gate: require 100%% documented coverage within chosen --market-scope, structured v2 offers[]/evidence_url/queries, no mass supplier rules, no duplicates/dangling entries (exit code 2 on violation)")
    p.add_argument("--strict-market", action="store_true",
                   help="Fail with exit code 2 if any priced entry in --market-json has <3 unique supplier domains, empty note, or (with --market-scope all) any position is unaccounted for")
    p.add_argument("--local-regions", default="санкт-петербург,ленинградск,гатчина,всеволожск,колпино,пушкин,мурино,шушары",
                   help="Comma-separated local region/city tokens matching construction site")
    p.add_argument("--region-label", default="СПб/ЛО", help="Short display label for construction region")
    p.add_argument("--quarter-label", default="", help="Price-level quarter label (e.g. '3 кв. 2026'); auto-detected from KAC if omitted")
    p.add_argument("--audit-date", default=datetime.now().strftime("%Y-%m-%d"), help="Audit date YYYY-MM-DD")
    p.add_argument("--q-end", default="", help="Optional price-level quarter end date YYYY-MM-DD (e.g. 2026-09-30)")
    p.add_argument("--vat", type=float, default=None, help="VAT rate as decimal (e.g. 0.22); auto-detected from KAC if omitted")
    p.add_argument("--title", default="Реестр позиций по КП (КАЦ / ТЦ) с аудитом по Приказу Минстроя № 421/пр",
                   help="Main title for Sheet 1")
    p.add_argument("--out", required=True, help="Output .xlsx path")
    args = p.parse_args()

    try:
        audit_dt = datetime.strptime(args.audit_date, "%Y-%m-%d")
    except ValueError:
        print(f"[ERROR] Некорректный формат --audit-date '{args.audit_date}' (ожидается YYYY-MM-DD)", file=sys.stderr)
        sys.exit(2)
    six_months_ago = subtract_calendar_months(audit_dt, 6)
    try:
        q_end_dt = datetime.strptime(args.q_end, "%Y-%m-%d") if args.q_end else None
    except ValueError:
        print(f"[ERROR] Некорректный формат --q-end '{args.q_end}' (ожидается YYYY-MM-DD)", file=sys.stderr)
        sys.exit(2)
    local_tokens = [t.strip().lower() for t in args.local_regions.split(",") if t.strip()]

    for flag_lbl, path_val in (("--lsr-dir", args.lsr_dir), ("--kac-dir", args.kac_dir)):
        if not os.path.exists(path_val):
            print(f"[ERROR] Путь {flag_lbl} не найден: {path_val}", file=sys.stderr)
            sys.exit(2)

    # Load optional PDF index (fail explicitly if a path was passed but does not exist!)
    pdf_idx = {}
    if args.pdf_index:
        if not os.path.exists(args.pdf_index):
            print(f"[ERROR] Файл --pdf-index не найден: {args.pdf_index}", file=sys.stderr)
            sys.exit(2)
        try:
            with open(args.pdf_index, encoding="utf-8") as f:
                pdf_idx = json.load(f)
        except Exception as exc:
            print(f"[ERROR] Не удалось прочитать JSON --pdf-index ({args.pdf_index}): {exc}", file=sys.stderr)
            sys.exit(2)

    pdf_matcher = PdfMatcher(pdf_idx)

    def get_pdf_info(pdf_file, doc_file, supplier="", inn="", doc_date="", code=""):
        return pdf_matcher.resolve(
            pdf_file, doc_file, supplier=supplier, inn=inn, doc_date=doc_date, code=code
        )

    # Effective market scope: require explicit scope when --strict-coverage/--strict-market is given without file (W21)
    if args.market_json and not os.path.exists(args.market_json):
        print(f"[market-validator] [ERROR] Файл --market-json не найден: {args.market_json}", file=sys.stderr)
        sys.exit(2)
    has_market_file = bool(args.market_json)
    if (args.strict_coverage or args.strict_market) and not args.market_scope and not has_market_file:
        print(
            "[market-validator] [ERROR] Указан --strict-coverage/--strict-market без --market-scope и --market-json. "
            "Задайте явно --market-scope all|pareto (и --market-json) либо --market-scope none для отключения рыночной проверки.",
            file=sys.stderr,
        )
        sys.exit(2)
    market_scope = args.market_scope or ("pareto" if has_market_file else "none")
    min_sum_k = int(round(args.pareto_min_sum / 1000.0)) if args.pareto_min_sum >= 1000 else int(round(args.pareto_min_sum))
    minor_note = f"Вне отсечки Парето (мелкие комплектующие <{min_sum_k} тыс. руб., оставлено без заливки)"
    mj_raw = {}
    if market_scope != "none" and has_market_file:
        try:
            with open(args.market_json, encoding="utf-8") as f:
                mj_raw = json.load(f)
        except Exception as exc:
            print(f"[market-validator] [ERROR] Не удалось прочитать JSON --market-json ({args.market_json}): {exc}", file=sys.stderr)
            sys.exit(2)
        if isinstance(mj_raw, dict) and "minor_note" in mj_raw:
            minor_note = mj_raw["minor_note"]

    # 1. Load KAC files (ALL visible sheets, dynamic row detection, uncached formula & conflict tracking)
    kac_by_code_all, kac_all = defaultdict(list), []
    kac_by_inn, kac_groups = defaultdict(list), defaultdict(list)
    vat_samples = Counter()
    kac_files_seen = []
    kac_sheets_inventory = []
    detected_quarter = ""

    kac_discovered, excluded_kac_dups = discover_unique_kacs(args.kac_dir, return_excluded=True)
    for _rel_kac, fn, full_kac_path in kac_discovered:
        kac_files_seen.append(fn)
        pdf_f = detect_pdf_for_kac(fn, pdf_idx)
        wb_v = openpyxl.load_workbook(full_kac_path, data_only=True, read_only=True)
        wb_f = openpyxl.load_workbook(full_kac_path, data_only=False, read_only=True)
        for ws_name in wb_v.sheetnames:
            ws_v = wb_v[ws_name]
            if getattr(ws_v, "sheet_state", "visible") != "visible":
                continue
            ws_f = wb_f[ws_name]
            kac_sheets_inventory.append((fn, ws_name))
            cur_sec = ""
            for r_idx, (row, frow) in enumerate(
                zip(ws_v.iter_rows(values_only=True), ws_f.iter_rows(values_only=True)), 1
            ):
                if r_idx <= 12 and not detected_quarter:
                    for cell_v in row:
                        if isinstance(cell_v, str) and re.search(r"\b[1-4I]+\s*кв", cell_v, re.I):
                            detected_quarter = norm_text(cell_v).replace(" г.", "")
                            break
                c1 = str(row[0]).strip() if len(row) > 0 and row[0] is not None else ""
                c2 = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                if c1 and not c2 and "раздел" in c1.lower():
                    cur_sec = c1
                    continue
                if not c2.startswith("ТЦ"):
                    continue

                # Check uncached formulas on numeric KAC cells (W05)
                kac_uncached = []
                for col_i, col_lbl in ((6, "G"), (7, "H"), (10, "K"), (11, "L"), (13, "N"), (15, "P"), (18, "S"), (19, "T")):
                    v_cell = row[col_i] if len(row) > col_i else None
                    f_cell = frow[col_i] if len(frow) > col_i else None
                    if v_cell is None and isinstance(f_cell, str) and f_cell.strip().startswith("="):
                        kac_uncached.append(f"{col_lbl}{r_idx}='{f_cell.strip()}'")

                base_num = c1.split(".")[0] if "." in c1 else c1
                parts = c2.split("_")
                inn = norm_text(row[23]) if len(row) > 23 and row[23] is not None else (parts[3] if len(parts) > 3 else "")
                p_vat = _parse_cell_float(row[6]) if len(row) > 6 else None
                p_novat = _parse_cell_float(row[7]) if len(row) > 7 else None
                # Only sample VAT-bearing rows (>3%) so USN rows (p_vat == p_novat) never zero out project VAT
                if p_vat and p_novat and p_novat > 0 and p_vat > p_novat * 1.03:
                    vat_samples[round(p_vat / p_novat - 1, 2)] += 1
                k_raw = row[10] if len(row) > 10 else None
                k_parsed = _parse_cell_float(k_raw)
                k_conv_num = k_parsed if (k_parsed is not None and k_parsed > 0) else None
                row_txt_joined = " ".join(
                    str(cell_v).lower().replace("ё", "е")
                    for cell_v in row[:33]
                    if isinstance(cell_v, str)
                )
                has_no_vat_mark = bool(re.search(
                    r"без\s+ндс|ндс\s+не\s+облагается|(?:^|[^а-яa-z0-9])усн(?:$|[^а-яa-z0-9])",
                    row_txt_joined,
                ))
                gk = (fn, ws_name, cur_sec, base_num)
                rec = {
                    "kac_file": fn,
                    "kac_sheet": ws_name,
                    "kac_row": r_idx,
                    "kac_short": fn.replace("Раздел ПД №12_", "").replace(".xlsx", ""),
                    "pdf_file": pdf_f,
                    "kac_num": c1,
                    "group_key": gk,
                    "code": c2,
                    "name_pd": norm_text(row[2]) if len(row) > 2 else "",
                    "name_doc": norm_text(row[3]) if len(row) > 3 else "",
                    "unit_pd": norm_text(row[4]) if len(row) > 4 else "",
                    "unit_doc": norm_text(row[5]) if len(row) > 5 else "",
                    "p_vat": p_vat,
                    "p_novat_doc": p_novat,
                    "p_unit": _parse_cell_float(row[11]) if len(row) > 11 else None,
                    "date_col": norm_text(row[8]) if len(row) > 8 else "",
                    "k_conv": k_raw,
                    "k_conv_num": k_conv_num,
                    "has_no_vat_mark": has_no_vat_mark,
                    "deliv_rub": _parse_cell_float(row[13]) if len(row) > 13 and _parse_cell_float(row[13]) is not None else 0.0,
                    "zsr_pct": _parse_cell_float(row[14]) if len(row) > 14 and _parse_cell_float(row[14]) is not None else 0.0,
                    "zsr_rub": _parse_cell_float(row[15]) if len(row) > 15 and _parse_cell_float(row[15]) is not None else 0.0,
                    "extra_rub": _parse_cell_float(row[18]) if len(row) > 18 and _parse_cell_float(row[18]) is not None else 0.0,
                    "smet_price": _parse_cell_float(row[19]) if len(row) > 19 else None,
                    "supplier": norm_text(row[20]) if len(row) > 20 else "",
                    "kpp": norm_text(row[22]) if len(row) > 22 and row[22] is not None else "",
                    "inn": inn,
                    "site": norm_text(row[24]) if len(row) > 24 and row[24] is not None else "",
                    "city": norm_text(row[25]) if len(row) > 25 and row[25] is not None else "",
                    "status_code": row[26] if len(row) > 26 else None,
                    "doc_file": norm_text(row[31]) if len(row) > 31 and row[31] is not None else "",
                    "uncached_formulas": kac_uncached,
                }
                kac_by_code_all[c2].append(rec)
                kac_all.append(rec)
                kac_groups[gk].append(rec)
                if inn:
                    kac_by_inn[inn].append(rec)
        wb_v.close()
        wb_f.close()

    # Deterministically sort duplicate KAC code records and detect conflicts (W24)
    kac_code_conflicts = {}
    for code_k, recs in kac_by_code_all.items():
        recs.sort(key=lambda x: (x["kac_file"], x["kac_sheet"], x["kac_row"]))
        if len(recs) > 1:
            sigs = {
                (r["smet_price"], norm_key(r["supplier"]), norm_key(r["city"]), r["inn"], norm_key(r["doc_file"]), normalize_unit(r["unit_pd"]))
                for r in recs
            }
            if len(sigs) > 1:
                kac_code_conflicts[code_k] = [f"{r['kac_file']}!{r['kac_sheet']}:R{r['kac_row']}" for r in recs]

    vat_rate = args.vat if args.vat is not None else (vat_samples.most_common(1)[0][0] if vat_samples else 0.22)
    vat_mult = round(1.0 + vat_rate, 4)
    vat_pct_label = int(round(vat_rate * 100))
    quarter_label = args.quarter_label or detected_quarter or "квартал сметы"
    region_label = args.region_label

    # 2. Discover & parse unique LSRs (ALL visible sheets, dynamic row detection, non-standard code & formula checks)
    lsr_files, excluded_dups = discover_unique_lsrs(args.lsr_dir)
    raw_rows = []
    unparsed_lsr_candidates = []
    used_kac_files = set()
    used_kac_groups = set()
    _NONSTD_CODE_RE = re.compile(r"^(?:кп|прайс|счет|счёт|оферт|price|kp)(?:[\s_№#.-]|$)", re.IGNORECASE)

    for rel, fn, full in lsr_files:
        wb_v = openpyxl.load_workbook(full, data_only=True, read_only=True)
        wb_f = openpyxl.load_workbook(full, data_only=False, read_only=True)
        for ws_name in wb_v.sheetnames:
            ws_v = wb_v[ws_name]
            if getattr(ws_v, "sheet_state", "visible") != "visible":
                continue
            ws_f = wb_f[ws_name]
            lsr_num, obj_name, osnovanie = "", "", ""
            for r_idx, (row, frow) in enumerate(
                zip(ws_v.iter_rows(values_only=True), ws_f.iter_rows(values_only=True)), 1
            ):
                c1 = norm_text(row[0]) if len(row) > 0 and row[0] is not None else ""
                c2 = norm_text(row[1]) if len(row) > 1 and row[1] is not None else ""

                # Header metadata can appear in top rows (without skipping TC rows if a template starts earlier! W16)
                if not c2.startswith("ТЦ"):
                    if r_idx <= 40:
                        if "ЛОКАЛЬНЫЙ СМЕТНЫЙ РАСЧЕТ" in c1:
                            m = re.search(r"№\s*([0-9-]+)", c1)
                            lsr_num = m.group(1) if m else c1
                        if r_idx == 16 and c1:
                            obj_name = c1
                        if c1 == "Основание" and c2:
                            osnovanie = c2

                    # Detect non-standard commercial-proposal candidate rows (W17)
                    name_cand = norm_text(row[2]) if len(row) > 2 and row[2] is not None else ""
                    qty_cand = _parse_cell_float(row[10]) if len(row) > 10 else None
                    price_cand = _parse_cell_float(row[13]) if len(row) > 13 else None
                    tot_cand = _parse_cell_float(row[15]) if len(row) > 15 else None
                    is_nonstd_code = bool(c2 and _NONSTD_CODE_RE.match(c2) and name_cand)
                    is_codeless_mo = bool(
                        not c2 and name_cand and re.search(r"(?:\b|\n)[МО]$", str(row[0] or "").strip())
                        and ((price_cand or 0) > 0 or (tot_cand or 0) > 0)
                    )
                    if is_nonstd_code or is_codeless_mo:
                        unparsed_lsr_candidates.append({
                            "lsr_file": rel,
                            "sheet": ws_name,
                            "row": r_idx,
                            "code": c2 or "(пустой шифр М/О)",
                            "name": name_cand,
                            "total_no_vat": round(tot_cand if tot_cand is not None else ((qty_cand or 0.0) * (price_cand or 0.0)), 2),
                            "reason": f"нестандартный шифр '{c2}' (ожидается 'ТЦ_...')" if is_nonstd_code else "строка М/О с ценой без шифра ТЦ",
                        })
                    continue

                pos_num = c1
                name = norm_text(row[2]) if len(row) > 2 and row[2] is not None else ""
                unit = norm_text(row[7]) if len(row) > 7 and row[7] is not None else ""
                unit_clean = normalize_unit(unit) or unit

                # Detect uncached Excel formulas on numeric LSR cells (W05)
                lsr_uncached = []
                for col_i, col_lbl in ((10, "K"), (13, "N"), (15, "P")):
                    v_cell = row[col_i] if len(row) > col_i else None
                    f_cell = frow[col_i] if len(frow) > col_i else None
                    if v_cell is None and isinstance(f_cell, str) and f_cell.strip().startswith("="):
                        lsr_uncached.append(f"{col_lbl}{r_idx}='{f_cell.strip()}'")

                qty_val = _parse_cell_float(row[10]) if len(row) > 10 else None
                up_val = _parse_cell_float(row[13]) if len(row) > 13 else None
                src_tot_val = _parse_cell_float(row[15]) if len(row) > 15 else None

                qty = qty_val if qty_val is not None else 0.0
                unit_price = up_val if up_val is not None else 0.0
                calc_total = round(qty * unit_price, 2) if (qty_val is not None and up_val is not None) else 0.0

                # Check LSR arithmetic tolerance (<=0.5%, W01)
                lsr_arith_diff = 0.0
                lsr_arith_err = False
                if src_tot_val is not None and qty_val is not None and up_val is not None:
                    lsr_arith_diff = round(src_tot_val - calc_total, 2)
                    base = max(abs(calc_total), abs(src_tot_val))
                    if (base == 0 and abs(lsr_arith_diff) > 0.05) or (
                        base > 0 and abs(lsr_arith_diff) / base > 0.005 and abs(lsr_arith_diff) > 0.05
                    ):
                        lsr_arith_err = True

                # Unified total_no_vat across ALL sheets = calc_total (matches Sheet 1 formula =ROUND(G*H, 2))
                total_no_vat = calc_total

                # Match LSR row to KAC (storing conflict metadata if duplicate KAC codes disagree, W24)
                code_matches = kac_by_code_all.get(c2, [])
                kac = code_matches[0] if code_matches else None
                kac_conflict = kac_code_conflicts.get(c2, [])
                if not kac:
                    parts = c2.split("_")
                    inn = parts[3] if len(parts) > 3 else ""
                    nk = norm_key(name)
                    # Pass 2a: exact name_pd + matching price (preferring matching unit)
                    for cand in kac_all:
                        if cand["smet_price"] is not None and up_val is not None and abs(cand["smet_price"] - unit_price) < 0.05:
                            if norm_key(cand["name_pd"]) == nk and (
                                not unit_clean or not cand["unit_pd"] or normalize_unit(unit_clean) == normalize_unit(cand["unit_pd"])
                            ):
                                kac = cand
                                break
                    if not kac:
                        for cand in kac_all:
                            if cand["smet_price"] is not None and up_val is not None and abs(cand["smet_price"] - unit_price) < 0.05:
                                if norm_key(cand["name_pd"]) == nk:
                                    kac = cand
                                    break
                    # Pass 2b: INN + matching price ONLY when name and unit are not incompatible (H-2)
                    if not kac and inn:
                        for cand in kac_all:
                            if (
                                cand["inn"] == inn
                                and cand["smet_price"] is not None
                                and up_val is not None
                                and abs(cand["smet_price"] - unit_price) < 0.05
                                and not _names_seem_incompatible(name, cand["name_pd"])
                                and (not unit_clean or not cand["unit_pd"] or normalize_unit(unit_clean) == normalize_unit(cand["unit_pd"]))
                            ):
                                kac = cand
                                break
                    if not kac and inn and inn in kac_by_inn:
                        kac = {"supplier": kac_by_inn[inn][0]["supplier"],
                               "status_code": kac_by_inn[inn][0]["status_code"], "inn": inn}

                if kac and "kac_file" in kac:
                    used_kac_files.add(kac["kac_file"])
                    used_kac_groups.add(kac["group_key"])

                if kac:
                    supplier = kac["supplier"]
                    st = kac.get("status_code")
                    status_label = "Производитель" if st == 1 else ("Поставщик" if st == 2 else "")
                else:
                    parts = c2.split("_")
                    inn = parts[3] if len(parts) > 3 else ""
                    supplier = f"Не найден в КАЦ (ИНН {inn})" if inn else "Не указан (код ТЦ_ без КАЦ)"
                    status_label = ""

                raw_rows.append({
                    "lsr_file": rel, "lsr_sheet": ws_name, "lsr_row": r_idx,
                    "lsr_num": lsr_num, "obj_name": obj_name,
                    "sec_pd": clean_section_pd(osnovanie, fn), "pos_num": pos_num,
                    "code": c2, "name": name, "supplier": supplier, "status_label": status_label,
                    "unit": unit_clean, "qty": qty, "unit_price_no_vat": unit_price,
                    "total_no_vat": total_no_vat,
                    "source_total_no_vat": src_tot_val,
                    "lsr_arith_diff": lsr_arith_diff,
                    "lsr_arith_err": lsr_arith_err,
                    "lsr_uncached": lsr_uncached,
                    "kac": kac,
                    "kac_conflict": kac_conflict,
                })
        wb_v.close()
        wb_f.close()

    # 3. Evaluate 11-point audit on EVERY raw LSR row BEFORE aggregation (order-invariant! W07, W25)
    def eval_row_audit(rr):
        kac = rr["kac"]
        lsr_code = rr["code"]
        lsr_price = rr["unit_price_no_vat"]
        lsr_addr = f"{rr['lsr_file']}!{rr['lsr_sheet']}:R{rr['lsr_row']}"
        issues, recs = [], []
        ch_levels = {f"ch{i}": "ok" for i in range(1, 12)}

        if not kac or "kac_file" not in kac:
            missing_levels = {f"ch{i}": "crit" for i in range(1, 12)}
            return {
                "kac_ref": "Нет в КАЦ", "doc_file": "Нет КАЦ",
                "ch1": "Нет данных (нет КАЦ)", "ch2": "Нет данных (нет КАЦ)", "ch3": "Нет данных (нет КАЦ)",
                "ch4": "Нет данных (нет КАЦ)", "ch5": "Нет данных (нет КАЦ)", "ch6": "Нет (нет КАЦ)",
                "ch7": "Нет данных (нет КАЦ)", "ch8": "Нет данных (нет КАЦ)",
                "ch9": "Нет (нет КАЦ)", "ch10": "Нет (нет КАЦ)", "ch11": "Нет (шифр не привязан к КАЦ)",
                "ch_levels": missing_levels,
                "status": "❌ Критическая ошибка",
                "issues": "[КАЦ] Позиция отсутствует в таблицах КАЦ (нет обосновывающего документа).",
                "recs": "[Сметчик] Включить позицию в таблицу КАЦ, приложить 3 КП от разных ИНН и присвоить шифр ТЦ по 421/пр.",
                "pdf_info": None,
            }

        kac_ref = f"{kac['kac_short']} / поз. {kac['kac_num']}"
        doc_file = kac["doc_file"]
        pdf_info = get_pdf_info(
            kac["pdf_file"],
            doc_file,
            supplier=kac["supplier"],
            inn=kac["inn"],
            doc_date=kac["date_col"],
            code=kac["code"],
        )

        # ЧЛ-1: Вид документа (с квадратными скобками или без них)
        dt_lvl, ch1 = classify_doc_type(doc_file)
        is_pricelist = (ch1 == "Да (Прейскурант)")
        if dt_lvl == "warn":
            ch_levels["ch1"] = "warn"
            if "Счет" in ch1:
                issues.append("[п.1 Вид документа] Приложен Счет вместо КП/прайс-листа.")
                recs.append("[Сметчик] Подтвердить статус счета-оферты либо запросить у поставщика КП.")
            else:
                issues.append("[п.1 Вид документа] Не определен вид обосновывающего документа.")
                recs.append("[Сметчик] Указать вид документа (КП / прейскурант) в ст. 32 КАЦ по п. 14 421/пр.")

        # ЧЛ-2: Заверение (печать/подпись, ЭЦП или прейскурант)
        if not pdf_idx:
            ch2 = "Требует виз. проверки (PDF не индексированы)"
            ch_levels["ch2"] = "warn"
            recs.append("[Сметчик] Проиндексировать файлы КП (PDF) и проверить наличие подписи и печати.")
        elif pdf_info.get("ambiguous"):
            ch2 = f"Неоднозначно ({len(pdf_info.get('candidates', []))} PDF с одинаковым именем)"
            ch_levels["ch2"] = "warn"
            issues.append(f"[п.1 Заверение] Неоднозначное совпадение PDF для '{doc_file}': {', '.join(pdf_info.get('candidates', [])[:3])}.")
            recs.append("[Сметчик] Уточнить путь к файлу КП в ст. 32 КАЦ и проверить подпись/печать вручную.")
        elif pdf_info.get("empty_pdf"):
            ch2 = "Нет (пустой PDF без страниц)"
            ch_levels["ch2"] = "crit"
            issues.append(f"[п.1 Заверение] Файл PDF для '{doc_file}' не содержит страниц (ошибка чтения или пустой файл).")
            recs.append("[Сметчик] Перевыгрузить корректный PDF-файл КП с подписью и печатью.")
        elif not pdf_info["found"]:
            if pdf_matcher.has_bookmarkless_bundle(kac["pdf_file"]):
                target_lbl = kac["pdf_file"] or "сборнике PDF"
                ch2 = f"Требует виз. проверки (в {target_lbl} нет закладок)"
                ch_levels["ch2"] = "warn"
                issues.append(f"[п.1 Заверение] В {target_lbl} нет закладок для автосопоставления.")
                recs.append(f"[Сметчик] Проверить подпись и печать в {target_lbl} визуально.")
            else:
                ch2 = "Нет (документ не найден в PDF)"
                ch_levels["ch2"] = "crit"
                issues.append(f"[п.1 Заверение] Документ '{doc_file}' не найден в {kac['pdf_file'] or 'PDF'}.")
                recs.append("[Сметчик] Приложить скан подписанного КП в сборник или папку PDF.")
        elif pdf_info["blue_px_max"] >= 350:
            ch2 = f"Да (признак печати/подписи в PDF, {pdf_info['pages_str']})"
        elif pdf_info.get("has_eds"):
            ch2 = f"Да (признак ЭЦП в PDF, {pdf_info['pages_str']})"
        elif is_pricelist:
            ch2 = f"Замечание (прайс-лист без печати, {pdf_info['pages_str']})"
            ch_levels["ch2"] = "warn"
            issues.append(f"[п.1 Заверение] Прейскурант ({pdf_info['pages_str']}) без печати (проверить URL и дату).")
            recs.append("[Сметчик] Проверить наличие URL-адреса и даты выгрузки на скриншоте прейскуранта.")
        elif pdf_info["is_scan_only"] or pdf_info.get("is_ocr"):
            scan_lbl = "ч/б скан, OCR" if pdf_info.get("is_ocr") else "ч/б скан"
            ch2 = f"Требует виз. проверки ({scan_lbl}, {pdf_info['pages_str']})"
            ch_levels["ch2"] = "warn"
            issues.append(f"[п.1 Заверение] Ч/б скан ({pdf_info['pages_str']}), требуется визуальная проверка.")
            recs.append("[Сметчик] Проверить наличие подписи и печати на ч/б скане визуально.")
        else:
            ch2 = f"Нет (в PDF без печати/подписи, {pdf_info['pages_str']})"
            ch_levels["ch2"] = "crit"
            issues.append(f"[п.1 Заверение] В PDF ({pdf_info['pages_str']}) не обнаружены печать и подпись.")
            recs.append("[Поставщик] Предоставить скан КП с подписью и печатью.")

        # ЧЛ-3: Дата <= 6 календарных мес. + сверка дат из шифра, гр. 9 КАЦ и имени файла (W06, W14)
        parts = kac["code"].split("_")
        code_dt_str = parts[4] if (len(parts) > 4 and re.match(r"^\d{2}\.\d{2}\.\d{4}$", parts[4])) else ""
        col_dt_str = extract_doc_date(kac["date_col"])
        file_dt_str = extract_doc_date(doc_file)
        dt_str = code_dt_str or file_dt_str or col_dt_str
        distinct_dts = [d for d in dict.fromkeys((code_dt_str, col_dt_str, file_dt_str)) if d]

        if dt_str:
            parsed_dts = []
            bad_dt_str = ""
            for d_cand in distinct_dts:
                try:
                    parsed_dts.append((d_cand, datetime.strptime(d_cand, "%d.%m.%Y")))
                except ValueError:
                    bad_dt_str = d_cand
            if bad_dt_str:
                ch3 = f"Ошибка даты ({bad_dt_str} не существует)"
                ch_levels["ch3"] = "crit"
                issues.append(f"[п.1 Срок действия] Несуществующая дата '{bad_dt_str}' в КАЦ.")
                recs.append("[Сметчик] Исправить дату документа в КАЦ и шифре ТЦ по фактическому КП.")
            else:
                oldest_str, oldest_dt = min(parsed_dts, key=lambda x: x[1])
                newest_str, newest_dt = max(parsed_dts, key=lambda x: x[1])
                has_dt_conflict = len(distinct_dts) > 1
                if oldest_dt < six_months_ago:
                    extra = f"; расхождение дат: {', '.join(distinct_dts)}" if has_dt_conflict else ""
                    ch3 = f"Нет (старше 6 мес.: {oldest_str}{extra})"
                    ch_levels["ch3"] = "crit"
                    issues.append(f"[п.1 Срок действия] Документ от {oldest_str} старше 6 календарных мес.{extra}.")
                    recs.append("[Поставщик] Обновить КП актуальной датой (не старше 6 мес.).")
                    if has_dt_conflict:
                        recs.append("[Сметчик] Согласовать дату документа между гр. 9 КАЦ, шифром ТЦ и файлом КП.")
                elif has_dt_conflict:
                    ch3 = f"Замечание (расхождение дат: {', '.join(distinct_dts)})"
                    ch_levels["ch3"] = "warn"
                    issues.append(f"[п.1 Срок действия] Противоречие дат в КАЦ (шифр/гр.9/файл): {', '.join(distinct_dts)}.")
                    recs.append("[Сметчик] Согласовать дату документа между гр. 9 КАЦ, шифром ТЦ и файлом КП.")
                elif q_end_dt and newest_dt > q_end_dt:
                    ch3 = f"Да, но > {quarter_label} ({newest_str} без индексации)"
                    ch_levels["ch3"] = "warn"
                    issues.append(f"[п.1 Срок действия] Дата КП ({newest_str}) позже уровня цен сметы ({quarter_label}) без обратного индекса.")
                    recs.append(f"[Сметчик] Применить индекс фактической инфляции к {quarter_label} либо привести уровень цен.")
                else:
                    ch3 = f"Да ({dt_str})"
        else:
            ch3 = f"Замечание (дата: {kac['date_col'] or 'не указана'})"
            ch_levels["ch3"] = "warn"
            recs.append("[Сметчик] Указать дату составления документа в гр. 9 КАЦ и шифре ТЦ.")

        # ЧЛ-4: Текущая цена + проверка невычисленных формул Excel (W05)
        u_lsr = normalize_unit(rr["unit"])
        u_pd = normalize_unit(kac["unit_pd"])
        u_doc = normalize_unit(kac["unit_doc"])
        k_num = kac.get("k_conv_num")
        all_uncached = list(rr["lsr_uncached"]) + list(kac.get("uncached_formulas") or [])
        if all_uncached:
            ch4 = f"Критично (невычисленная формула: {', '.join(all_uncached[:2])})"
            ch_levels["ch4"] = "crit"
            issues.append(f"[п.1 Цена/Формулы] Невычисленные формулы Excel ({lsr_addr}): {', '.join(all_uncached)}.")
            recs.append("[Сметчик] Пересохранить исходные файлы ЛСР/КАЦ в Excel с пересчетом формул.")
        elif u_pd != u_doc and k_num is None and lsr_price > 10000:
            ch4 = f"Критично (аномальная цена {lsr_price:,.0f} руб./{kac['unit_pd']})"
            ch_levels["ch4"] = "crit"
            issues.append(f"[п.1/п.2 Цена] Аномальная цена {lsr_price:,.2f} руб./{kac['unit_pd']} при несовпадении ед. изм.")
            recs.append("[Сметчик] Сверить цену с КП PDF и ввести корректную цену за ед. ПД / коэффициент пересчета в гр. 11.")
        elif pdf_info["found"] and pdf_info["has_fx"]:
            ch4 = "Замечание (упомянута валюта в КП)"
            ch_levels["ch4"] = "warn"
            issues.append("[п.1 Уровень цен] В тексте КП упомянута иностранная валюта.")
            recs.append("[Сметчик] Проверить фиксацию цены в рублях на дату КП.")
        else:
            ch4 = "Да (текущая, руб.)"

        # ЧЛ-5: Соответствие проекту, ед. изм. (ЛСР↔КАЦ и КАЦ↔КП) и сопоставимость наименования (W04, H-1, H-2)
        lsr_kac_name_incompat = _names_seem_incompatible(rr["name"], kac["name_pd"])
        name_incompat = _names_seem_incompatible(kac["name_pd"], kac["name_doc"])
        if u_lsr and u_pd and u_lsr != u_pd:
            ch5 = f"Нет (ЛСР '{rr['unit']}' != КАЦ '{kac['unit_pd']}')"
            ch_levels["ch5"] = "crit"
            issues.append(f"[п.2 Ед. изм. ЛСР↔КАЦ] Ед. изм. в ЛСР ('{rr['unit']}') не совпадает с гр. 5 КАЦ ('{kac['unit_pd']}').")
            recs.append("[Сметчик] Привести единицу измерения и объем позиции в ЛСР в соответствие с гр. 5 и гр. 20 КАЦ.")
        elif lsr_kac_name_incompat:
            ch5 = f"Нет (ЛСР '{rr['name'][:25]}' != КАЦ '{kac['name_pd'][:25]}')"
            ch_levels["ch5"] = "crit"
            issues.append(f"[п.2 Ресурс ЛСР↔КАЦ] Наименование в ЛСР ('{rr['name'][:45]}') не соответствует позиции КАЦ ('{kac['name_pd'][:45]}').")
            recs.append("[Сметчик] Исправить привязку шифра ТЦ в ЛСР: шифр указывает на иной ресурс в КАЦ.")
        elif u_pd != u_doc and k_num is None:
            if kac["k_conv"] not in (None, "", 0, 0.0):
                ch5 = f"Нет (некорректный коэф. гр. 11 '{kac['k_conv']}')"
                issues.append(f"[п.2 Ед. изм.] Некорректный коэффициент пересчета '{kac['k_conv']}' в гр. 11 КАЦ.")
            else:
                ch5 = f"Нет (ПД '{kac['unit_pd']}' != док '{kac['unit_doc']}', нет коэф.)"
                issues.append(f"[п.2 Ед. изм.] Несовпадение ед. изм. ПД ('{kac['unit_pd']}') и КП ('{kac['unit_doc']}') без коэффициента.")
            ch_levels["ch5"] = "crit"
            recs.append("[Сметчик] Заполнить положительный числовой коэффициент пересчета в гр. 11 КАЦ и пересчитать сметную цену.")
        elif name_incompat:
            ch5 = f"Замечание (наименование в КП '{kac['name_doc'][:35]}' не совпадает с ПД)"
            ch_levels["ch5"] = "warn"
            issues.append(f"[п.2 Сопоставимость] Наименование в ПД ('{kac['name_pd'][:45]}') не пересекается с КП ('{kac['name_doc'][:45]}').")
            recs.append("[Проектировщик] Подтвердить техническую сопоставимость ресурса ПД и обосновывающего документа в гр. 3–4 КАЦ.")
        elif u_pd != u_doc:
            ch5 = f"Да (пересчет '{kac['unit_doc']}'->'{kac['unit_pd']}', к={k_num:g})"
        else:
            ch5 = "Да"

        # ЧЛ-6: Реквизиты поставщика (раздельные должность и ФИО, W10)
        missing = []
        if not kac["supplier"]: missing.append("наименование")
        if not kac["inn"]: missing.append("ИНН")
        if not kac["kpp"] and len(kac["inn"]) == 10: missing.append("КПП")
        if not kac["site"]: missing.append("сайт в КАЦ")
        if pdf_info["found"] and pdf_info["has_text"] and not pdf_info["has_fio"]:
            missing.append("ФИО в PDF (есть только должность)" if pdf_info.get("has_position") else "ФИО в PDF")
        elif pdf_info["found"] and pdf_info["is_scan_only"]:
            missing.append("ФИО (скан)")
        if not missing:
            ch6 = "Да (ИНН, КПП, наим., сайт, контакты)"
        else:
            ch6 = "Неполные: нет " + ", ".join(missing)
            ch_levels["ch6"] = "warn"
            issues.append(f"[п.1 Реквизиты] Не заполнены/не считаны: {', '.join(missing)}.")
            if any(k in missing for k in ("наименование", "ИНН", "КПП", "сайт в КАЦ")):
                recs.append("[Сметчик] Дополнить в КАЦ недостающие реквизиты поставщика (наим./ИНН/КПП/сайт).")
            if any(m.startswith("ФИО в PDF") for m in missing):
                recs.append("[Поставщик] Указать ФИО и должность подписанта в КП.")
            elif "ФИО (скан)" in missing:
                recs.append("[Сметчик] Проверить ФИО и должность подписанта на скане КП визуально.")

        # ЧЛ-7: Регион поставщика (границы слов + чужой субъект W12, явный уровень warn W13)
        city = kac["city"]
        is_local = _matches_local_region(city, local_tokens)
        if is_local:
            ch7 = f"Да ({city})"
        elif city:
            ch7 = f"Замечание ({city} != {region_label})"
            ch_levels["ch7"] = "warn"
            issues.append(f"[п.3 Регион] Склад поставщика вне региона строительства ({city}).")
            recs.append(f"[Сметчик] Проверить обоснование выбора поставщика вне региона строительства ({city}).")
        else:
            ch7 = "Нет (город не указан)"
            ch_levels["ch7"] = "crit"
            issues.append("[п.3 Регион] Не указан город склада поставщика.")
            recs.append("[Сметчик] Указать населенный пункт склада в гр. 26 КАЦ.")

        # ЧЛ-8: Допзатраты (учитывать deliv_rub > 0 для ВСЕХ поставщиков, W08, и УСН M-1)
        is_usn_confirmed = bool(
            kac["p_vat"] and kac["p_novat_doc"]
            and abs(kac["p_vat"] - kac["p_novat_doc"]) <= max(0.05, kac["p_novat_doc"] * 0.001)
            and ((pdf_info["found"] and pdf_info.get("has_no_vat")) or kac.get("has_no_vat_mark"))
        )
        vat_ch8_lbl = "без НДС/УСН" if is_usn_confirmed else f"НДС {vat_pct_label}%"
        if kac["deliv_rub"] > 0:
            ch8 = f"Да ({vat_ch8_lbl}, ЗСР {kac['zsr_pct']:g}%; доставка {kac['deliv_rub']:,.2f} руб. учтена в КАЦ)"
        elif not is_local:
            if pdf_info["found"] and pdf_info["has_delivery_incl"]:
                ch8 = f"Да ({vat_ch8_lbl}, ЗСР {kac['zsr_pct']:g}%; доставка включена по КП)"
            else:
                ch8 = f"Нет ({vat_ch8_lbl}, ЗСР {kac['zsr_pct']:g}%, но доставка = 0 для {city or 'не указан'})"
                ch_levels["ch8"] = "crit"
                issues.append(f"[п.3 Допзатраты] Для иногороднего поставщика ({city or 'не указан'}) доставка в КАЦ = 0 руб.")
                recs.append("[Сметчик] Учесть доставку в гр. 13-14 КАЦ либо подтвердить включение в цену КП.")
        else:
            if pdf_info["found"] and pdf_info["has_delivery_incl"]:
                ch8 = f"Да ({vat_ch8_lbl}, ЗСР {kac['zsr_pct']:g}%; доставка включена по КП)"
            else:
                ch8 = f"Частично ({vat_ch8_lbl}, ЗСР {kac['zsr_pct']:g}%; доставка/шефмонтаж = 0)"
                ch_levels["ch8"] = "warn"
                issues.append("[п.3 Допзатраты] Доставка и шефмонтаж в КАЦ = 0 руб. (подтвердить включение).")
                recs.append("[Сметчик] Подтвердить включение доставки/шефмонтажа в цену КП либо учесть в гр. 13-14 КАЦ.")

        # 421/пр-9: Кол-во валидных альтернатив >= 3 разных ИНН (проверка цены > 0 и документа у КАЖДОЙ, W09!)
        grp = kac_groups.get(kac["group_key"], [])
        n_off = len(grp)
        valid_alts = [
            x for x in grp
            if x.get("inn")
            and bool(x.get("doc_file"))
            and ((x.get("smet_price") or 0) > 0 or (x.get("p_novat_doc") or 0) > 0 or (x.get("p_vat") or 0) > 0)
        ]
        n_valid = len(valid_alts)
        n_valid_uniq = len({x["inn"] for x in valid_alts})
        n_all_uniq = len({x["inn"] for x in grp if x.get("inn")})
        if n_valid >= 3 and n_valid_uniq >= 3:
            ch9 = f"Да ({n_valid} валидных КП от {n_valid_uniq} разных ИНН)"
        elif n_off >= 3 and n_all_uniq >= 3 and n_valid_uniq < 3:
            ch9 = f"Нет (из {n_off} строк КАЦ валидны только {n_valid}: у {n_off - n_valid} нет цены или документа)"
            ch_levels["ch9"] = "crit"
            issues.append(f"[п.2 Кол-во КП] В группе {kac_ref} из {n_off} строк заполнены (цена + документ) только {n_valid}.")
            recs.append("[Сметчик] Заполнить цены и обосновывающие документы для всех 3 альтернатив в КАЦ.")
        elif n_off >= 3 and n_all_uniq < 3:
            ch9 = f"Нет (дубль ИНН: {n_off} КП, но только {n_all_uniq} уникальных ИНН)"
            ch_levels["ch9"] = "crit"
            issues.append(f"[п.2 Кол-во КП] В группе {kac_ref} дублируется ИНН ({n_all_uniq} из {n_off}).")
            recs.append("[Сметчик] Заменить дублирующиеся предложения на КП от независимых поставщиков (разные ИНН).")
        elif kac["status_code"] == 1:
            ch9 = f"Замечание ({n_valid} из {n_off} КП от производителя - нужно письмо об уникальности)"
            ch_levels["ch9"] = "warn"
            issues.append(f"[п.2 Кол-во КП] {n_off} КП от производителя вместо 3 (требуется письмо об отсутствии аналогов).")
            recs.append("[Проектировщик] Приложить письмо об уникальности/отсутствии аналогов либо дополнить КАЦ до 3 КП.")
        else:
            ch9 = f"Нет ({n_valid} валидных КП от поставщика < 3)"
            ch_levels["ch9"] = "crit"
            issues.append(f"[п.2 Кол-во КП] Представлено {n_valid} валидных КП от поставщика вместо 3 по п. 14 421/пр.")
            recs.append("[Сметчик] Дополнить КАЦ до 3 предложений от разных поставщиков.")

        # 421/пр-10: Мин. цена (вкл. альтернативы с пустой гр.20), мост гр.8->11->12, ЗСР гр.15->16, НДС/УСН, ЛСР↔КАЦ
        def _alt_comparable_price(x):
            if x["smet_price"] is not None and x["smet_price"] > 0:
                return x["smet_price"]
            extras = x["deliv_rub"] + x["zsr_rub"] + x["extra_rub"]
            if x["p_unit"] is not None and x["p_unit"] > 0:
                return round(x["p_unit"] + extras, 2)
            x_upd = normalize_unit(x["unit_pd"])
            x_udoc = normalize_unit(x["unit_doc"])
            same_u = (not x_udoc) or (x_upd == x_udoc)
            if x["p_novat_doc"] is not None and x["p_novat_doc"] > 0 and same_u:
                return round(x["p_novat_doc"] + extras, 2)
            if x["p_vat"] is not None and x["p_vat"] > 0 and same_u:
                return round(x["p_vat"] / vat_mult + extras, 2)
            return None

        alt_pool = valid_alts if valid_alts else grp
        valid_p = [ep for ep in (_alt_comparable_price(x) for x in alt_pool) if ep is not None and ep > 0]
        min_p = min(valid_p) if valid_p else kac["smet_price"]
        abad = []
        if all_uncached:
            abad.append(f"невычисленные формулы ({', '.join(all_uncached[:2])})")
        if kac["p_vat"] is None or kac["p_vat"] <= 0:
            abad.append("пустая цена с НДС в гр. 7 КАЦ")
        if kac["p_novat_doc"] is None or kac["p_novat_doc"] <= 0:
            abad.append("пустая цена без НДС в гр. 8 КАЦ")
        if kac["p_unit"] is None or kac["p_unit"] <= 0:
            abad.append("пустая цена за ед. ПД в гр. 12 КАЦ")
        if kac["smet_price"] is None or kac["smet_price"] <= 0:
            abad.append("пустая сметная цена в гр. 20 КАЦ")
        if kac["smet_price"] is not None and min_p is not None and kac["smet_price"] > min_p + 0.01:
            abad.append(f"выбрана не мин. цена ({kac['smet_price']:.2f} > {min_p:.2f})")
        if kac["p_vat"] and kac["p_novat_doc"]:
            if abs(kac["p_vat"] - kac["p_novat_doc"]) <= max(0.05, kac["p_novat_doc"] * 0.001):
                if not is_usn_confirmed:
                    abad.append(f"ошибка очистки от НДС {vat_pct_label}% (гр. 7 == гр. 8 без отметки без НДС/УСН)")
            elif abs(kac["p_vat"] / vat_mult - kac["p_novat_doc"]) > max(0.05, kac["p_novat_doc"] * 0.001):
                abad.append(f"ошибка очистки от НДС {vat_pct_label}%")
        # Bridge col 8 (p_novat_doc) -> col 11 (k_conv) -> col 12 (p_unit) (H-1)
        if u_pd != u_doc and k_num is None and kac["k_conv"] not in (None, "", 0, 0.0):
            abad.append(f"нечисловой коэф. гр. 11 ('{kac['k_conv']}')")
        if kac["p_novat_doc"] and kac["p_unit"]:
            if k_num is not None and abs(k_num - 1.0) > 1e-6:
                cand_mul = kac["p_novat_doc"] * k_num
                cand_div = kac["p_novat_doc"] / k_num
                tol_u = max(0.05, kac["p_unit"] * 0.005)
                if min(abs(kac["p_unit"] - cand_mul), abs(kac["p_unit"] - cand_div)) > tol_u:
                    abad.append(
                        f"не применен коэф. гр. 11 ({k_num:g}): гр. 8 ({kac['p_novat_doc']:.2f}) -> гр. 12 ({kac['p_unit']:.2f})"
                    )
            elif u_pd == u_doc:
                if abs(kac["p_novat_doc"] - kac["p_unit"]) > max(0.05, kac["p_novat_doc"] * 0.002):
                    abad.append(f"расхождение цены без НДС в гр. 8 ({kac['p_novat_doc']:.2f}) и гр. 12 ({kac['p_unit']:.2f}) КАЦ")
        # ZSR col 15 (%) -> col 16 (RUB) check (H-1)
        if kac["zsr_pct"] > 0 and kac["p_unit"] is not None and kac["p_unit"] > 0:
            z_rates = [kac["zsr_pct"] / 100.0]
            if kac["zsr_pct"] < 0.25:
                z_rates.append(kac["zsr_pct"])
            z_bases = [kac["p_unit"] + kac["deliv_rub"], kac["p_unit"]]
            z_cands = [b * rt for b in z_bases for rt in z_rates]
            if min(abs(kac["zsr_rub"] - zc) for zc in z_cands) > max(0.10, kac["p_unit"] * 0.005):
                abad.append(f"ошибка расчета ЗСР в гр. 15–16 КАЦ ({kac['zsr_pct']:g}% != {kac['zsr_rub']:.2f} руб.)")
        if kac["p_unit"] is not None and kac["smet_price"] is not None:
            if abs((kac["p_unit"] + kac["deliv_rub"] + kac["zsr_rub"] + kac["extra_rub"]) - kac["smet_price"]) > 0.05:
                abad.append("расхождение сметной цены в КАЦ")
        if kac["smet_price"] is not None and not rr["lsr_uncached"]:
            if abs(lsr_price - kac["smet_price"]) > max(0.05, kac["smet_price"] * 0.001):
                abad.append(f"цена ЛСР ({lsr_price:.2f}) != КАЦ ({kac['smet_price']:.2f})")
        if rr["lsr_arith_err"]:
            abad.append(
                f"арифметика ЛСР ({lsr_addr}): кол-во×цена={rr['total_no_vat']:.2f} != итог ЛСР {rr['source_total_no_vat']:.2f} "
                f"(разница {rr['lsr_arith_diff']:+.2f} руб.)"
            )
        if not abad:
            if is_usn_confirmed:
                ch10 = "Да, без НДС/УСН (мин. цена, арифметика ЛСР/КАЦ верна)"
            else:
                ch10 = f"Да (мин. цена, НДС {vat_pct_label}% очищен, арифметика ЛСР/КАЦ верна)"
        else:
            ch10 = "Нет (" + "; ".join(abad) + ")"
            ch_levels["ch10"] = "crit"
            issues.append(f"[п.3 Арифметика] {'; '.join(abad)}.")
            recs.append("[Сметчик] Исправить расчет в КАЦ/ЛСР, устранить пустые графы и расхождения цен.")

        # 421/пр-11: Структура шифра ТЦ, конфликты дублей в КАЦ и сверка с ЛСР (W11, W24)
        code_valid = _is_valid_tc_code(kac["code"]) and _is_valid_tc_code(lsr_code)
        if rr.get("kac_conflict"):
            ch11 = f"Нет (конфликт шифра в КАЦ: {', '.join(rr['kac_conflict'][:2])})"
            ch_levels["ch11"] = "crit"
            issues.append(f"[п.3 Кодирование] Конфликт дублирующегося шифра '{lsr_code}' в КАЦ ({', '.join(rr['kac_conflict'])}).")
            recs.append("[Сметчик] Устранить дублирующиеся противоречивые строки с одинаковым шифром ТЦ в файлах КАЦ.")
        elif not code_valid:
            ch11 = f"Нет (некорректная структура шифра '{lsr_code}' по 421/пр)"
            ch_levels["ch11"] = "crit"
            issues.append(f"[п.3 Кодирование] Шифр '{lsr_code}' не соответствует структуре ТЦ_XX.X.XX.XX_RR_ИНН_ДД.ММ.ГГГГ_ST_№.")
            recs.append("[Сметчик] Присвоить полный шифр ТЦ по Приказу № 421/пр в ЛСР и КАЦ.")
        elif kac["code"] == lsr_code:
            ch11 = "Да (шифр ТЦ по 421/пр, совпадает с ЛСР)"
        else:
            kac_dt = kac["code"].split("_")[4] if len(kac["code"].split("_")) > 4 else ""
            lsr_dt = lsr_code.split("_")[4] if len(lsr_code.split("_")) > 4 else ""
            if kac_dt and lsr_dt and lsr_dt != kac_dt and lsr_dt[:6] == kac_dt[:6]:
                ch11 = f"Замечание (в ЛСР опечатка даты {lsr_dt} вместо {kac_dt})"
                issues.append(f"[п.3 Кодирование] В шифре ЛСР опечатка даты {lsr_dt} вместо {kac_dt}.")
            else:
                ch11 = f"Замечание (шифр в ЛСР не совпадает с КАЦ: {kac['code']})"
                issues.append(f"[п.3 Кодирование] Шифр ТЦ в ЛСР отличается от КАЦ ({kac['code']}).")
            ch_levels["ch11"] = "warn"
            recs.append("[Сметчик] Синхронизировать шифр ТЦ в ЛСР с актуальным шифром в КАЦ.")

        has_crit = any(lvl == "crit" for lvl in ch_levels.values())
        has_warn = any(lvl == "warn" for lvl in ch_levels.values())
        status = "❌ Критическая ошибка" if has_crit else ("⚠️ Требует уточнения" if has_warn else "✅ Принято")
        recs_u = list(dict.fromkeys(recs))
        return {
            "kac_ref": kac_ref, "doc_file": doc_file,
            "ch1": ch1, "ch2": ch2, "ch3": ch3, "ch4": ch4, "ch5": ch5, "ch6": ch6,
            "ch7": ch7, "ch8": ch8, "ch9": ch9, "ch10": ch10, "ch11": ch11,
            "ch_levels": ch_levels,
            "status": status,
            "issues": " ".join(issues) if issues else "Несоответствий не выявлено",
            "recs": " ".join(recs_u) if recs_u else "Исправления не требуются",
            "pdf_info": pdf_info,
        }

    used_docs = {}
    doc_statuses = defaultdict(set)
    for rr in raw_rows:
        au_row = eval_row_audit(rr)
        rr["au"] = au_row
        kac = rr["kac"]
        if kac and "kac_file" in kac and kac["doc_file"]:
            df = kac["doc_file"]
            pinfo = au_row["pdf_info"] or get_pdf_info(
                kac["pdf_file"], df, supplier=kac["supplier"], inn=kac["inn"],
                doc_date=kac["date_col"], code=kac["code"],
            )
            matched_pdf = pinfo.get("matched_pdf") or kac["pdf_file"] or "Не найден"
            dk = (matched_pdf, df)
            # Track document status by (matched_pdf, doc_file) pair so same-named docs don't bleed across PDFs
            doc_statuses[dk].add(au_row["status"])
            if dk not in used_docs:
                used_docs[dk] = {"supplier": rr["supplier"], "city": kac["city"],
                                 "count": 0, "sum_no_vat": 0.0, "info": pinfo}
            used_docs[dk]["count"] += 1
            used_docs[dk]["sum_no_vat"] += rr["total_no_vat"]

    # 3.5. Aggregate & sort descending by total_no_vat (preserving ALL row audits in order-invariant merge!)
    agg = {}
    for r in raw_rows:
        key = (norm_key(r["name"]), normalize_unit(r["unit"]), _norm_sup_key(r["supplier"]), round(r["unit_price_no_vat"], 2))
        if key not in agg:
            agg[key] = {
                "name": r["name"], "supplier": r["supplier"], "status_label": r["status_label"],
                "sections": set(), "codes": set(), "unit": r["unit"],
                "qty": 0.0, "unit_price_no_vat": r["unit_price_no_vat"], "total_no_vat": 0.0,
                "kac": r["kac"], "row_audits": [], "row_sums": [],
            }
        a = agg[key]
        a["sections"].add(r["sec_pd"])
        a["codes"].add(r["code"])
        a["qty"] += r["qty"]
        a["total_no_vat"] += r["total_no_vat"]
        a["row_audits"].append(r["au"])
        a["row_sums"].append(r["total_no_vat"])
        if (not a["kac"] or "kac_file" not in a["kac"]) and r["kac"] and "kac_file" in r["kac"]:
            a["kac"] = r["kac"]

    agg_list = sorted(agg.values(), key=lambda x: (-round(x["total_no_vat"], 2), norm_key(x["name"]), x["supplier"]))
    ch_stats = {f"ch{i}": Counter() for i in range(1, 12)}
    overall_stats = Counter()
    _LVL_TO_BUCKET = {"ok": "Да", "warn": "Замечание/Проверка", "crit": "Критично/Нет"}

    for _item in agg_list:
        _item["item_id"] = compute_item_id(
            _item["name"], _item["unit"], _item["supplier"], _item["unit_price_no_vat"]
        )
        au = merge_row_audits(_item["row_audits"], _item["row_sums"])
        _item["au"] = au
        overall_stats[au["status"]] += 1
        for i in range(1, 12):
            k = f"ch{i}"
            ch_stats[k][_LVL_TO_BUCKET[au["ch_levels"][k]]] += 1

    pareto_info = compute_pareto_scope(agg_list, args.pareto_budget_pct, args.pareto_min_sum)
    pareto_pct_lbl = int(round(args.pareto_budget_pct * 100))

    if args.export_market_queue:
        q_path = export_market_queue(agg_list, pareto_info, vat_rate, args.export_market_queue, audit_date=args.audit_date)
        print(f"Exported market-search queue ({len(agg_list)} items, Pareto={pareto_info['pareto_count']}): {q_path}")

    # 4. Post-registry market coverage reconciliation & blocking gate (runs AFTER agg_list is built!)
    market_recon = reconcile_market_coverage(
        agg_list=agg_list,
        mj=mj_raw,
        market_scope=market_scope,
        pareto_info=pareto_info,
        minor_note=minor_note,
        strict_coverage=args.strict_coverage,
        strict_market=args.strict_market,
        audit_date=args.audit_date,
    )
    m_sum = market_recon["summary"]
    m_errs = list(market_recon["errors"])
    m_warns = list(market_recon["warnings"])
    m_missing = market_recon["missing_in_scope"]

    # Unresolved non-standard LSR rows block strict completeness confirmation (W17)
    if unparsed_lsr_candidates:
        for cand in unparsed_lsr_candidates:
            msg = (
                f"{cand['lsr_file']}!{cand['sheet']}:R{cand['row']} "
                f"({cand['code']} | {cand['name'][:45]} | {cand['total_no_vat']:,.2f} руб.): {cand['reason']}"
            )
            if args.strict_coverage:
                m_errs.append({"code": "unresolved_lsr_candidate", "location": f"{cand['lsr_file']}:R{cand['row']}", "message": msg})
            else:
                m_warns.append({"code": "unresolved_lsr_candidate", "location": f"{cand['lsr_file']}:R{cand['row']}", "message": msg})
        if args.strict_coverage:
            m_sum["release_allowed"] = False

    if m_errs or m_warns:
        src_lbl = args.market_json or f"market-scope={market_scope}"
        print(
            f"[market-validator] {src_lbl} (scope={market_scope}): "
            f"охват {m_sum['documented_in_scope']}/{m_sum['scope_items']} ({m_sum['coverage_pct']:.2f}%) | "
            f"ошибок: {len(m_errs)}, предупреждений: {len(m_warns)}",
            file=sys.stderr,
        )
        for err in m_errs[:20]:
            print(f"  [ERROR] {err['location']}: {err['message']}", file=sys.stderr)
        if len(m_errs) > 20:
            print(f"  ... и еще {len(m_errs) - 20} ошибок", file=sys.stderr)
        for wrn in m_warns[:15]:
            print(f"  [WARN]  {wrn['location']}: {wrn['message']}", file=sys.stderr)
        if len(m_warns) > 15:
            print(f"  ... и еще {len(m_warns) - 15} предупреждений", file=sys.stderr)

    should_block = (
        (args.strict_coverage and not m_sum["release_allowed"])
        or (args.strict_market and bool(m_errs))
    )
    if should_block:
        sc = m_sum["status_counts"]
        print(
            f"[market-validator] ВЫПУСК ИТОГОВОГО ОТЧЕТА ЗАБЛОКИРОВАН (scope={market_scope}):\n"
            f"  Всего уникальных позиций: {m_sum['total_items']} | В охвате ({market_scope}): {m_sum['scope_items']}\n"
            f"  🟢 Проверено (>=3 поставщиков): {sc.get('verified', 0)} | "
            f"🟡 Частично (1-2): {sc.get('partial', 0)} | "
            f"🟠 По запросу: {sc.get('on_request', 0)} | "
            f"🔴 Не найдено: {sc.get('not_found', 0)} | "
            f"⚪ Поиск не выполнен: {sc.get('not_searched', 0)}\n"
            f"  Охват поиска: {m_sum['documented_in_scope']}/{m_sum['scope_items']} ({m_sum['coverage_pct']:.2f}%) | "
            f"Осталось обработать: {m_sum['remaining_in_scope']}",
            file=sys.stderr,
        )
        if os.path.exists(args.out):
            print(
                f"  [ВНИМАНИЕ] Существующий файл '{args.out}' НЕ обновлен и относится к предыдущему запуску!",
                file=sys.stderr,
            )
        if m_missing:
            print("  Позиции, требующие допроверки:", file=sys.stderr)
            for mi in m_missing[:25]:
                print(
                    f"    - поз. {mi['pos']} [id={mi['item_id']}] {mi['total_no_vat']:,.2f} руб. | "
                    f"{mi['name'][:65]} -> {mi['reason']}",
                    file=sys.stderr,
                )
            if len(m_missing) > 25:
                print(f"    ... и еще {len(m_missing) - 25} позиций", file=sys.stderr)
        sys.exit(2)

    # 5. Build 5-sheet Executive 11pt Excel Workbook
    wb = openpyxl.Workbook()
    FN = "Calibri"
    f_title = Font(name=FN, size=14, bold=True, color="1B365D")
    f_sub = Font(name=FN, size=11, italic=True, color="4A5568")
    f_super = Font(name=FN, size=11, bold=True, color="FFFFFF")
    f_hdr = Font(name=FN, size=11, bold=True, color="FFFFFF")
    f_tot = Font(name=FN, size=11, bold=True, color="1B365D")
    f_data = Font(name=FN, size=11, color="1A202C")
    f_bold = Font(name=FN, size=11, bold=True, color="1A202C")
    f_green, f_green_r = Font(name=FN, size=11, bold=True, color="1E5631"), Font(name=FN, size=11, color="1E5631")
    f_yellow, f_yellow_r = Font(name=FN, size=11, bold=True, color="7F6000"), Font(name=FN, size=11, color="7F6000")
    f_red, f_red_r = Font(name=FN, size=11, bold=True, color="922B21"), Font(name=FN, size=11, color="922B21")

    fl_none = PatternFill(fill_type=None)
    fl_zebra = PatternFill("solid", fgColor="F8FAFC")
    fl_tot = PatternFill("solid", fgColor="EBF2FA")
    fl_navy, fl_navy2 = PatternFill("solid", fgColor="1B365D"), PatternFill("solid", fgColor="2B4C7E")
    fl_plum, fl_plum2 = PatternFill("solid", fgColor="4A3F78"), PatternFill("solid", fgColor="605494")
    fl_steel, fl_steel2 = PatternFill("solid", fgColor="2C5282"), PatternFill("solid", fgColor="3B6BA5")
    fl_forest, fl_forest2 = PatternFill("solid", fgColor="1E5631"), PatternFill("solid", fgColor="2E7245")
    fl_green = PatternFill("solid", fgColor="E2EFDA")
    fl_yellow = PatternFill("solid", fgColor="FFF2CC")
    fl_red = PatternFill("solid", fgColor="FADBD8")

    thin = Side(border_style="thin", color="D9E2EC")
    med = Side(border_style="medium", color="1B365D")
    dbl = Side(border_style="double", color="1B365D")
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_hdr = Border(left=thin, right=thin, top=med, bottom=med)
    b_tot = Border(left=thin, right=thin, top=med, bottom=dbl)

    def ch_style(val, bold=False):
        s = str(val or "")
        if s.startswith("✅") or s == "Да" or s.startswith(("Да (", "Да,")):
            return fl_green, (f_green if bold else f_green_r)
        if s.startswith("❌") or s.startswith(("Нет", "Критично", "Ошибка")):
            return fl_red, (f_red if bold else f_red_r)
        return fl_yellow, (f_yellow if bold else f_yellow_r)

    def level_style(lvl, bold=False):
        if lvl == "ok":
            return fl_green, (f_green if bold else f_green_r)
        if lvl == "crit":
            return fl_red, (f_red if bold else f_red_r)
        return fl_yellow, (f_yellow if bold else f_yellow_r)

    def write_data_cell(ws, r, ci, val, is_formula=False):
        """Write value to Excel cell; force string data_type on non-formula text starting with '=' (L-1)."""
        c = ws.cell(r, ci, val)
        if not is_formula and isinstance(val, str) and val.startswith("="):
            c.data_type = "s"
        return c

    def set_row_h(ws, r, widths, min_h=25, max_h=170):
        ml = 1
        for ci, w in widths.items():
            cell = ws.cell(r, ci)
            v = cell.value
            if v is None or cell.data_type == "f":
                continue
            s = str(v)
            eff = max(int((w - 2.5) * 0.84), 6)
            lines = sum(max(1, math.ceil(len(par) / eff)) for par in s.split("\n"))
            if lines > ml:
                ml = lines
        ws.row_dimensions[r].height = round(max(min_h, min(max_h, ml * 16.5 + 8)), 1)

    def setup_print(ws, title_rows, zoom=95):
        ws.views.sheetView[0].showGridLines = True
        ws.views.sheetView[0].zoomScale = zoom
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = title_rows

    def mkt_status_style(status_code):
        if status_code == "verified":
            return fl_green, f_green
        if status_code in ("partial", "on_request"):
            return fl_yellow, f_yellow
        if status_code in ("not_found", "not_searched"):
            return fl_red, f_red
        return fl_none, f_data

    # === SHEET 1: Сводная по КП ===
    ws1 = wb.active
    ws1.title = "Сводная по КП"
    ws1.sheet_properties.tabColor = "1B365D"
    last1 = 5 + len(agg_list)

    ws1.merge_cells("A1:O1")
    ws1["A1"] = args.title
    ws1["A1"].font = f_title
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 32

    scope_desc = {
        "pareto": f"Парето ({pareto_pct_lbl}% бюджета или >={min_sum_k} тыс. руб.)",
        "all": "Полный (100% позиций, включая мелкие)",
        "none": "Без рыночной проверки (только 421/пр + PDF)",
    }[market_scope]

    ws1.merge_cells("A2:O2")
    ws1["A2"] = (
        f"Источник: {len(lsr_files)} уник. ЛСР, {len(kac_files_seen)} КАЦ. НДС: {vat_pct_label}%. "
        f"Дата аудита: {audit_dt.strftime('%d.%m.%Y')}. Режим рынка: {scope_desc}. "
        f"Заливка ячеек цены за ед. (H, I, L): зеленая <=20%, желтая 20-40%, красная >40%."
    )
    ws1["A2"].font = f_sub
    ws1["A2"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws1.row_dimensions[2].height = 32

    # Row 3: Dynamic SUBTOTAL Totals Banner ABOVE filter!
    mkt_cnt = {"green": 0, "yellow": 0, "red": 0}
    ws1["A3"] = "ИТОГО"
    ws1.merge_cells("B3:I3")
    ws1["B3"] = f"Позиций: {len(agg_list)} | ✅ {overall_stats['✅ Принято']} | ⚠️ {overall_stats['⚠️ Требует уточнения']} | ❌ {overall_stats['❌ Критическая ошибка']}"
    ws1["J3"] = f"=SUBTOTAL(9,J6:J{last1})" if agg_list else 0
    ws1["K3"] = f"=SUBTOTAL(9,K6:K{last1})" if agg_list else 0
    ws1.row_dimensions[3].height = 42

    # Row 4: Grouped Super-Headers
    for rng, title, fl in [
        ("A4:K4", "1. ОСНОВНЫЕ ДАННЫЕ ПО СМЕТАМ И КАЦ (СОРТИРОВКА ПО УБЫВАНИЮ СУММЫ)", fl_navy),
        ("L4:O4", "2. РЫНОЧНАЯ ПРОВЕРКА (ОТКРЫТЫЕ ИСТОЧНИКИ)", fl_plum),
        ("P4:AB4", "3. ЧЕК-ЛИСТ И ПРОВЕРКА ПО МЕТОДИКЕ № 421/ПР (можно свернуть)", fl_steel),
        ("AC4:AF4", "4. ИТОГ АУДИТА И РЕКОМЕНДАЦИИ", fl_forest),
    ]:
        ws1.merge_cells(rng)
        c1s, c2s = rng.split(":")
        ws1[c1s] = title
        ws1[c1s].font = f_super
        ws1[c1s].alignment = Alignment(horizontal="center", vertical="center")
        for ci in range(openpyxl.utils.column_index_from_string(c1s[:-1]),
                        openpyxl.utils.column_index_from_string(c2s[:-1]) + 1):
            ws1.cell(4, ci).fill = fl
            ws1.cell(4, ci).border = b_hdr
    ws1.row_dimensions[4].height = 28

    # Row 5: Column headers
    headers1 = [
        "№ п/п", "Наименование материала / оборудования", "Производитель / поставщик", "Статус",
        "Раздел ПД", "Ед. изм.", "Общее кол-во",
        "Цена за ед. без НДС, руб.", f"Цена за ед. с НДС {vat_pct_label}%, руб.",
        "Общая стоимость без НДС, руб.", f"Общая стоимость с НДС {vat_pct_label}%, руб.",
        "Среднерыночная цена с НДС, руб.", "Отклонение от рынка, %",
        "Примечания (поставщики, прямые ссылки, цены / результаты поиска)", "Статус поиска рынка",
        "Поз. в КАЦ", "Обосновывающий документ",
        "ЧЛ-1: Вид документа", "ЧЛ-2: Подпись и печать", "ЧЛ-3: Дата <= 6 мес.",
        "ЧЛ-4: Цена текущая", "ЧЛ-5: Соответствие проекту",
        "ЧЛ-6: Реквизиты (ИНН, КПП, сайт, ФИО)", "ЧЛ-7: Регион = стройка",
        "ЧЛ-8: Допзатраты (дост., ЗСР, НДС)",
        "421/пр-9: Кол-во КП (>=3 ИНН)", "421/пр-10: Мин. цена и НДС", "421/пр-11: Кодирование ТЦ",
        "Статус аудита", "Выявленные несоответствия", "Рекомендация по исправлению", "Код ТЦ (ЛСР)"
    ]
    for ci, h in enumerate(headers1, 1):
        c = ws1.cell(5, ci, h)
        c.font = f_hdr
        c.border = b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.fill = fl_navy2 if ci <= 11 else (fl_plum2 if ci <= 15 else (fl_steel2 if ci <= 28 else fl_forest2))
    ws1.row_dimensions[5].height = 50

    widths1 = {
        1: 7.5, 2: 53, 3: 30, 4: 16, 5: 21, 6: 10.5, 7: 15,
        8: 19.5, 9: 19.5, 10: 24, 11: 24,
        12: 20.5, 13: 16, 14: 55, 15: 24,
        16: 25, 17: 37,
        18: 25, 19: 30, 20: 25, 21: 25, 22: 25, 23: 30, 24: 25, 25: 32,
        26: 30, 27: 27.5, 28: 27.5,
        29: 25, 30: 53, 31: 53, 32: 37
    }
    for ci, w in widths1.items():
        ws1.column_dimensions[get_column_letter(ci)].width = w
    ws1.column_dimensions.group("R", "AB", outline_level=1, hidden=False)
    ws1.sheet_properties.outlinePr.summaryRight = True

    # Data rows 6..last1
    total_budget = sum(x["total_no_vat"] for x in agg_list) or 1.0
    verified_sum = 0.0

    for idx, item in enumerate(agg_list, 1):
        r = 5 + idx
        au = item["au"]
        est_vat = round(item["unit_price_no_vat"] * vat_mult, 2)
        m_res = market_recon["per_item"][idx]
        m_status = m_res["status"]
        m_status_lbl = m_res["status_label"]
        m_note = m_res["note"]
        avg_p = m_res["avg_price_vat"]

        if m_status == "verified" and avg_p is not None and avg_p > 0:
            dev = abs((est_vat - avg_p) / avg_p)
            if dev <= 0.20:
                pf, pfont = fl_green, f_green; mkt_cnt["green"] += 1
            elif dev <= 0.40:
                pf, pfont = fl_yellow, f_yellow; mkt_cnt["yellow"] += 1
            else:
                pf, pfont = fl_red, f_red; mkt_cnt["red"] += 1
            verified_sum += item["total_no_vat"]
            m_dev_formula = f"=(I{r}-L{r})/L{r}"
        else:
            avg_p, m_dev_formula = None, None
            pf, pfont = fl_none, f_data

        vals = [
            idx, item["name"], item["supplier"], item["status_label"],
            "; ".join(sorted(item["sections"])), item["unit"], round(item["qty"], 4),
            round(item["unit_price_no_vat"], 2), f"=ROUND(H{r}*{vat_mult}, 2)",
            f"=ROUND(G{r}*H{r}, 2)", f"=ROUND(J{r}*{vat_mult}, 2)",
            round(avg_p, 2) if avg_p is not None else None, m_dev_formula, m_note, m_status_lbl,
            au["kac_ref"], au["doc_file"],
            au["ch1"], au["ch2"], au["ch3"], au["ch4"], au["ch5"], au["ch6"], au["ch7"], au["ch8"],
            au["ch9"], au["ch10"], au["ch11"],
            au["status"], au["issues"], au["recs"], "; ".join(sorted(item["codes"]))
        ]
        for ci, val in enumerate(vals, 1):
            c = write_data_cell(ws1, r, ci, val, is_formula=(ci in (9, 10, 11, 13)))
            c.border = b_cell
            if ci in (8, 9, 12):
                c.fill = pf
                c.font = pfont if pf.fill_type else f_data
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="top")
            elif ci == 13:
                c.fill = fl_none
                c.font = pfont if pf.fill_type else f_data
                c.number_format = "+0.0%;-0.0%;0.0%"
                c.alignment = Alignment(horizontal="right", vertical="top")
            elif ci == 15:
                mfl, mfn = mkt_status_style(m_status)
                c.fill, c.font = mfl, mfn
                c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            elif 18 <= ci <= 28:
                fl, fn = level_style(au["ch_levels"][f"ch{ci - 17}"], bold=False)
                c.fill, c.font = fl, fn
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            elif ci == 29:
                fl, fn = ch_style(val, bold=True)
                c.fill, c.font = fl, fn
                c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else:
                c.fill = fl_none
                c.font = f_bold if ci in (10, 11) else f_data
                if ci in (1, 4, 6):
                    c.alignment = Alignment(horizontal="center", vertical="top")
                elif ci == 7:
                    c.number_format = "#,##0.###"
                    c.alignment = Alignment(horizontal="right", vertical="top")
                elif ci in (10, 11):
                    c.number_format = "#,##0.00"
                    c.alignment = Alignment(horizontal="right", vertical="top")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        set_row_h(ws1, r, widths1, min_h=25, max_h=165)

    v_cnt = sum(mkt_cnt.values())
    sc = m_sum["status_counts"]
    if m_sum.get("empty_registry"):
        ws1["L3"] = "Нет применимых позиций ТЦ (0)"
        ws1["M3"] = "-"
        ws1["N3"] = "В проанализированных ЛСР не найдено позиций ТЦ для рыночной проверки"
        ws1["O3"] = "⚠️ Пустой реестр"
    elif market_scope == "none":
        ws1["L3"] = "Режим: без рыночной проверки (только 421/пр + PDF)"
        ws1["M3"] = "Не выполнялась"
        ws1["N3"] = "Рыночная сверка отключена (ячейки H, I, L без заливки)"
        ws1["O3"] = "➖ Отключено"
    else:
        ws1["L3"] = f"Проверено (🟢): {v_cnt} поз. ({verified_sum/total_budget*100:.1f}% бюджета)"
        ws1["M3"] = f"Зел: {mkt_cnt['green']} | Желт: {mkt_cnt['yellow']} | Красн: {mkt_cnt['red']}"
        extra_out = f" | ➖ {sc.get('outside_pareto', 0)}" if market_scope == "pareto" else ""
        ws1["N3"] = (
            f"Охват поиска: {m_sum['documented_in_scope']}/{m_sum['scope_items']} ({m_sum['coverage_pct']:.1f}%) | "
            f"🟢 {sc.get('verified', 0)} | 🟡 {sc.get('partial', 0)} | 🟠 {sc.get('on_request', 0)} | "
            f"🔴 {sc.get('not_found', 0)} | ⚪ {sc.get('not_searched', 0)}{extra_out}"
        )
        ws1["O3"] = "✅ Охват 100%" if m_sum["release_allowed"] else f"❌ Неполный ({m_sum['remaining_in_scope']} ост.)"
    for ci in range(1, 33):
        c = ws1.cell(3, ci)
        c.fill, c.border, c.font = fl_tot, b_tot, f_tot
        if ci in (10, 11):
            c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci in (1, 15):
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws1.freeze_panes = "C6"
    ws1.auto_filter.ref = f"A5:AF{max(5, last1)}"
    setup_print(ws1, "1:5", zoom=90)

    # === SHEET 2: Аудит КАЦ (421пр) ===
    ws2 = wb.create_sheet("Аудит КАЦ (421пр)")
    ws2.sheet_properties.tabColor = "1E5631"
    last2 = 3 + len(agg_list)
    ws2.merge_cells("A1:H1")
    ws2["A1"] = "Отчет аудита КАЦ и обосновывающих документов по Методике № 421/пр"
    ws2["A1"].font = f_title; ws2["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws2.row_dimensions[1].height = 32

    ws2["A2"] = "ИТОГО"
    ws2.merge_cells("B2:D2")
    ws2["B2"] = f"Позиций: {len(agg_list)} | ✅ {overall_stats['✅ Принято']} | ⚠️ {overall_stats['⚠️ Требует уточнения']} | ❌ {overall_stats['❌ Критическая ошибка']}"
    ws2["E2"] = f"=SUBTOTAL(9,E4:E{last2})" if agg_list else 0
    for ci in range(1, 9):
        c = ws2.cell(2, ci); c.fill, c.border, c.font = fl_tot, b_tot, f_tot
        if ci == 5:
            c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci == 1:
            c.alignment = Alignment(horizontal="center", vertical="center")
        else:
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws2.row_dimensions[2].height = 34

    for ci, h in enumerate(["№", "Позиция / № п/п в КАЦ", "Раздел ПД", "Наименование ресурса",
                            "Сумма без НДС, руб.", "Статус", "Выявленные несоответствия", "Рекомендация по исправлению"], 1):
        c = ws2.cell(3, ci, h); c.font, c.fill, c.border = f_hdr, fl_forest, b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws2.row_dimensions[3].height = 42

    widths2 = {1: 9, 2: 27.5, 3: 21, 4: 50.5, 5: 23, 6: 25, 7: 62, 8: 62}
    for ci, w in widths2.items():
        ws2.column_dimensions[get_column_letter(ci)].width = w

    for idx, item in enumerate(agg_list, 1):
        r = 3 + idx
        au = item["au"]
        z = fl_zebra if r % 2 == 1 else fl_none
        for ci, val in enumerate([idx, au["kac_ref"], "; ".join(sorted(item["sections"])), item["name"],
                                  round(item["total_no_vat"], 2), au["status"], au["issues"], au["recs"]], 1):
            c = write_data_cell(ws2, r, ci, val); c.border = b_cell
            if ci == 6:
                fl, fn = ch_style(val, bold=True); c.fill, c.font = fl, fn
                c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else:
                c.fill, c.font = z, (f_bold if ci == 5 else f_data)
                if ci in (1, 3): c.alignment = Alignment(horizontal="center", vertical="top")
                elif ci == 5: c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="top")
                else: c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        set_row_h(ws2, r, widths2, min_h=25, max_h=175)

    ws2.freeze_panes = "A4"
    ws2.auto_filter.ref = f"A3:H{max(3, last2)}"
    setup_print(ws2, "1:3", zoom=95)

    # === SHEET 3: Детализация по ЛСР ===
    ws3 = wb.create_sheet("Детализация по ЛСР")
    ws3.sheet_properties.tabColor = "2C5282"
    raw_sorted = sorted(raw_rows, key=lambda x: (-round(x["total_no_vat"], 2), norm_key(x["name"]), x["lsr_num"], x["pos_num"]))
    last3 = 3 + len(raw_sorted)

    ws3.merge_cells("A1:O1")
    ws3["A1"] = f"Детализация всех {len(raw_sorted)} позиций по КП в разрезе {len(lsr_files)} уникальных ЛСР"
    ws3["A1"].font = f_title; ws3["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws3.row_dimensions[1].height = 32

    ws3["A2"] = "ИТОГО"
    ws3.merge_cells("B2:K2")
    ws3["B2"] = f"Всего исходных строк ТЦ в {len(lsr_files)} ЛСР: {len(raw_sorted)}"
    ws3["L2"] = f"=SUBTOTAL(9,L4:L{last3})" if raw_sorted else 0
    ws3["M2"] = f"=SUBTOTAL(9,M4:M{last3})" if raw_sorted else 0
    for ci in range(1, 16):
        c = ws3.cell(2, ci); c.fill, c.border, c.font = fl_tot, b_tot, f_tot
        if ci in (12, 13): c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci == 1: c.alignment = Alignment(horizontal="center", vertical="center")
        else: c.alignment = Alignment(horizontal="left", vertical="center")
    ws3.row_dimensions[2].height = 32

    for ci, h in enumerate(["№", "ЛСР №", "Объект", "Раздел ПД", "Поз. ЛСР", "Наименование",
                            "Производитель / поставщик", "Ед. изм.", "Кол-во", "Цена без НДС, руб.",
                            f"Цена с НДС {vat_pct_label}%, руб.", "Сумма без НДС, руб.",
                            f"Сумма с НДС {vat_pct_label}%, руб.", "Код ТЦ", "Файл ЛСР"], 1):
        c = ws3.cell(3, ci, h); c.font, c.fill, c.border = f_hdr, fl_navy, b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws3.row_dimensions[3].height = 42

    widths3 = {1: 7.5, 2: 14, 3: 37, 4: 21, 5: 11.5, 6: 53, 7: 30, 8: 10.5, 9: 14, 10: 19.5, 11: 19.5, 12: 23, 13: 23, 14: 37, 15: 48}
    for ci, w in widths3.items():
        ws3.column_dimensions[get_column_letter(ci)].width = w

    for idx, rr in enumerate(raw_sorted, 1):
        r = 3 + idx
        z = fl_zebra if r % 2 == 1 else fl_none
        vals = [idx, rr["lsr_num"], rr["obj_name"], rr["sec_pd"], rr["pos_num"], rr["name"],
                rr["supplier"], rr["unit"], round(rr["qty"], 4), round(rr["unit_price_no_vat"], 2),
                f"=ROUND(J{r}*{vat_mult}, 2)", round(rr["total_no_vat"], 2),
                f"=ROUND(L{r}*{vat_mult}, 2)", rr["code"], rr["lsr_file"]]
        for ci, val in enumerate(vals, 1):
            c = write_data_cell(ws3, r, ci, val, is_formula=(ci in (11, 13))); c.fill, c.border = z, b_cell
            c.font = f_bold if ci in (12, 13) else f_data
            if ci in (1, 2, 4, 5, 8): c.alignment = Alignment(horizontal="center", vertical="top")
            elif ci == 9: c.number_format = "#,##0.###"; c.alignment = Alignment(horizontal="right", vertical="top")
            elif ci in (10, 11, 12, 13): c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="top")
            else: c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        set_row_h(ws3, r, widths3, min_h=24, max_h=130)

    ws3.freeze_panes = "A4"
    ws3.auto_filter.ref = f"A3:O{max(3, last3)}"
    setup_print(ws3, "1:3", zoom=90)

    # === SHEET 4: Сводка по чек-листу ===
    ws4 = wb.create_sheet("Сводка по чек-листу")
    ws4.sheet_properties.tabColor = "4A3F78"
    labels_ch = [
        ("ch1", "1. Вид документа (КП / прайс / счет)"),
        ("ch2", "2. Заверение (подпись и печать / PDF)"),
        ("ch3", f"3. Срок действия (<= 6 мес., {quarter_label})"),
        ("ch4", "4. Текущий уровень цен (руб., аномалии)"),
        ("ch5", "5. Соответствие проекту и ед. изм."),
        ("ch6", "6. Реквизиты поставщика (ИНН, КПП, сайт, ФИО)"),
        ("ch7", f"7. Регион поставщика = регион стройки ({region_label})"),
        ("ch8", "8. Допзатраты (доставка, шефмонтаж, ЗСР, НДС)"),
        ("ch9", "9. Кол-во предложений (>= 3 разных ИНН) [421/пр]"),
        ("ch10", f"10. Мин. цена, очистка НДС {vat_pct_label}%, арифметика [421/пр]"),
        ("ch11", "11. Кодирование ТЦ и сверка с ЛСР [421/пр]"),
    ]
    ws4.merge_cells("A1:E1")
    ws4["A1"] = f"Сводка проверки {len(agg_list)} уникальных позиций (чек-лист + Методика № 421/пр)"
    ws4["A1"].font = f_title; ws4["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws4.row_dimensions[1].height = 32; ws4.row_dimensions[2].height = 10

    for ci, h in enumerate(["Критерий проверки", "Да (Принято)", "Замечание / виз. проверка", "Нет / Критическая ошибка", "% без критичных"], 1):
        c = ws4.cell(3, ci, h); c.font, c.fill, c.border = f_hdr, fl_forest, b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws4.row_dimensions[3].height = 42

    for idx, (k, lbl) in enumerate(labels_ch, 4):
        d = ch_stats[k]
        ws4.row_dimensions[idx].height = 28
        c1 = ws4.cell(idx, 1, lbl); c1.font = f_data; c1.border = b_cell
        c1.fill = fl_zebra if idx % 2 == 0 else fl_none; c1.alignment = Alignment(horizontal="left", vertical="center")
        for ci, val, fl, fn in [(2, d["Да"], fl_green, f_green), (3, d["Замечание/Проверка"], fl_yellow, f_yellow), (4, d["Критично/Нет"], fl_red, f_red)]:
            c = ws4.cell(idx, ci, val); c.fill, c.font, c.border = fl, fn, b_cell
            c.alignment = Alignment(horizontal="center", vertical="center"); c.number_format = "#,##0"
        c5 = ws4.cell(idx, 5, f"=IF((B{idx}+C{idx}+D{idx})=0,0,(B{idx}+C{idx})/(B{idx}+C{idx}+D{idx}))")
        c5.font, c5.border = f_bold, b_cell; c5.fill = fl_zebra if idx % 2 == 0 else fl_none
        c5.alignment = Alignment(horizontal="right", vertical="center"); c5.number_format = "0.0%"

    # Section summary
    by_sec = defaultdict(lambda: {"rows": 0, "sum": 0.0})
    for rr in raw_rows:
        by_sec[rr["sec_pd"]]["rows"] += 1
        by_sec[rr["sec_pd"]]["sum"] += rr["total_no_vat"]
    sec_sorted = sorted(by_sec.items(), key=lambda x: x[1]["sum"], reverse=True)

    r0 = 17
    ws4.merge_cells(f"A{r0}:E{r0}")
    ws4.cell(r0, 1, "Сводка стоимости позиций КП по разделам ПД").font = f_title
    ws4.row_dimensions[r0].height = 32
    for ci, h in enumerate(["Раздел ПД", "Кол-во строк в ЛСР", "Сумма без НДС, руб.", f"Сумма с НДС {vat_pct_label}%, руб.", "Доля, %"], 1):
        c = ws4.cell(r0 + 1, ci, h); c.font, c.fill, c.border = f_hdr, fl_navy, b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws4.row_dimensions[r0 + 1].height = 42

    s_start = r0 + 2
    if sec_sorted:
        s_end = s_start + len(sec_sorted) - 1
        r_tot = s_end + 1
        for i, (sec, dt) in enumerate(sec_sorted):
            r = s_start + i
            ws4.row_dimensions[r].height = 28
            z = fl_zebra if r % 2 == 0 else fl_none
            for ci, val in enumerate([sec, dt["rows"], round(dt["sum"], 2), f"=ROUND(C{r}*{vat_mult}, 2)", f"=IF($C${r_tot}=0,0,C{r}/$C${r_tot})"], 1):
                c = ws4.cell(r, ci, val); c.fill, c.border = z, b_cell
                c.font = f_bold if ci in (3, 4) else f_data
                if ci == 1: c.alignment = Alignment(horizontal="left", vertical="center")
                elif ci == 2: c.alignment = Alignment(horizontal="center", vertical="center"); c.number_format = "#,##0"
                elif ci in (3, 4): c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "#,##0.00"
                else: c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "0.0%"

        ws4.row_dimensions[r_tot].height = 30
        for ci, val in enumerate(["ИТОГО", f"=SUM(B{s_start}:B{s_end})", f"=SUM(C{s_start}:C{s_end})",
                                  f"=SUM(D{s_start}:D{s_end})", f"=SUM(E{s_start}:E{s_end})"], 1):
            c = ws4.cell(r_tot, ci, val); c.fill, c.border, c.font = fl_tot, b_tot, f_tot
            if ci == 2: c.alignment = Alignment(horizontal="center", vertical="center"); c.number_format = "#,##0"
            elif ci in (3, 4): c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "#,##0.00"
            elif ci == 5: c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "0.0%"
    else:
        # Empty registry safe layout: no inverted =SUM(C19:C18) range (W18)
        ws4.row_dimensions[s_start].height = 28
        for ci, val in enumerate(["Нет распознанных позиций ТЦ", 0, 0.0, 0.0, 0.0], 1):
            c = ws4.cell(s_start, ci, val); c.fill, c.border, c.font = fl_yellow, b_cell, f_yellow_r
            if ci == 1: c.alignment = Alignment(horizontal="left", vertical="center")
            elif ci == 2: c.alignment = Alignment(horizontal="center", vertical="center"); c.number_format = "#,##0"
            elif ci in (3, 4): c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "#,##0.00"
            else: c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "0.0%"
        r_tot = s_start + 1
        ws4.row_dimensions[r_tot].height = 30
        for ci, val in enumerate(["ИТОГО", 0, 0.0, 0.0, 0.0], 1):
            c = ws4.cell(r_tot, ci, val); c.fill, c.border, c.font = fl_tot, b_tot, f_tot
            if ci == 2: c.alignment = Alignment(horizontal="center", vertical="center"); c.number_format = "#,##0"
            elif ci in (3, 4): c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "#,##0.00"
            elif ci == 5: c.alignment = Alignment(horizontal="right", vertical="center"); c.number_format = "0.0%"

    # Market Search Completeness Control Block
    mr = r_tot + 2
    ws4.merge_cells(f"A{mr}:E{mr}")
    ws4.cell(mr, 1, f"Контроль полноты рыночной проверки ({scope_desc})").font = f_title
    ws4.row_dimensions[mr].height = 32
    for ci, h in enumerate(["Показатель полноты", "Позиций", "Сумма без НДС, руб.", "Доля бюджета, %", "Статус / комментарий"], 1):
        c = ws4.cell(mr + 1, ci, h); c.font, c.fill, c.border = f_hdr, fl_plum, b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws4.row_dimensions[mr + 1].height = 38

    sc_cnt = m_sum["status_counts"]
    sc_sum = m_sum["status_sums"]
    tb = m_sum["total_budget"]

    def _bshare(v):
        return (v / tb) if tb > 0 else 0.0

    if m_sum.get("empty_registry"):
        comp_rows = [
            ("Всего уникальных позиций в реестре", 0, 0.0, 0.0, scope_desc, fl_none, f_bold),
            (f"В выбранном охвате ({market_scope})", 0, 0.0, 0.0, "Нет применимых позиций ТЦ в ЛСР", fl_yellow, f_yellow),
            ("ИТОГО охват поиска: 0/0 (нет позиций ТЦ)", 0, 0.0, 0.0,
             "⚠️ Нет применимых позиций (проверьте шифры ТЦ в ЛСР)", fl_yellow, f_yellow),
        ]
    else:
        comp_rows = [
            ("Всего уникальных позиций в реестре", m_sum["total_items"], m_sum["total_budget"], _bshare(m_sum["total_budget"]), scope_desc, fl_none, f_bold),
            (f"В выбранном охвате ({market_scope})", m_sum["scope_items"], m_sum["scope_budget"], _bshare(m_sum["scope_budget"]),
             "Подлежат обязательной документированной проверке" if market_scope != "none" else "Отключено пользователем", fl_none, f_data),
        ]
        if market_scope != "none":
            comp_rows.extend([
                ("🟢 Проверено (>= 3 независимых поставщиков)", sc_cnt.get("verified", 0), sc_sum.get("verified", 0.0), _bshare(sc_sum.get("verified", 0.0)),
                 f"Зел: {mkt_cnt['green']} | Желт: {mkt_cnt['yellow']} | Красн: {mkt_cnt['red']}", fl_green, f_green),
                ("🟡 Частично проверено (1–2 поставщика)", sc_cnt.get("partial", 0), sc_sum.get("partial", 0.0), _bshare(sc_sum.get("partial", 0.0)),
                 "Без цветовой заливки H/I/L (< 3 поставщиков)", fl_yellow, f_yellow),
                ("🟠 Цена по запросу (подтверждено URL)", sc_cnt.get("on_request", 0), sc_sum.get("on_request", 0.0), _bshare(sc_sum.get("on_request", 0.0)),
                 "Индивидуальное/проектное оборудование", fl_yellow, f_yellow),
                ("🔴 Цена не найдена (поиск зафиксирован)", sc_cnt.get("not_found", 0), sc_sum.get("not_found", 0.0), _bshare(sc_sum.get("not_found", 0.0)),
                 "Зафиксированы запросы и результаты поиска", fl_red, f_red),
                ("⚪ Поиск не выполнен (осталось обработать)", sc_cnt.get("not_searched", 0), sc_sum.get("not_searched", 0.0), _bshare(sc_sum.get("not_searched", 0.0)),
                 "Блокирует выпуск отчёта при --strict-coverage" if sc_cnt.get("not_searched", 0) else "Пропусков нет",
                 fl_red if sc_cnt.get("not_searched", 0) else fl_green, f_red if sc_cnt.get("not_searched", 0) else f_green),
            ])
            if market_scope == "pareto":
                comp_rows.append((
                    "➖ Вне отсечки Парето (мелкие комплектующие)",
                    sc_cnt.get("outside_pareto", 0), sc_sum.get("outside_pareto", 0.0), _bshare(sc_sum.get("outside_pareto", 0.0)),
                    f"Ниже порога {pareto_pct_lbl}% бюджета / <{min_sum_k} тыс. руб.", fl_none, f_data,
                ))
            doc_sum = m_sum.get("documented_sum", 0.0)
            rel_lbl = (
                f"✅ Разрешён (охват зоны '{market_scope}' 100%)"
                if m_sum["release_allowed"]
                else f"❌ Неполный охват (осталось {m_sum['remaining_in_scope']} поз.)"
            )
            rel_fl = fl_green if m_sum["release_allowed"] else fl_red
            rel_fn = f_green if m_sum["release_allowed"] else f_red
            comp_rows.append((
                f"ИТОГО охват поиска: {m_sum['documented_in_scope']}/{m_sum['scope_items']} ({m_sum['coverage_pct']:.2f}%)",
                m_sum["documented_in_scope"], doc_sum, _bshare(doc_sum),
                rel_lbl, rel_fl, rel_fn,
            ))
        else:
            comp_rows.append((
                "Выпуск итогового отчёта (только 421/пр + PDF)",
                m_sum["total_items"], m_sum["total_budget"], _bshare(m_sum["total_budget"]),
                "✅ Разрешён (рыночная сверка отключена)", fl_green, f_green,
            ))

    for ci_row, (lbl, cnt_v, sum_v, pct_v, note_v, r_fl, r_fn) in enumerate(comp_rows, mr + 2):
        ws4.row_dimensions[ci_row].height = 28
        for ci, val in enumerate([lbl, cnt_v, round(sum_v, 2), pct_v, note_v], 1):
            c = ws4.cell(ci_row, ci, val); c.border = b_cell
            if ci in (1, 5):
                c.fill, c.font = r_fl, r_fn
                c.alignment = Alignment(horizontal="left" if ci == 1 else "center", vertical="center", wrap_text=True)
            elif ci == 2:
                c.fill, c.font = fl_none, f_bold; c.number_format = "#,##0"; c.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 3:
                c.fill, c.font = fl_none, f_data; c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.fill, c.font = fl_none, f_bold; c.number_format = "0.0%"; c.alignment = Alignment(horizontal="right", vertical="center")

    # Color Legend + Notes
    lr = mr + 2 + len(comp_rows) + 1
    ws4.merge_cells(f"A{lr}:E{lr}")
    ws4.cell(lr, 1, "Легенда цветовой кодировки в таблице").font = f_title
    ws4.row_dimensions[lr].height = 32
    for idx, (fl, fn, lbl, desc) in enumerate([
        (fl_green, f_green, "Светло-зеленый", "Рынок: отклонение цены за ед. в пределах ±20% | Аудит: все требования выполнены (✅ Принято)"),
        (fl_yellow, f_yellow, "Светло-желтый", "Рынок: отклонение цены за ед. от 20% до 40% | Аудит: есть некритичные замечания (⚠️ Требует уточнения)"),
        (fl_red, f_red, "Светло-красный", "Рынок: отклонение цены за ед. более 40% | Аудит: критическая ошибка (❌ Критическая ошибка)"),
        (fl_none, f_data, "Без заливки", "Рынок: индивидуальное изготовление / цена по запросу / <3 открытых предложений (не проверено)"),
    ], 1):
        rr = lr + idx; ws4.row_dimensions[rr].height = 28
        c1 = ws4.cell(rr, 1, lbl); c1.fill, c1.font, c1.border = fl, fn, b_cell; c1.alignment = Alignment(horizontal="center", vertical="center")
        ws4.merge_cells(f"B{rr}:E{rr}")
        c2 = ws4.cell(rr, 2, desc); c2.font = f_data; c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for ci in range(2, 6): ws4.cell(rr, ci).border = b_cell

    # Notes on duplicates, unused KAC files/groups, unparsed LSR candidates & KAC code conflicts
    nr = lr + 6
    unused_kac = sorted(set(kac_files_seen) - used_kac_files)
    unused_kac_groups = sorted(gk for gk in (set(kac_groups.keys()) - used_kac_groups) if gk[0] in used_kac_files)
    notes = []
    if excluded_dups:
        notes.append("Исключены дубли ЛСР (взяты актуальные версии): " + "; ".join(f"{fn} ({old} -> {new})" for fn, old, new in excluded_dups))
    if excluded_kac_dups:
        notes.append("Исключены дубли КАЦ (взяты актуальные версии): " + "; ".join(f"{fn} ({old} -> {new})" for fn, old, new in excluded_kac_dups))
    if unused_kac:
        notes.append("КАЦ без смет ЛСР (файлы целиком не привязаны): " + ", ".join(unused_kac))
    if unused_kac_groups:
        grp_preview = []
        for gk in unused_kac_groups[:15]:
            fn_g, ws_g, _sec_g, bnum_g = gk
            recs_g = kac_groups[gk]
            nm_g = recs_g[0]["name_pd"][:45] if recs_g and recs_g[0]["name_pd"] else "-"
            grp_preview.append(f"{fn_g}!{ws_g} поз.{bnum_g} ({nm_g})")
        suffix = f" ... (+{len(unused_kac_groups) - 15})" if len(unused_kac_groups) > 15 else ""
        notes.append(f"КАЦ без смет ЛСР (непривязанные позиции/группы: {len(unused_kac_groups)}): " + "; ".join(grp_preview) + suffix)
    if unparsed_lsr_candidates:
        cand_preview = [
            f"{c['lsr_file']}!{c['sheet']}:R{c['row']} ({c['code']} | {c['name'][:40]})"
            for c in unparsed_lsr_candidates[:15]
        ]
        suffix = f" ... (+{len(unparsed_lsr_candidates) - 15})" if len(unparsed_lsr_candidates) > 15 else ""
        notes.append(
            f"Нестандартные строки-кандидаты в ЛСР (не включены в реестр ТЦ: {len(unparsed_lsr_candidates)}): "
            + "; ".join(cand_preview) + suffix
        )
    if kac_code_conflicts:
        conf_preview = [f"{k} ({', '.join(v[:3])})" for k, v in sorted(kac_code_conflicts.items())[:10]]
        notes.append(f"Конфликты дублирующихся шифров ТЦ в КАЦ ({len(kac_code_conflicts)}): " + "; ".join(conf_preview))
    for i, nt in enumerate(notes):
        ws4.merge_cells(f"A{nr+i}:E{nr+i}")
        c = ws4.cell(nr + i, 1, nt); c.font = f_sub; c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws4.row_dimensions[nr + i].height = 34 if len(nt) > 120 else 28

    for ci, w in {1: 57.5, 2: 23, 3: 27.5, 4: 27.5, 5: 21}.items():
        ws4.column_dimensions[get_column_letter(ci)].width = w
    ws4.freeze_panes = "A4"
    setup_print(ws4, "1:3", zoom=100)

    # === SHEET 5: Проверка файлов КП (PDF) ===
    ws5 = wb.create_sheet("Проверка файлов КП (PDF)")
    ws5.sheet_properties.tabColor = "2B6CB0"
    docs_sorted = sorted(used_docs.items(), key=lambda x: x[1]["sum_no_vat"], reverse=True)
    last5 = 3 + len(docs_sorted)

    ws5.merge_cells("A1:M1")
    ws5["A1"] = f"Аудит файлов коммерческих предложений и прайс-листов ({len(docs_sorted)} документов)"
    ws5["A1"].font = f_title; ws5["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws5.row_dimensions[1].height = 32

    pdf_st_cnt = Counter()
    for (pdf_f, doc_f), _ in docs_sorted:
        sts = doc_statuses.get((pdf_f, doc_f), set())
        if "❌ Критическая ошибка" in sts: pdf_st_cnt["red"] += 1
        elif "⚠️ Требует уточнения" in sts: pdf_st_cnt["yellow"] += 1
        else: pdf_st_cnt["green"] += 1

    ws5["A2"] = "ИТОГО"
    ws5.merge_cells("B2:E2")
    ws5["B2"] = f"Документов: {len(docs_sorted)} | ✅ Пройдено: {pdf_st_cnt['green']} | ⚠️ Есть замечания: {pdf_st_cnt['yellow']} | ❌ Критично: {pdf_st_cnt['red']}"
    ws5["F2"] = f"=SUBTOTAL(9,F4:F{last5})" if docs_sorted else 0
    ws5["G2"] = f"=SUBTOTAL(9,G4:G{last5})" if docs_sorted else 0
    for ci in range(1, 14):
        c = ws5.cell(2, ci); c.fill, c.border, c.font = fl_tot, b_tot, f_tot
        if ci == 6: c.number_format = "#,##0"; c.alignment = Alignment(horizontal="center", vertical="center")
        elif ci == 7: c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci == 1: c.alignment = Alignment(horizontal="center", vertical="center")
        else: c.alignment = Alignment(horizontal="left", vertical="center")
    ws5.row_dimensions[2].height = 32

    for ci, h in enumerate(["№", "Файл / сборник PDF", "Документ (из КАЦ)", "Поставщик", "Город склада",
                            "Позиций в реестре", "Сумма без НДС, руб.", "Страницы в PDF",
                            "Текстовый слой / Скан", "Синяя печать/подпись (пикс.)", "ФИО в тексте",
                            "Доставка в тексте", "Итог проверки"], 1):
        c = ws5.cell(3, ci, h); c.font, c.fill, c.border = f_hdr, fl_steel, b_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws5.row_dimensions[3].height = 44

    widths5 = {1: 7, 2: 18.5, 3: 53, 4: 34.5, 5: 23, 6: 14, 7: 23, 8: 17.5, 9: 22, 10: 17.5, 11: 14, 12: 17.5, 13: 23}
    for ci, w in widths5.items():
        ws5.column_dimensions[get_column_letter(ci)].width = w

    for idx, ((pdf_f, doc_f), d) in enumerate(docs_sorted, 1):
        r = 3 + idx
        inf = d["info"]
        sts = doc_statuses.get((pdf_f, doc_f), set())
        if "❌ Критическая ошибка" in sts:
            fl, fn_st, lbl = fl_red, f_red, "❌ Критично"
        elif "⚠️ Требует уточнения" in sts:
            fl, fn_st, lbl = fl_yellow, f_yellow, "⚠️ Есть замечания"
        else:
            fl, fn_st, lbl = fl_green, f_green, "✅ Пройдено"

        if inf.get("ambiguous"):
            layer = "Неоднозначный PDF"
        elif inf.get("empty_pdf"):
            layer = "Пустой PDF (0 стр.)"
        elif not inf["found"]:
            layer = "Не найден"
        elif inf["is_scan_only"]:
            layer = "Скан (без текста)"
        elif inf.get("is_ocr"):
            layer = "Скан (OCR)"
        elif inf.get("extractor"):
            layer = f"Текст ({inf['extractor']})"
        else:
            layer = "Текстовый PDF"
        if inf.get("has_eds") and inf.get("found"):
            layer += " + ЭЦП"
        fio_s = "-" if not inf["found"] or inf["is_scan_only"] else ("Да" if inf["has_fio"] else ("Должность без ФИО" if inf.get("has_position") else "Нет"))
        deliv_s = "-" if not inf["found"] or inf["is_scan_only"] else ("Включена" if inf["has_delivery_incl"] else ("Самовывоз" if inf["has_pickup"] else "Не указана"))
        vals = [idx, pdf_f, doc_f, d["supplier"], d["city"], d["count"], round(d["sum_no_vat"], 2),
                inf["pages_str"], layer, inf["blue_px_max"], fio_s, deliv_s, lbl]
        for ci, val in enumerate(vals, 1):
            c = write_data_cell(ws5, r, ci, val); c.fill, c.border = fl, b_cell
            c.font = fn_st if ci == 13 else (f_bold if ci == 7 else f_data)
            if ci == 7: c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="top")
            elif ci in (6, 10): c.number_format = "#,##0"; c.alignment = Alignment(horizontal="center", vertical="top")
            elif ci in (1, 8, 9, 11, 12, 13): c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else: c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        set_row_h(ws5, r, widths5, min_h=25, max_h=95)

    ws5.freeze_panes = "A4"
    ws5.auto_filter.ref = f"A3:M{max(3, last5)}"
    setup_print(ws5, "1:3", zoom=95)

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    wb.save(args.out)
    print(f"Saved 5-sheet 11pt KAC Audit Workbook: {args.out}")
    print(f"LSRs: {len(lsr_files)} (excluded dups: {len(excluded_dups)}) | Raw TC: {len(raw_rows)} | Unique: {len(agg_list)} | VAT: {vat_pct_label}%")
    if unparsed_lsr_candidates:
        print(f"Unparsed LSR candidates (non-TC): {len(unparsed_lsr_candidates)}")
    if unused_kac_groups:
        print(f"Unused KAC groups: {len(unused_kac_groups)}")
    if kac_code_conflicts:
        print(f"KAC duplicate-code conflicts: {len(kac_code_conflicts)}")
    print("Audit status:", dict(overall_stats))
    sc_out = m_sum["status_counts"]
    if m_sum.get("empty_registry"):
        rel_txt = "⚠️ Пустой реестр (нет позиций ТЦ)"
    else:
        rel_txt = "✅ Разрешён" if m_sum["release_allowed"] else f"❌ Неполный охват (осталось {m_sum['remaining_in_scope']})"
    print(
        f"Market scope: {market_scope} | Coverage: {m_sum['documented_in_scope']}/{m_sum['scope_items']} ({m_sum['coverage_pct']:.2f}%) | "
        f"Release: {rel_txt}"
    )
    if market_scope != "none":
        print(
            f"Market statuses: 🟢={sc_out.get('verified', 0)} 🟡={sc_out.get('partial', 0)} "
            f"🟠={sc_out.get('on_request', 0)} 🔴={sc_out.get('not_found', 0)} "
            f"⚪={sc_out.get('not_searched', 0)} ➖={sc_out.get('outside_pareto', 0)} | "
            f"errors={len(m_errs)}, warnings={len(m_warns)}"
        )
    print("Market scope preview (for Step 4 choice):")
    print(
        f"  [pareto] {pareto_pct_lbl}% budget ({pareto_info['by_budget_count']} pos) vs >={min_sum_k}k RUB ({pareto_info['by_threshold_count']} pos) "
        f"-> {pareto_info['pareto_count']}/{pareto_info['total_count']} pos ({pareto_info['pareto_pct']:.1f}% budget, {pareto_info['pareto_sum']:,.0f} RUB); "
        f"minor skipped: {pareto_info['minor_count']} pos ({pareto_info['minor_pct']:.1f}%)"
    )
    print(f"  [all]    {pareto_info['total_count']}/{pareto_info['total_count']} pos (100.0% budget, {pareto_info['total_budget']:,.0f} RUB)")
    print(f"  [none]   0/{pareto_info['total_count']} pos (421/pr + PDF audit only)")


if __name__ == "__main__":
    main()
