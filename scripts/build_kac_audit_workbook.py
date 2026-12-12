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
    reconcile_market_coverage,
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
        m = re.search(r"\b(\d{2})[._-](\d{2})[._-](\d{4})\b", s)
        if m:
            return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
        m_iso = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", s)
        if m_iso:
            return f"{m_iso.group(3)}.{m_iso.group(2)}.{m_iso.group(1)}"
    return ""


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
                en = out[i + 1]["page"] - 1 if i + 1 < len(out) else num_p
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

    def _empty_result(self, matched_pdf=""):
        return {
            "found": False, "matched_pdf": matched_pdf, "match_mode": "",
            "pages_str": "Не найден в PDF", "has_text": False,
            "is_scan_only": False, "is_ocr": False, "extractor": "",
            "encoding_issue": False, "blue_px_max": 0, "has_fio": False,
            "has_delivery_incl": False, "has_pickup": False, "has_fx": False,
        }

    def _summarize_span(self, pdf_key, st, en, match_mode):
        pages_all = self.meta[pdf_key]["pages"]
        pages = pages_all[st - 1:en]
        all_text = "\n".join(pg.get("text", "") for pg in pages)
        low = all_text.lower()
        has_text = any(pg.get("text_len", 0) > 40 for pg in pages)
        ocr_pages = [pg for pg in pages if pg.get("ocr_applied")]
        native_pages = [pg for pg in pages if pg.get("text_len", 0) > 40 and not pg.get("ocr_applied")]
        is_ocr = bool(has_text and ocr_pages and not native_pages)
        methods_cnt = Counter(
            pg.get("extraction_method", "")
            for pg in pages
            if pg.get("extraction_method") and pg.get("extraction_method") != "none"
        )
        extractor = methods_cnt.most_common(1)[0][0] if methods_cnt else ""
        return {
            "found": True,
            "matched_pdf": pdf_key,
            "match_mode": match_mode,
            "pages_str": f"с. {st}" if st == en else f"с. {st}-{en}",
            "has_text": has_text,
            "is_scan_only": not has_text,
            "is_ocr": is_ocr,
            "extractor": extractor,
            "encoding_issue": any(pg.get("encoding_issue") for pg in pages),
            "blue_px_max": max((pg.get("blue_px", 0) for pg in pages), default=0),
            "has_fio": bool(re.search(
                r"(директор|менеджер|исполнитель|подготовил|составил|руководитель|начальник|специалист|инженер|и\.п\.|ип\s+[а-яё]+|[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.)",
                all_text)),
            "has_delivery_incl": bool(re.search(
                r"(?<!без\s)доставк[а-яё]*(?:\s+на\s+объект|\s+до\s+объект[а-яё]*|\s+до\s+склад[а-яё]*)?\s+(?:включ|учтен|бесплатн)"
                r"|(?<!без\s)(?:с\s+)?доставк[а-яё]*\s+(?:до|на)\s+объект(?!\s*(?:не\s+включ|оплачивается\s+отдельно))"
                r"|(?<!без\s)с\s+учет[а-яё]*\s+доставк",
                low,
            )),
            "has_pickup": bool(re.search(r"самовывоз|франко-склад|со\s+склада|без\s+учет[а-я]*\s+доставк", low)),
            "has_fx": bool(re.search(r"\b(usd|eur|евро|доллар|у\.е\.)\b", low)),
        }

    def _match_direct_file(self, doc_file, dnum, doc_date, supplier_tokens):
        if not doc_file:
            return None
        nk_exact = norm_bm(doc_file)
        nk_loose = norm_bm_loose(doc_file)
        doc_rel = fold_homoglyphs(str(doc_file).replace("\\", "/").strip())
        dnum_f = fold_homoglyphs(dnum) if dnum else ""

        # 1a. Relative path suffix match FIRST (disambiguates duplicate basenames across folders,
        #     e.g. 'C:\Проект\СС\Прайс.pdf' -> 'СС/Прайс.pdf' rather than 'ЭОМ/Прайс.pdf')
        if "/" in doc_rel:
            doc_rel_no_ext = doc_rel[:-4] if doc_rel.endswith(".pdf") else doc_rel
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
                    return pdf_key

        # 1b. Exact or loose stem match against any PDF filename / key
        if nk_exact:
            for pdf_key, m in self.meta.items():
                if nk_exact in m["bm_exact"]:
                    return pdf_key
        if len(nk_loose) >= 4:
            for pdf_key, m in self.meta.items():
                if nk_loose in m["bm_loose"]:
                    return pdf_key

        # 1c. Non-bundle individual PDF filename match by doc_num or supplier+date
        best_key, best_score = None, 0
        for pdf_key, m in self.meta.items():
            if m["is_bundle"]:
                continue
            nf = m["name_folded"]
            has_num = bool(dnum_f and len(dnum_f) >= 3 and dnum_f in nf)
            has_date = _date_in_text(doc_date, nf)
            sup_hits = sum(1 for tok in supplier_tokens if tok in nf)
            score = 0
            if has_num and (sup_hits > 0 or has_date):
                score = 100 + sup_hits * 10 + (10 if has_date else 0)
            elif sup_hits > 0 and has_date:
                score = 80 + sup_hits * 10
            elif has_num and len(dnum_f) >= 5 and not dnum_f.isdigit():
                score = 60
            if score > best_score:
                best_score = score
                best_key = pdf_key
        return best_key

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
                if dnum_f in bm_ex or dnum_f in bm_ls:
                    sup_score = sum(1 for tok in supplier_tokens if tok in bm_ls)
                    dt_score = 1 if _date_in_text(doc_date, bm_ex) else 0
                    hits.append((sup_score * 10 + dt_score, s0, e0))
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

        # 2. Document number in text (narrowed by supplier/INN/date when available)
        if dnum_f and len(dnum_f) >= 3:
            mp = [i + 1 for i, pt in enumerate(folded_pages) if dnum_f in pt]
            if mp:
                strong = [
                    pg for pg in mp
                    if _page_has_supplier(folded_pages[pg - 1])
                    or _date_in_text(doc_date, folded_pages[pg - 1])
                ]
                if strong:
                    return _select_page_span(strong, prefer_pages=strong)
                if not strict or (len(dnum_f) >= 5 and not dnum_f.isdigit()):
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

        # Tier 1: Direct individual PDF file match (any filename!)
        direct_pdf = self._match_direct_file(doc_file, dnum, dt, sup_tokens)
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

        # Tier 3: Cross-PDF fallback across ALL other indexed PDFs
        others = [p for p in self.meta if p != preferred_pdf]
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


def discover_unique_kacs(kac_dir):
    """Find KAC .xlsx files recursively (or accept a single .xlsx path); pick latest if duplicated."""
    if os.path.isfile(kac_dir):
        fn = os.path.basename(kac_dir)
        return [(fn, fn, kac_dir)]
    by_name = defaultdict(list)
    for root, dirs, files in os.walk(kac_dir):
        dirs.sort()
        for fn in sorted(files):
            if fn.endswith(".xlsx") and not fn.startswith("~$"):
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, kac_dir)
                by_name[fn].append((os.path.getmtime(full), rel, full))
    selected = []
    for fn, entries in sorted(by_name.items()):
        entries.sort(key=lambda x: (x[0], x[1]))
        selected.append((entries[-1][1], fn, entries[-1][2]))
    return selected


def discover_unique_lsrs(lsr_dir):
    """Find all LSR .xlsx files; if duplicates by basename exist across folders, pick the latest by mtime/folder order."""
    by_name = defaultdict(list)
    for root, _, files in os.walk(lsr_dir):
        for fn in sorted(files):
            if fn.endswith(".xlsx") and not fn.startswith("~$"):
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, lsr_dir)
                by_name[fn].append((os.path.getmtime(full), rel, full))
    selected = []
    excluded_dups = []
    for fn, entries in sorted(by_name.items()):
        entries.sort(key=lambda x: (x[0], x[1]))
        selected.append((entries[-1][1], fn, entries[-1][2]))
        for old in entries[:-1]:
            excluded_dups.append((fn, old[1], entries[-1][1]))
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

    audit_dt = datetime.strptime(args.audit_date, "%Y-%m-%d")
    six_months_ago = audit_dt - timedelta(days=183)
    q_end_dt = datetime.strptime(args.q_end, "%Y-%m-%d") if args.q_end else None
    local_tokens = [t.strip().lower() for t in args.local_regions.split(",") if t.strip()]

    # Load optional PDF index
    pdf_idx = {}
    if args.pdf_index and os.path.exists(args.pdf_index):
        with open(args.pdf_index, encoding="utf-8") as f:
            pdf_idx = json.load(f)

    pdf_matcher = PdfMatcher(pdf_idx)

    def get_pdf_info(pdf_file, doc_file, supplier="", inn="", doc_date="", code=""):
        return pdf_matcher.resolve(
            pdf_file, doc_file, supplier=supplier, inn=inn, doc_date=doc_date, code=code
        )

    # Effective market scope: explicit flag or auto ('pareto' if --market-json exists, else 'none')
    has_market_file = bool(args.market_json and os.path.exists(args.market_json))
    if args.market_json and not has_market_file and (args.strict_coverage or args.strict_market):
        print(f"[market-validator] [ERROR] Файл --market-json не найден: {args.market_json}", file=sys.stderr)
        sys.exit(2)
    market_scope = args.market_scope or ("pareto" if has_market_file else "none")
    min_sum_k = int(round(args.pareto_min_sum / 1000.0)) if args.pareto_min_sum >= 1000 else int(round(args.pareto_min_sum))
    minor_note = f"Вне отсечки Парето (мелкие комплектующие <{min_sum_k} тыс. руб., оставлено без заливки)"
    mj_raw = {}
    if market_scope != "none" and has_market_file:
        with open(args.market_json, encoding="utf-8") as f:
            mj_raw = json.load(f)
        if isinstance(mj_raw, dict) and "minor_note" in mj_raw:
            minor_note = mj_raw["minor_note"]

    # 1. Load KAC files
    kac_by_code, kac_all = {}, []
    kac_by_inn, kac_groups = defaultdict(list), defaultdict(list)
    vat_samples = Counter()
    kac_files_seen = []
    detected_quarter = ""

    for _rel_kac, fn, full_kac_path in discover_unique_kacs(args.kac_dir):
        kac_files_seen.append(fn)
        pdf_f = detect_pdf_for_kac(fn, pdf_idx)
        wb = openpyxl.load_workbook(full_kac_path, data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        cur_sec = ""
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
            if r_idx == 8 and not detected_quarter and len(row) > 26 and row[26]:
                detected_quarter = norm_text(row[26]).replace(" г.", "")
            if r_idx < 15:
                continue
            c1 = str(row[0]).strip() if len(row) > 0 and row[0] is not None else ""
            c2 = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            if c1 and not c2 and "раздел" in c1.lower():
                cur_sec = c1
                continue
            if not c2.startswith("ТЦ"):
                continue
            base_num = c1.split(".")[0] if "." in c1 else c1
            parts = c2.split("_")
            inn = norm_text(row[23]) if len(row) > 23 and row[23] is not None else (parts[3] if len(parts) > 3 else "")
            p_vat = float(row[6]) if len(row) > 6 and isinstance(row[6], (int, float)) else None
            p_novat = float(row[7]) if len(row) > 7 and isinstance(row[7], (int, float)) else None
            if p_vat and p_novat and p_novat > 0:
                vat_samples[round(p_vat / p_novat - 1, 2)] += 1
            gk = (fn, cur_sec, base_num)
            rec = {
                "kac_file": fn,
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
                "p_unit": float(row[11]) if len(row) > 11 and isinstance(row[11], (int, float)) else None,
                "date_col": norm_text(row[8]) if len(row) > 8 else "",
                "k_conv": row[10] if len(row) > 10 else None,
                "deliv_rub": float(row[13]) if len(row) > 13 and isinstance(row[13], (int, float)) else 0.0,
                "zsr_pct": float(row[14]) if len(row) > 14 and isinstance(row[14], (int, float)) else 0.0,
                "zsr_rub": float(row[15]) if len(row) > 15 and isinstance(row[15], (int, float)) else 0.0,
                "extra_rub": float(row[18]) if len(row) > 18 and isinstance(row[18], (int, float)) else 0.0,
                "smet_price": float(row[19]) if len(row) > 19 and isinstance(row[19], (int, float)) else None,
                "supplier": norm_text(row[20]) if len(row) > 20 else "",
                "kpp": norm_text(row[22]) if len(row) > 22 and row[22] is not None else "",
                "inn": inn,
                "site": norm_text(row[24]) if len(row) > 24 and row[24] is not None else "",
                "city": norm_text(row[25]) if len(row) > 25 and row[25] is not None else "",
                "status_code": row[26] if len(row) > 26 else None,
                "doc_file": norm_text(row[31]) if len(row) > 31 and row[31] is not None else "",
            }
            kac_by_code[c2] = rec
            kac_all.append(rec)
            kac_groups[gk].append(rec)
            if inn:
                kac_by_inn[inn].append(rec)
        wb.close()

    vat_rate = args.vat if args.vat is not None else (vat_samples.most_common(1)[0][0] if vat_samples else 0.22)
    vat_mult = round(1.0 + vat_rate, 4)
    vat_pct_label = int(round(vat_rate * 100))
    quarter_label = args.quarter_label or detected_quarter or "квартал сметы"
    region_label = args.region_label

    # 2. Discover & parse unique LSRs
    lsr_files, excluded_dups = discover_unique_lsrs(args.lsr_dir)
    raw_rows = []
    used_kac_files = set()

    for rel, fn, full in lsr_files:
        wb = openpyxl.load_workbook(full, data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        lsr_num, obj_name, osnovanie = "", "", ""
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
            if r_idx <= 40:
                c1 = norm_text(row[0]) if len(row) > 0 and row[0] is not None else ""
                c2 = norm_text(row[1]) if len(row) > 1 and row[1] is not None else ""
                if "ЛОКАЛЬНЫЙ СМЕТНЫЙ РАСЧЕТ" in c1:
                    m = re.search(r"№\s*([0-9-]+)", c1)
                    lsr_num = m.group(1) if m else c1
                if r_idx == 16 and c1:
                    obj_name = c1
                if c1 == "Основание" and c2:
                    osnovanie = c2
                continue
            c2 = norm_text(row[1]) if len(row) > 1 and row[1] is not None else ""
            if not c2.startswith("ТЦ"):
                continue
            pos_num = norm_text(row[0]) if row[0] is not None else ""
            name = norm_text(row[2]) if len(row) > 2 and row[2] is not None else ""
            unit = norm_text(row[7]) if len(row) > 7 and row[7] is not None else ""
            unit_clean = unit.rstrip(".") if unit in ("шт.", "компл.", "м.", "кг.") else unit
            qty = float(row[10]) if len(row) > 10 and row[10] not in (None, "") else 0.0
            unit_price = float(row[13]) if len(row) > 13 and row[13] not in (None, "") else 0.0
            total_no_vat = float(row[15]) if len(row) > 15 and row[15] not in (None, "") else qty * unit_price

            kac = kac_by_code.get(c2)
            if not kac:
                parts = c2.split("_")
                inn = parts[3] if len(parts) > 3 else ""
                nk = norm_key(name)
                for cand in kac_all:
                    if cand["smet_price"] is not None and abs(cand["smet_price"] - unit_price) < 0.05:
                        if norm_key(cand["name_pd"]) == nk or (inn and cand["inn"] == inn):
                            kac = cand
                            break
                if not kac and inn and inn in kac_by_inn:
                    kac = {"supplier": kac_by_inn[inn][0]["supplier"],
                           "status_code": kac_by_inn[inn][0]["status_code"], "inn": inn}

            if kac and "kac_file" in kac:
                used_kac_files.add(kac["kac_file"])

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
                "lsr_file": rel, "lsr_num": lsr_num, "obj_name": obj_name,
                "sec_pd": clean_section_pd(osnovanie, fn), "pos_num": pos_num,
                "code": c2, "name": name, "supplier": supplier, "status_label": status_label,
                "unit": unit_clean, "qty": qty, "unit_price_no_vat": unit_price,
                "total_no_vat": total_no_vat, "kac": kac
            })
        wb.close()

    # 3. Aggregate & sort descending by total_no_vat
    agg = {}
    for r in raw_rows:
        key = (norm_key(r["name"]), r["unit"], r["supplier"], round(r["unit_price_no_vat"], 2))
        if key not in agg:
            agg[key] = {
                "name": r["name"], "supplier": r["supplier"], "status_label": r["status_label"],
                "sections": set(), "codes": set(), "unit": r["unit"],
                "qty": 0.0, "unit_price_no_vat": r["unit_price_no_vat"], "total_no_vat": 0.0,
                "kac": r["kac"]
            }
        a = agg[key]
        a["sections"].add(r["sec_pd"])
        a["codes"].add(r["code"])
        a["qty"] += r["qty"]
        a["total_no_vat"] += r["total_no_vat"]
        if (not a["kac"] or "kac_file" not in a["kac"]) and r["kac"] and "kac_file" in r["kac"]:
            a["kac"] = r["kac"]

    agg_list = sorted(agg.values(), key=lambda x: (-round(x["total_no_vat"], 2), norm_key(x["name"]), x["supplier"]))
    for _item in agg_list:
        _item["item_id"] = compute_item_id(
            _item["name"], _item["unit"], _item["supplier"], _item["unit_price_no_vat"]
        )

    pareto_info = compute_pareto_scope(agg_list, args.pareto_budget_pct, args.pareto_min_sum)
    pareto_pct_lbl = int(round(args.pareto_budget_pct * 100))

    if args.export_market_queue:
        q_path = export_market_queue(agg_list, pareto_info, vat_rate, args.export_market_queue, audit_date=args.audit_date)
        print(f"Exported market-search queue ({len(agg_list)} items, Pareto={pareto_info['pareto_count']}): {q_path}")

    # 3.5. Post-registry market coverage reconciliation & blocking gate (runs AFTER agg_list is built!)
    market_recon = reconcile_market_coverage(
        agg_list=agg_list,
        mj=mj_raw,
        market_scope=market_scope,
        pareto_info=pareto_info,
        minor_note=minor_note,
        strict_coverage=args.strict_coverage,
        strict_market=args.strict_market,
    )
    m_sum = market_recon["summary"]
    m_errs = market_recon["errors"]
    m_warns = market_recon["warnings"]
    m_missing = market_recon["missing_in_scope"]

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

    # 4. Evaluate 11-point audit (8-point checklist + 421/pr)
    def eval_audit(kac, lsr_codes, lsr_name, lsr_price):
        issues, recs = [], []
        crit, warn = False, False
        if not kac or "kac_file" not in kac:
            return {
                "kac_ref": "Нет в КАЦ", "doc_file": "Нет КАЦ",
                "ch1": "Нет данных (нет КАЦ)", "ch2": "Нет данных (нет КАЦ)", "ch3": "Нет данных (нет КАЦ)",
                "ch4": "Нет данных (нет КАЦ)", "ch5": "Нет данных (нет КАЦ)", "ch6": "Нет (нет КАЦ)",
                "ch7": "Нет данных (нет КАЦ)", "ch8": "Нет данных (нет КАЦ)",
                "ch9": "Нет (нет КАЦ)", "ch10": "Нет (нет КАЦ)", "ch11": "Нет (шифр не привязан к КАЦ)",
                "status": "❌ Критическая ошибка",
                "issues": "[КАЦ] Позиция отсутствует в таблицах КАЦ (нет обосновывающего документа).",
                "recs": "[Сметчик] Включить позицию в таблицу КАЦ, приложить 3 КП от разных ИНН и присвоить шифр ТЦ по 421/пр."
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

        # ЧЛ-1: Вид документа
        m_dt = re.search(r"\[([^\[\]]+)\]", doc_file)
        raw_dtype = m_dt.group(1).split("№")[0].strip() if m_dt else ""
        if raw_dtype in ("КП", "Коммерческое предложение"):
            ch1 = "Да (КП)"
        elif raw_dtype == "Прейскурант":
            ch1 = "Да (Прейскурант)"
        elif raw_dtype == "Счет":
            ch1 = "Замечание (Счет - проверить оферту)"
            warn = True
            issues.append("[п.1 Вид документа] Приложен Счет вместо КП/прайс-листа.")
            recs.append("[Сметчик] Подтвердить статус счета-оферты либо запросить у поставщика КП.")
        else:
            ch1 = f"Замечание ({raw_dtype or 'вид не указан'})"
            warn = True
            issues.append("[п.1 Вид документа] Не определен вид обосновывающего документа.")
            recs.append("[Сметчик] Указать вид документа (КП / прейскурант) в ст. 32 КАЦ по п. 14 421/пр.")

        # ЧЛ-2: Заверение
        if not pdf_idx:
            ch2 = "Требует виз. проверки (PDF не индексированы)"
            warn = True
            recs.append("[Сметчик] Проиндексировать файлы КП (PDF) и проверить наличие подписи и печати.")
        elif not pdf_info["found"]:
            if pdf_matcher.has_bookmarkless_bundle(kac["pdf_file"]):
                target_lbl = kac["pdf_file"] or "сборнике PDF"
                ch2 = f"Требует виз. проверки (в {target_lbl} нет закладок)"
                warn = True
                issues.append(f"[п.1 Заверение] В {target_lbl} нет закладок для автосопоставления.")
                recs.append(f"[Сметчик] Проверить подпись и печать в {target_lbl} визуально.")
            else:
                ch2 = "Нет (документ не найден в PDF)"
                crit = True
                issues.append(f"[п.1 Заверение] Документ '{doc_file}' не найден в {kac['pdf_file'] or 'PDF'}.")
                recs.append("[Сметчик] Приложить скан подписанного КП в сборник или папку PDF.")
        elif pdf_info["blue_px_max"] >= 350:
            ch2 = f"Да (печать/подпись в PDF, {pdf_info['pages_str']})"
        elif raw_dtype == "Прейскурант":
            ch2 = f"Замечание (прайс-лист без печати, {pdf_info['pages_str']})"
            warn = True
            issues.append(f"[п.1 Заверение] Прейскурант ({pdf_info['pages_str']}) без печати (проверить URL и дату).")
            recs.append("[Сметчик] Проверить наличие URL-адреса и даты выгрузки на скриншоте прейскуранта.")
        elif pdf_info["is_scan_only"] or pdf_info.get("is_ocr"):
            scan_lbl = "ч/б скан, OCR" if pdf_info.get("is_ocr") else "ч/б скан"
            ch2 = f"Требует виз. проверки ({scan_lbl}, {pdf_info['pages_str']})"
            warn = True
            issues.append(f"[п.1 Заверение] Ч/б скан ({pdf_info['pages_str']}), требуется визуальная проверка.")
            recs.append("[Сметчик] Проверить наличие подписи и печати на ч/б скане визуально.")
        else:
            ch2 = f"Нет (в PDF без печати/подписи, {pdf_info['pages_str']})"
            crit = True
            issues.append(f"[п.1 Заверение] В PDF ({pdf_info['pages_str']}) не обнаружены печать и подпись.")
            recs.append("[Поставщик] Предоставить скан КП с подписью и печатью.")

        # ЧЛ-3: Дата <= 6 мес.
        dt_str = ""
        parts = kac["code"].split("_")
        if len(parts) > 4 and re.match(r"\d{2}\.\d{2}\.\d{4}", parts[4]):
            dt_str = parts[4]
        else:
            m_d = re.search(r"от\s+(\d{2}\.\d{2}\.\d{4})", doc_file)
            if m_d:
                dt_str = m_d.group(1)
        if dt_str:
            try:
                dt_obj = datetime.strptime(dt_str, "%d.%m.%Y")
                if dt_obj < six_months_ago:
                    ch3 = f"Нет (старше 6 мес.: {dt_str})"
                    crit = True
                    issues.append(f"[п.1 Срок действия] Документ от {dt_str} старше 6 мес.")
                    recs.append("[Поставщик] Обновить КП актуальной датой (не старше 6 мес.).")
                elif q_end_dt and dt_obj > q_end_dt:
                    ch3 = f"Да, но > {quarter_label} ({dt_str} без индексации)"
                    warn = True
                    issues.append(f"[п.1 Срок действия] Дата КП ({dt_str}) позже уровня цен сметы ({quarter_label}) без обратного индекса.")
                    recs.append(f"[Сметчик] Применить индекс фактической инфляции к {quarter_label} либо привести уровень цен.")
                else:
                    ch3 = f"Да ({dt_str})"
            except ValueError:
                ch3 = f"Ошибка даты ({dt_str} не существует)"
                crit = True
                issues.append(f"[п.1 Срок действия] Несуществующая дата '{dt_str}' в КАЦ.")
                recs.append("[Сметчик] Исправить дату документа в КАЦ и шифре ТЦ по фактическому КП.")
        else:
            ch3 = f"Замечание (дата: {kac['date_col'] or 'не указана'})"
            warn = True
            recs.append("[Сметчик] Указать дату составления документа в гр. 9 КАЦ и шифре ТЦ.")

        # ЧЛ-4: Текущая цена
        u_pd = kac["unit_pd"].lower().rstrip(".")
        u_doc = kac["unit_doc"].lower().rstrip(".")
        if u_pd != u_doc and kac["k_conv"] in (None, "", 0) and lsr_price > 10000:
            ch4 = f"Критично (аномальная цена {lsr_price:,.0f} руб./{kac['unit_pd']})"
            crit = True
            issues.append(f"[п.1/п.2 Цена] Аномальная цена {lsr_price:,.2f} руб./{kac['unit_pd']} при несовпадении ед. изм.")
            recs.append("[Сметчик] Сверить цену с КП PDF и ввести корректную цену за ед. ПД / коэффициент пересчета в гр. 11.")
        elif pdf_info["found"] and pdf_info["has_fx"]:
            ch4 = "Замечание (упомянута валюта в КП)"
            warn = True
            issues.append("[п.1 Уровень цен] В тексте КП упомянута иностранная валюта.")
            recs.append("[Сметчик] Проверить фиксацию цены в рублях на дату КП.")
        else:
            ch4 = "Да (текущая, руб.)"

        # ЧЛ-5: Соответствие проекту и ед. изм.
        if u_pd != u_doc:
            if kac["k_conv"] in (None, "", 0):
                ch5 = f"Нет (ПД '{kac['unit_pd']}' != док '{kac['unit_doc']}', нет коэф.)"
                crit = True
                issues.append(f"[п.2 Ед. изм.] Несовпадение ед. изм. ПД ('{kac['unit_pd']}') и КП ('{kac['unit_doc']}') без коэффициента.")
                recs.append("[Сметчик] Заполнить гр. 11 КАЦ (коэффициент пересчета) и пересчитать сметную цену.")
            else:
                ch5 = f"Да (пересчет '{kac['unit_doc']}'->'{kac['unit_pd']}', к={kac['k_conv']})"
        else:
            ch5 = "Да"

        # ЧЛ-6: Реквизиты поставщика
        missing = []
        if not kac["supplier"]: missing.append("наименование")
        if not kac["inn"]: missing.append("ИНН")
        if not kac["kpp"] and len(kac["inn"]) == 10: missing.append("КПП")
        if not kac["site"]: missing.append("сайт в КАЦ")
        if pdf_info["found"] and pdf_info["has_text"] and not pdf_info["has_fio"]:
            missing.append("ФИО в PDF")
        elif pdf_info["found"] and pdf_info["is_scan_only"]:
            missing.append("ФИО (скан)")
        if not missing:
            ch6 = "Да (ИНН, КПП, наим., сайт, контакты)"
        else:
            ch6 = "Неполные: нет " + ", ".join(missing)
            warn = True
            issues.append(f"[п.1 Реквизиты] Не заполнены/не считаны: {', '.join(missing)}.")
            if any(k in missing for k in ("наименование", "ИНН", "КПП", "сайт в КАЦ")):
                recs.append("[Сметчик] Дополнить в КАЦ недостающие реквизиты поставщика (наим./ИНН/КПП/сайт).")
            if "ФИО в PDF" in missing:
                recs.append("[Поставщик] Указать ФИО и должность подписанта в КП.")
            elif "ФИО (скан)" in missing:
                recs.append("[Сметчик] Проверить ФИО и должность подписанта на скане КП визуально.")

        # ЧЛ-7: Регион поставщика
        city = kac["city"]
        is_local = any(tok in city.lower() for tok in local_tokens)
        if is_local:
            ch7 = f"Да ({city})"
        elif city:
            ch7 = f"Нет ({city} != {region_label})"
            warn = True
            issues.append(f"[п.3 Регион] Склад поставщика вне региона строительства ({city}).")
            recs.append(f"[Сметчик] Проверить обоснование выбора поставщика вне региона строительства ({city}).")
        else:
            ch7 = "Нет (город не указан)"
            crit = True
            issues.append("[п.3 Регион] Не указан город склада поставщика.")
            recs.append("[Сметчик] Указать населенный пункт склада в гр. 26 КАЦ.")

        # ЧЛ-8: Допзатраты
        if not is_local and kac["deliv_rub"] == 0:
            if pdf_info["found"] and pdf_info["has_delivery_incl"]:
                ch8 = f"Да (НДС {vat_pct_label}%, ЗСР {kac['zsr_pct']:g}%; доставка включена по КП)"
            else:
                ch8 = f"Нет (НДС {vat_pct_label}%, ЗСР {kac['zsr_pct']:g}%, но доставка = 0 для {city})"
                crit = True
                issues.append(f"[п.3 Допзатраты] Для иногороднего поставщика ({city}) доставка в КАЦ = 0 руб.")
                recs.append("[Сметчик] Учесть доставку в гр. 13-14 КАЦ либо подтвердить включение в цену КП.")
        else:
            if pdf_info["found"] and pdf_info["has_delivery_incl"]:
                ch8 = f"Да (НДС {vat_pct_label}%, ЗСР {kac['zsr_pct']:g}%; доставка включена по КП)"
            else:
                ch8 = f"Частично (НДС {vat_pct_label}%, ЗСР {kac['zsr_pct']:g}%; доставка/шефмонтаж = 0)"
                warn = True
                issues.append("[п.3 Допзатраты] Доставка и шефмонтаж в КАЦ = 0 руб. (подтвердить включение).")
                recs.append("[Сметчик] Подтвердить включение доставки/шефмонтажа в цену КП либо учесть в гр. 13-14 КАЦ.")

        # 421/пр-9: Кол-во КП >= 3 разных ИНН
        grp = kac_groups.get(kac["group_key"], [])
        n_off = len(grp)
        n_uniq = len({x["inn"] for x in grp if x["inn"]})
        if n_off >= 3 and n_uniq >= 3:
            ch9 = f"Да ({n_off} КП от {n_uniq} разных ИНН)"
        elif n_off >= 3 and n_uniq < 3:
            ch9 = f"Нет (дубль ИНН: {n_off} КП, но только {n_uniq} уникальных ИНН)"
            crit = True
            issues.append(f"[п.2 Кол-во КП] В группе {kac_ref} дублируется ИНН ({n_uniq} из {n_off}).")
            recs.append("[Сметчик] Заменить дублирующиеся предложения на КП от независимых поставщиков (разные ИНН).")
        elif kac["status_code"] == 1:
            ch9 = f"Замечание ({n_off} КП от производителя - нужно письмо об уникальности)"
            warn = True
            issues.append(f"[п.2 Кол-во КП] {n_off} КП от производителя вместо 3 (требуется письмо об отсутствии аналогов).")
            recs.append("[Проектировщик] Приложить письмо об уникальности/отсутствии аналогов либо дополнить КАЦ до 3 КП.")
        else:
            ch9 = f"Нет ({n_off} КП от поставщика < 3)"
            crit = True
            issues.append(f"[п.2 Кол-во КП] Представлено {n_off} КП от поставщика вместо 3 по п. 14 421/пр.")
            recs.append("[Сметчик] Дополнить КАЦ до 3 предложений от разных поставщиков.")

        # 421/пр-10: Мин. цена и очистка НДС
        valid_p = [x["smet_price"] for x in grp if x["smet_price"] is not None]
        min_p = min(valid_p) if valid_p else kac["smet_price"]
        abad = []
        if kac["smet_price"] is not None and min_p is not None and kac["smet_price"] > min_p + 0.01:
            abad.append(f"выбрана не мин. цена ({kac['smet_price']:.2f} > {min_p:.2f})")
        if kac["p_vat"] and kac["p_novat_doc"]:
            if abs(kac["p_vat"] / vat_mult - kac["p_novat_doc"]) > max(0.05, kac["p_novat_doc"] * 0.001):
                abad.append(f"ошибка очистки от НДС {vat_pct_label}%")
        if kac["p_unit"] is not None and kac["smet_price"] is not None:
            if abs((kac["p_unit"] + kac["deliv_rub"] + kac["zsr_rub"] + kac["extra_rub"]) - kac["smet_price"]) > 0.05:
                abad.append("расхождение сметной цены")
        if not abad:
            ch10 = f"Да (мин. цена, НДС {vat_pct_label}% очищен, арифметика верна)"
        else:
            ch10 = "Нет (" + "; ".join(abad) + ")"
            crit = True
            issues.append(f"[п.3 Арифметика] {'; '.join(abad)}.")
            recs.append("[Сметчик] Исправить расчет в КАЦ или приложить обоснование выбора цены.")

        # 421/пр-11: Кодирование ТЦ
        if kac["code"] in lsr_codes:
            ch11 = "Да (шифр ТЦ по 421/пр, совпадает с ЛСР)"
        else:
            kac_dt = kac["code"].split("_")[4] if len(kac["code"].split("_")) > 4 else ""
            lsr_dts = [lc.split("_")[4] for lc in lsr_codes if len(lc.split("_")) > 4]
            typo_dt = next((d for d in lsr_dts if kac_dt and d != kac_dt and d[:6] == kac_dt[:6]), None)
            if typo_dt:
                ch11 = f"Замечание (в ЛСР опечатка даты {typo_dt} вместо {kac_dt})"
                issues.append(f"[п.3 Кодирование] В шифре ЛСР опечатка даты {typo_dt} вместо {kac_dt}.")
            else:
                ch11 = f"Замечание (шифр в ЛСР не совпадает с КАЦ: {kac['code']})"
                issues.append(f"[п.3 Кодирование] Шифр ТЦ в ЛСР отличается от КАЦ ({kac['code']}).")
            warn = True
            recs.append("[Сметчик] Синхронизировать шифр ТЦ в ЛСР с актуальным шифром в КАЦ.")

        status = "❌ Критическая ошибка" if crit else ("⚠️ Требует уточнения" if warn else "✅ Принято")
        recs_u = list(dict.fromkeys(recs))
        return {
            "kac_ref": kac_ref, "doc_file": doc_file,
            "ch1": ch1, "ch2": ch2, "ch3": ch3, "ch4": ch4, "ch5": ch5, "ch6": ch6,
            "ch7": ch7, "ch8": ch8, "ch9": ch9, "ch10": ch10, "ch11": ch11,
            "status": status,
            "issues": " ".join(issues) if issues else "Несоответствий не выявлено",
            "recs": " ".join(recs_u) if recs_u else "Исправления не требуются",
        }

    ch_stats = {f"ch{i}": Counter() for i in range(1, 12)}
    overall_stats = Counter()
    used_docs = {}
    doc_statuses = defaultdict(set)

    for idx, item in enumerate(agg_list, 1):
        au = eval_audit(item["kac"], item["codes"], item["name"], item["unit_price_no_vat"])
        item["au"] = au
        overall_stats[au["status"]] += 1
        for i in range(1, 12):
            v = au[f"ch{i}"]
            b = "Да" if (v == "Да" or v.startswith("Да (")) else ("Критично/Нет" if v.startswith(("Нет", "Критично", "Ошибка")) else "Замечание/Проверка")
            ch_stats[f"ch{i}"][b] += 1
        if item["kac"] and "kac_file" in item["kac"] and item["kac"]["doc_file"]:
            df = item["kac"]["doc_file"]
            doc_statuses[df].add(au["status"])
            pinfo = get_pdf_info(
                item["kac"]["pdf_file"],
                df,
                supplier=item["kac"]["supplier"],
                inn=item["kac"]["inn"],
                doc_date=item["kac"]["date_col"],
                code=item["kac"]["code"],
            )
            matched_pdf = pinfo.get("matched_pdf") or item["kac"]["pdf_file"] or "Не найден"
            dk = (matched_pdf, df)
            if dk not in used_docs:
                used_docs[dk] = {"supplier": item["supplier"], "city": item["kac"]["city"],
                                 "count": 0, "sum_no_vat": 0.0, "info": pinfo}
            used_docs[dk]["count"] += 1
            used_docs[dk]["sum_no_vat"] += item["total_no_vat"]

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
        if s.startswith("✅") or s == "Да" or s.startswith("Да ("):
            return fl_green, (f_green if bold else f_green_r)
        if s.startswith("❌") or s.startswith(("Нет", "Критично", "Ошибка")):
            return fl_red, (f_red if bold else f_red_r)
        return fl_yellow, (f_yellow if bold else f_yellow_r)

    def set_row_h(ws, r, widths, min_h=25, max_h=170):
        ml = 1
        for ci, w in widths.items():
            v = ws.cell(r, ci).value
            if v is None:
                continue
            s = str(v)
            if s.startswith("="):
                continue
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
    ws1["J3"] = f"=SUBTOTAL(9,J6:J{last1})"
    ws1["K3"] = f"=SUBTOTAL(9,K6:K{last1})"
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
            c = ws1.cell(r, ci, val)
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
            elif 18 <= ci <= 29:
                fl, fn = ch_style(val, bold=(ci == 29))
                c.fill, c.font = fl, fn
                c.alignment = Alignment(horizontal="center" if ci == 29 else "left", vertical="top", wrap_text=True)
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
    if market_scope == "none":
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
    ws1.auto_filter.ref = f"A5:AF{last1}"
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
    ws2["E2"] = f"=SUBTOTAL(9,E4:E{last2})"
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
            c = ws2.cell(r, ci, val); c.border = b_cell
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
    ws2.auto_filter.ref = f"A3:H{last2}"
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
    ws3["L2"] = f"=SUBTOTAL(9,L4:L{last3})"
    ws3["M2"] = f"=SUBTOTAL(9,M4:M{last3})"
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
            c = ws3.cell(r, ci, val); c.fill, c.border = z, b_cell
            c.font = f_bold if ci in (12, 13) else f_data
            if ci in (1, 2, 4, 5, 8): c.alignment = Alignment(horizontal="center", vertical="top")
            elif ci == 9: c.number_format = "#,##0.###"; c.alignment = Alignment(horizontal="right", vertical="top")
            elif ci in (10, 11, 12, 13): c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="top")
            else: c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        set_row_h(ws3, r, widths3, min_h=24, max_h=130)

    ws3.freeze_panes = "A4"
    ws3.auto_filter.ref = f"A3:O{last3}"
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
        c5 = ws4.cell(idx, 5, f"=(B{idx}+C{idx})/(B{idx}+C{idx}+D{idx})")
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
    s_end = s_start + len(sec_sorted) - 1
    r_tot = s_end + 1
    for i, (sec, dt) in enumerate(sec_sorted):
        r = s_start + i
        ws4.row_dimensions[r].height = 28
        z = fl_zebra if r % 2 == 0 else fl_none
        for ci, val in enumerate([sec, dt["rows"], round(dt["sum"], 2), f"=ROUND(C{r}*{vat_mult}, 2)", f"=C{r}/$C${r_tot}"], 1):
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
    tb = m_sum["total_budget"] or 1.0
    comp_rows = [
        ("Всего уникальных позиций в реестре", m_sum["total_items"], m_sum["total_budget"], 1.0, scope_desc, fl_none, f_bold),
        (f"В выбранном охвате ({market_scope})", m_sum["scope_items"], m_sum["scope_budget"], m_sum["scope_budget"] / tb,
         "Подлежат обязательной документированной проверке" if market_scope != "none" else "Отключено пользователем", fl_none, f_data),
    ]
    if market_scope != "none":
        comp_rows.extend([
            ("🟢 Проверено (>= 3 независимых поставщиков)", sc_cnt.get("verified", 0), sc_sum.get("verified", 0.0), sc_sum.get("verified", 0.0) / tb,
             f"Зел: {mkt_cnt['green']} | Желт: {mkt_cnt['yellow']} | Красн: {mkt_cnt['red']}", fl_green, f_green),
            ("🟡 Частично проверено (1–2 поставщика)", sc_cnt.get("partial", 0), sc_sum.get("partial", 0.0), sc_sum.get("partial", 0.0) / tb,
             "Без цветовой заливки H/I/L (< 3 поставщиков)", fl_yellow, f_yellow),
            ("🟠 Цена по запросу (подтверждено URL)", sc_cnt.get("on_request", 0), sc_sum.get("on_request", 0.0), sc_sum.get("on_request", 0.0) / tb,
             "Индивидуальное/проектное оборудование", fl_yellow, f_yellow),
            ("🔴 Цена не найдена (поиск зафиксирован)", sc_cnt.get("not_found", 0), sc_sum.get("not_found", 0.0), sc_sum.get("not_found", 0.0) / tb,
             "Зафиксированы запросы и результаты поиска", fl_red, f_red),
            ("⚪ Поиск не выполнен (осталось обработать)", sc_cnt.get("not_searched", 0), sc_sum.get("not_searched", 0.0), sc_sum.get("not_searched", 0.0) / tb,
             "Блокирует выпуск отчёта при --strict-coverage" if sc_cnt.get("not_searched", 0) else "Пропусков нет",
             fl_red if sc_cnt.get("not_searched", 0) else fl_green, f_red if sc_cnt.get("not_searched", 0) else f_green),
        ])
        if market_scope == "pareto":
            comp_rows.append((
                "➖ Вне отсечки Парето (мелкие комплектующие)",
                sc_cnt.get("outside_pareto", 0), sc_sum.get("outside_pareto", 0.0), sc_sum.get("outside_pareto", 0.0) / tb,
                f"Ниже порога {pareto_pct_lbl}% бюджета / <{min_sum_k} тыс. руб.", fl_none, f_data,
            ))
        rel_lbl = "✅ Разрешён (охват 100%)" if m_sum["release_allowed"] else f"❌ Неполный охват (осталось {m_sum['remaining_in_scope']} поз.)"
        rel_fl = fl_green if m_sum["release_allowed"] else fl_red
        rel_fn = f_green if m_sum["release_allowed"] else f_red
        comp_rows.append((
            f"ИТОГО охват поиска: {m_sum['documented_in_scope']}/{m_sum['scope_items']} ({m_sum['coverage_pct']:.2f}%)",
            m_sum["documented_in_scope"], m_sum["scope_budget"], m_sum["coverage_pct"] / 100.0,
            rel_lbl, rel_fl, rel_fn,
        ))
    else:
        comp_rows.append((
            "Выпуск итогового отчёта (только 421/пр + PDF)",
            m_sum["total_items"], m_sum["total_budget"], 1.0,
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

    # Notes on duplicates & unused KACs
    nr = lr + 6
    unused_kac = sorted(set(kac_files_seen) - used_kac_files)
    notes = []
    if excluded_dups:
        notes.append("Исключены дубли ЛСР (взяты актуальные версии): " + "; ".join(f"{fn} ({old} -> {new})" for fn, old, new in excluded_dups))
    if unused_kac:
        notes.append("КАЦ без смет ЛСР (объемы отсутствуют): " + ", ".join(unused_kac))
    for i, nt in enumerate(notes):
        ws4.merge_cells(f"A{nr+i}:E{nr+i}")
        c = ws4.cell(nr + i, 1, nt); c.font = f_sub; c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws4.row_dimensions[nr + i].height = 28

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
    for (_, doc_f), _ in docs_sorted:
        sts = doc_statuses.get(doc_f, set())
        if "❌ Критическая ошибка" in sts: pdf_st_cnt["red"] += 1
        elif "⚠️ Требует уточнения" in sts: pdf_st_cnt["yellow"] += 1
        else: pdf_st_cnt["green"] += 1

    ws5["A2"] = "ИТОГО"
    ws5.merge_cells("B2:E2")
    ws5["B2"] = f"Документов: {len(docs_sorted)} | ✅ Пройдено: {pdf_st_cnt['green']} | ⚠️ Есть замечания: {pdf_st_cnt['yellow']} | ❌ Критично: {pdf_st_cnt['red']}"
    ws5["F2"] = f"=SUBTOTAL(9,F4:F{last5})"
    ws5["G2"] = f"=SUBTOTAL(9,G4:G{last5})"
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
        sts = doc_statuses.get(doc_f, set())
        if "❌ Критическая ошибка" in sts:
            fl, fn_st, lbl = fl_red, f_red, "❌ Критично"
        elif "⚠️ Требует уточнения" in sts:
            fl, fn_st, lbl = fl_yellow, f_yellow, "⚠️ Есть замечания"
        else:
            fl, fn_st, lbl = fl_green, f_green, "✅ Пройдено"

        if not inf["found"]:
            layer = "Не найден"
        elif inf["is_scan_only"]:
            layer = "Скан (без текста)"
        elif inf.get("is_ocr"):
            layer = "Скан (OCR)"
        elif inf.get("extractor"):
            layer = f"Текст ({inf['extractor']})"
        else:
            layer = "Текстовый PDF"
        fio_s = "-" if not inf["found"] or inf["is_scan_only"] else ("Да" if inf["has_fio"] else "Нет")
        deliv_s = "-" if not inf["found"] or inf["is_scan_only"] else ("Включена" if inf["has_delivery_incl"] else ("Самовывоз" if inf["has_pickup"] else "Не указана"))
        vals = [idx, pdf_f, doc_f, d["supplier"], d["city"], d["count"], round(d["sum_no_vat"], 2),
                inf["pages_str"], layer, inf["blue_px_max"], fio_s, deliv_s, lbl]
        for ci, val in enumerate(vals, 1):
            c = ws5.cell(r, ci, val); c.fill, c.border = fl, b_cell
            c.font = fn_st if ci == 13 else (f_bold if ci == 7 else f_data)
            if ci == 7: c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right", vertical="top")
            elif ci in (6, 10): c.number_format = "#,##0"; c.alignment = Alignment(horizontal="center", vertical="top")
            elif ci in (1, 8, 9, 11, 12, 13): c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else: c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        set_row_h(ws5, r, widths5, min_h=25, max_h=95)

    ws5.freeze_panes = "A4"
    ws5.auto_filter.ref = f"A3:M{last5}"
    setup_print(ws5, "1:3", zoom=95)

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    wb.save(args.out)
    print(f"Saved 5-sheet 11pt KAC Audit Workbook: {args.out}")
    print(f"LSRs: {len(lsr_files)} (excluded dups: {len(excluded_dups)}) | Raw TC: {len(raw_rows)} | Unique: {len(agg_list)} | VAT: {vat_pct_label}%")
    print("Audit status:", dict(overall_stats))
    sc_out = m_sum["status_counts"]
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
