#!/usr/bin/env python3
"""Automated test suite for kac-audit skill:
- Script syntax & skill structure/reference links
- PDF pipeline (cascade, Docling fallback, OCR, Windows compatibility)
- 3-tier PdfMatcher & name-agnostic PDF/KAC matching
- Market JSON validator (>=3 unique supplier domains, anti-slop, --strict-market)
- Actor-tagged audit recommendations ([Сметчик] / [Поставщик] / [Проектировщик]) & 5-sheet Excel e2e
"""
from __future__ import annotations

import ast
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import openpyxl

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import build_kac_audit_workbook as bkw
import extract_pdfs
import pdf_pipeline


def test_syntax_and_skill_structure():
    """Verify Python syntax and compact SKILL.md with valid reference/script links."""
    for name in ("pdf_pipeline.py", "extract_pdfs.py", "build_kac_audit_workbook.py"):
        path = SCRIPTS_DIR / name
        ast.parse(path.read_text(encoding="utf-8"), filename=str(path))

    skill_md = SKILL_ROOT / "SKILL.md"
    content = skill_md.read_text(encoding="utf-8")
    lines = content.splitlines()
    assert len(lines) <= 120, f"SKILL.md should stay concise (<=120 lines), got {len(lines)}"
    assert len(content) < 7500, f"SKILL.md should stay lean (<7500 chars), got {len(content)}"
    assert len(content.encode("utf-8")) < 12000, "SKILL.md should stay under 12 KB UTF-8"

    # Verify all relative markdown links in SKILL.md resolve to existing files
    for rel in re.findall(r"\]\(\./([^)#]+)\)", content):
        target = SKILL_ROOT / rel
        assert target.exists(), f"Broken link in SKILL.md: ./{rel}"

    # Verify required reference files and reporting-standards sections exist
    for ref in (
        "references/pdf-extraction.md",
        "references/checklist-421pr.md",
        "references/excel-design-spec.md",
        "references/reporting-standards.md",
    ):
        assert (SKILL_ROOT / ref).exists(), f"Missing reference file: {ref}"

    rep_std = (SKILL_ROOT / "references/reporting-standards.md").read_text(encoding="utf-8")
    for required_section in ("Бан-лист", "Было → Стало", "Quick Check", "Quality Gate", "40/50"):
        assert required_section in rep_std, f"Missing '{required_section}' in reporting-standards.md"


def test_pdf_pipeline_core_and_windows():
    """Verify text cleanup, broken encoding detection, per-page cascade, Docling fallback & Windows config."""
    raw = "Коммер-\nческое\u200b пред\u202eложение № 123\r\nДиректор Иванов И.И."
    cleaned = pdf_pipeline.clean_page_text(raw)
    assert "Коммерческое" in cleaned
    assert cleaned.endswith("Директор Иванов И.И.")
    sanitized, removed = pdf_pipeline.sanitize_extracted_text(cleaned)
    assert removed == 2 and "\u200b" not in sanitized and "\u202e" not in sanitized

    assert pdf_pipeline.has_broken_encoding("(cid:1)(cid:2)(cid:3) 100 руб")
    assert not pdf_pipeline.has_broken_encoding("ООО Ромашка ИНН 7801234567 КП № 45 от 01.09.2026")
    placeholders = "<!-- image -->\n\n<!-- image -->\n\n<!-- image -->"
    assert pdf_pipeline.visible_text_len(placeholders) == 0
    assert not pdf_pipeline.is_usable_page_text(placeholders)

    # Windows & Linux dependency groups must never suggest macOS ocrmac or brew
    win_groups = pdf_pipeline.build_dependency_groups("win32")
    win_mods = [m for g in win_groups for m, _ in g["modules"]]
    win_hints = " ".join(h for g in win_groups for _, _, h in g["system"])
    assert "ocrmac" not in win_mods and "easyocr" in win_mods
    assert "brew" not in win_hints and "winget" in win_hints

    lin_groups = pdf_pipeline.build_dependency_groups("linux")
    lin_mods = [m for g in lin_groups for m, _ in g["modules"]]
    assert "ocrmac" not in lin_mods and "easyocr" in lin_mods

    # Per-page cascade mock: pdftotext -> pypdf -> pdfminer -> OCR
    class FakePage:
        def __init__(self, text):
            self._text = text
            self.images = []

        def extract_text(self):
            return self._text

    class FakeReader:
        def __init__(self, _path):
            self.outline = []
            self.pages = [
                FakePage("pypdf page 1 text"),
                FakePage("ООО Поставщик 2, ИНН 7812345678, КП № 22, доставка включена, Директор Петров П.П."),
                FakePage(""),
                FakePage(""),
            ]

    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, "КП_Тест.pdf")
        Path(pdf_path).write_bytes(b"%PDF-1.4\n%%EOF\n")
        ocr_tmp = tempfile.TemporaryDirectory()
        ocr_pdf = os.path.join(ocr_tmp.name, "КП_Тест.pdf")
        Path(ocr_pdf).write_bytes(b"%PDF-1.4\n%%EOF\n")
        md_dir = os.path.join(tmp, "md")

        def fake_pdftotext(p, _n):
            if p == ocr_pdf:
                return ["o1", "o2", "o3", "Скан КП № 44 от 10.09.2026 ООО Скан Директор Сидоров С.С."]
            return [
                "КП № 11 от 01.09.2026 ООО Альфа ИНН 7801112233 Доставка включена Директор Иванов И.И.",
                "(cid:10)(cid:11)(cid:12)(cid:13) битая кириллица",
                "",
                "",
            ]

        fake_pypdf = SimpleNamespace(PdfReader=FakeReader)
        with mock.patch.dict(sys.modules, {"pypdf": fake_pypdf}), \
             mock.patch.object(extract_pdfs, "python_module_available", side_effect=lambda m: m in {"pypdf", "pdfminer"}), \
             mock.patch.object(extract_pdfs, "find_system_binary", side_effect=lambda b: f"/usr/bin/{b}" if b in {"pdftotext", "ocrmypdf"} else None), \
             mock.patch.object(extract_pdfs, "inspect_pdf", return_value={"engine": "pdf-inspector", "pdf_type": "mixed", "confidence": 0.9, "pages_needing_ocr": [4], "pages_with_tables": [1], "has_encoding_issues": False}), \
             mock.patch.object(extract_pdfs, "extract_pages_pdftotext", side_effect=fake_pdftotext), \
             mock.patch.object(extract_pdfs, "extract_pages_pdfminer_batch", return_value={2: "КП № 33 от 05.09.2026 ООО Гамма самовывоз Инженер Козлов К.К.", 3: ""}), \
             mock.patch.object(extract_pdfs, "ocr_pdf_with_ocrmypdf", return_value=(ocr_pdf, ocr_tmp)), \
             mock.patch.object(extract_pdfs, "count_pdf_images", return_value=4):
            info = extract_pdfs.index_single_pdf(
                pdf_path, mode="text", enable_ocr=True, ocr_lang="rus+eng",
                use_inspector=True, max_chars=20000, export_md_dir=md_dir,
            )

        assert [p["extraction_method"] for p in info["pages"]] == [
            "pdftotext", "pypdf", "pdfminer", "ocrmypdf+pdftotext"
        ]
        assert info["ocr_pages"] == 1
        assert (Path(md_dir) / "КП_Тест.md").exists()


def test_pdf_matcher_and_homoglyphs():
    """Verify 3-tier PdfMatcher: individual PDFs, homoglyphs, subfolder disambiguation & cross-PDF."""
    pdf_idx = {
        "Раздел_ПД_№12_СМ2.1_КАЦ_СC.pdf": {  # Latin 'C' homoglyph!
            "filename": "Раздел_ПД_№12_СМ2.1_КАЦ_СC.pdf",
            "rel_path": "Раздел_ПД_№12_СМ2.1_КАЦ_СC.pdf",
            "num_pages": 25,
            "outline_count": 1,
            "outline": [{"title": "ООО Бета [КП № 77-А от 15.08.2026]", "page": 5, "depth": 0}],
            "pages": [
                {
                    "page": i, "text_len": 250 if i == 5 else 40,
                    "text": "ООО Бета ИНН 7801112233 КП № 77-А от 15.08.2026 Доставка включена Директор Иванов И.И." if i == 5 else "прочее",
                    "extraction_method": "pdftotext", "ocr_applied": False, "encoding_issue": False,
                    "img_count": 1, "small_imgs": 1, "full_page_scan": False, "blue_px": 1200 if i == 5 else 0,
                }
                for i in range(1, 26)
            ],
        },
        "АгроТехЦентр_11_08_2026.pdf": {
            "filename": "АгроТехЦентр_11_08_2026.pdf",
            "rel_path": "Отдельные/АгроТехЦентр_11_08_2026.pdf",
            "num_pages": 1,
            "outline_count": 0,
            "outline": [],
            "pages": [{
                "page": 1, "text_len": 200,
                "text": "ООО АгроТехЦентр ИНН 5261071855 от 11.08.2026 Доставка на объект включена Директор Сидоров С.С.",
                "extraction_method": "docling", "ocr_applied": False, "encoding_issue": False,
                "img_count": 1, "small_imgs": 1, "full_page_scan": False, "blue_px": 900,
            }],
        },
        "ЭОМ/Прайс_ИЭК_2026.pdf": {
            "filename": "Прайс_ИЭК_2026.pdf",
            "rel_path": "ЭОМ/Прайс_ИЭК_2026.pdf",
            "num_pages": 1, "outline_count": 0, "outline": [],
            "pages": [{"page": 1, "text_len": 150, "text": "Прейскурант ИЭК ЭОМ", "extraction_method": "pypdf",
                       "ocr_applied": False, "encoding_issue": False, "img_count": 0, "small_imgs": 0, "full_page_scan": False, "blue_px": 0}],
        },
        "СС/Прайс_ИЭК_2026.pdf": {
            "filename": "Прайс_ИЭК_2026.pdf",
            "rel_path": "СС/Прайс_ИЭК_2026.pdf",
            "num_pages": 1, "outline_count": 0, "outline": [],
            "pages": [{"page": 1, "text_len": 150, "text": "Прейскурант ИЭК СС", "extraction_method": "pypdf",
                       "ocr_applied": False, "encoding_issue": False, "img_count": 0, "small_imgs": 0, "full_page_scan": False, "blue_px": 600}],
        },
    }

    assert bkw.detect_pdf_for_kac("КАЦ_СС.xlsx", pdf_idx) == "Раздел_ПД_№12_СМ2.1_КАЦ_СC.pdf"
    matcher = bkw.PdfMatcher(pdf_idx)

    r_ind = matcher.resolve("", "ООО АгроТехЦентр [КП № б/н от 11.08.2026]", supplier="ООО АгроТехЦентр", inn="5261071855")
    assert r_ind["found"] and r_ind["match_mode"] == "file" and r_ind["matched_pdf"] == "АгроТехЦентр_11_08_2026.pdf"
    assert r_ind["has_delivery_incl"] and r_ind["has_fio"]

    r_rel = matcher.resolve("", r"C:\Проект\СС\Прайс_ИЭК_2026.pdf")
    assert r_rel["found"] and r_rel["matched_pdf"] == "СС/Прайс_ИЭК_2026.pdf" and r_rel["blue_px_max"] == 600

    r_hom = matcher.resolve("", "КП № 77-A от 15.08.2026", supplier="ООО Бета")  # Latin A
    assert r_hom["found"] and r_hom["matched_pdf"] == "Раздел_ПД_№12_СМ2.1_КАЦ_СC.pdf"


def test_market_json_validator():
    """Verify domain extraction (>=3 unique domains, www deduplication, .рф) and anti-slop checks."""
    # 1. Valid 3 unique domains (URLs + bare + Cyrillic .рф)
    doms = bkw.extract_market_domains(
        "Средняя по 3 поставщикам: https://www.etm.ru/cat/1 (100), pulscen.ru (110), стд-петрович.рф (120)"
    )
    assert doms == ["etm.ru", "pulscen.ru", "стд-петрович.рф"], doms

    # 2. Same domain repeated 3 times (with/without www) must count as ONLY 1 unique domain!
    dup_doms = bkw.extract_market_domains(
        "https://pulscen.ru/a (100), https://www.pulscen.ru/b (105), pulscen.ru (110)"
    )
    assert dup_doms == ["pulscen.ru"], dup_doms

    # 3. Validate mixed market JSON
    mj = {
        "by_pos": {
            "1": {
                "avg_price_vat": 120.0,
                "note": "Средняя по 3 поставщикам (12.12.2026): https://etm.ru (115), https://vseinstrumenti.ru (120), https://rusklimat.ru (125).",
            },
            "2": {
                "avg_price_vat": 250.0,
                "note": "Цена представляется завышенной по данным открытых интернет-магазинов: https://etm.ru (240), https://www.etm.ru/2 (260).",
            },
            "3": {
                "avg_price_vat": 300.0,
                "note": "",
            },
        },
        "unverified_by_pos": {
            "4": "Не удалось найти достаточно информации, требуется дополнительный анализ.",
            "5": "Не проверено: найдена 1 из 3 открытых цен (проектная комплектация).",
        },
        "bespoke_rules": [
            {"supplier": "ООО ВЕЗА", "note": "Не проверено: ВЕЗА — цена по запросу на https://veza.ru (0 из 3 открытых цен)."},
            {"supplier": "ООО Пустой", "note": ""},
        ],
    }

    rep = bkw.validate_market_json(mj)
    assert rep["checked_priced"] == 3
    assert rep["valid_priced"] == 1
    err_codes = {(e["location"], e["code"]) for e in rep["errors"]}
    assert ("by_pos[2]", "insufficient_sources") in err_codes
    assert ("by_pos[3]", "empty_note") in err_codes

    warn_locs = {w["location"] for w in rep["warnings"]}
    assert "by_pos[2]" in warn_locs
    assert "unverified_by_pos[4]" in warn_locs
    assert "unverified_by_pos[5]" not in warn_locs
    assert "bespoke_rules[1]" in warn_locs
    assert "bespoke_rules[0]" not in warn_locs


def _build_fixture_project(tmp: str):
    """Build multi-position LSR + KAC + PDF index covering all 3 actor roles & ✅/⚠️/❌ statuses."""
    lsr_dir = os.path.join(tmp, "lsr")
    kac_dir = os.path.join(tmp, "kac", "sub_eom")
    os.makedirs(lsr_dir)
    os.makedirs(kac_dir)

    wb_l = openpyxl.Workbook()
    ws_l = wb_l.active
    ws_l.cell(5, 1, "ЛОКАЛЬНЫЙ СМЕТНЫЙ РАСЧЕТ № 02-01-01")
    ws_l.cell(16, 1, "Объект: Тест")
    ws_l.cell(18, 1, "Основание")
    ws_l.cell(18, 2, "0024-ПД-ЭОМ")

    lsr_items = [
        # 1. Fully clean -> ✅ Принято
        ("1", "ТЦ_20.1.01.01_78_7801112233_15.08.2026_02_1.1", "Кабель ВВГнг(А)-LS 3х2,5", "м", 100, 100.0, 10000.0),
        # 2. Manufacturer with only 1 offer (status_code=1) -> ⚠️ [Проектировщик]
        ("2", "ТЦ_20.1.01.02_78_7804445566_15.08.2026_01_2.1", "Щит автоматики ША-01", "шт", 2, 50000.0, 100000.0),
        # 3. Textual PDF without stamp/signature + expired date -> ❌ [Поставщик]
        ("3", "ТЦ_20.1.01.03_78_7807778899_01.01.2025_02_3.1", "Светильник светодиодный IP65", "шт", 50, 1500.0, 75000.0),
        # 4. Missing from KAC completely -> ❌ [Сметчик]
        ("4", "ТЦ_20.1.01.04_78_7809990000_15.08.2026_02_99.1", "Лоток перфорированный 100х50", "м", 200, 300.0, 60000.0),
    ]
    for row_i, (pnum, code, name, unit, qty, up, tot) in enumerate(lsr_items, 42):
        ws_l.cell(row_i, 1, pnum)
        ws_l.cell(row_i, 2, code)
        ws_l.cell(row_i, 3, name)
        ws_l.cell(row_i, 8, unit)
        ws_l.cell(row_i, 11, qty)
        ws_l.cell(row_i, 14, up)
        ws_l.cell(row_i, 16, tot)
    wb_l.save(os.path.join(lsr_dir, "ЛСР_ЭОМ.xlsx"))

    wb_k = openpyxl.Workbook()
    ws_k = wb_k.active
    ws_k.cell(8, 27, "3 кв. 2026 г.")
    kac_rows = [
        # Pos 1: 3 offers, 3 unique INNs, clean
        ("1.1", "ТЦ_20.1.01.01_78_7801112233_15.08.2026_02_1.1", "Кабель ВВГнг(А)-LS 3х2,5", "м", "м", 122.0, 100.0, "ООО АльфаКабель", "7801112233", "780101001", "https://alfa.ru", "г. Санкт-Петербург", 2, "ООО АльфаКабель [КП № 501 от 15.08.2026].pdf"),
        ("1.2", "ТЦ_20.1.01.01_78_7802223344_16.08.2026_02_1.2", "Кабель ВВГнг(А)-LS 3х2,5", "м", "м", 134.2, 110.0, "ООО БетаКабель", "7802223344", "780201001", "https://beta.ru", "г. Санкт-Петербург", 2, "КП_Бета.pdf"),
        ("1.3", "ТЦ_20.1.01.01_78_7803334455_17.08.2026_02_1.3", "Кабель ВВГнг(А)-LS 3х2,5", "м", "м", 146.4, 120.0, "ООО ГаммаКабель", "7803334455", "780301001", "https://gamma.ru", "г. Санкт-Петербург", 2, "КП_Гамма.pdf"),
        # Pos 2: 1 offer from manufacturer (status_code=1) -> ⚠️ [Проектировщик]
        ("2.1", "ТЦ_20.1.01.02_78_7804445566_15.08.2026_01_2.1", "Щит автоматики ША-01", "шт", "шт", 61000.0, 50000.0, "ООО ЗаводАвтоматики", "7804445566", "780401001", "https://zavod.ru", "г. Санкт-Петербург", 1, "ООО ЗаводАвтоматики [КП № 602 от 15.08.2026].pdf"),
        # Pos 3: 3 offers, but KP PDF has NO blue stamp and date > 6 months old -> ❌ [Поставщик]
        ("3.1", "ТЦ_20.1.01.03_78_7807778899_01.01.2025_02_3.1", "Светильник светодиодный IP65", "шт", "шт", 1830.0, 1500.0, "ООО СветТорг", "7807778899", "780701001", "https://svet.ru", "г. Санкт-Петербург", 2, "ООО СветТорг [КП № 703 от 01.01.2025].pdf"),
        ("3.2", "ТЦ_20.1.01.03_78_7807778801_01.08.2026_02_3.2", "Светильник светодиодный IP65", "шт", "шт", 1952.0, 1600.0, "ООО Свет2", "7807778801", "780701002", "https://svet2.ru", "г. Санкт-Петербург", 2, "КП_Свет2.pdf"),
        ("3.3", "ТЦ_20.1.01.03_78_7807778802_01.08.2026_02_3.3", "Светильник светодиодный IP65", "шт", "шт", 2074.0, 1700.0, "ООО Свет3", "7807778802", "780701003", "https://svet3.ru", "г. Санкт-Петербург", 2, "КП_Свет3.pdf"),
    ]
    for idx, (num, code, name, upd, udoc, pvat, pnovat, sup, inn, kpp, site, city, st_code, docf) in enumerate(kac_rows, 15):
        ws_k.cell(idx, 1, num)
        ws_k.cell(idx, 2, code)
        ws_k.cell(idx, 3, name)
        ws_k.cell(idx, 4, name)
        ws_k.cell(idx, 5, upd)
        ws_k.cell(idx, 6, udoc)
        ws_k.cell(idx, 7, pvat)
        ws_k.cell(idx, 8, pnovat)
        ws_k.cell(idx, 9, "15.08.2026")
        ws_k.cell(idx, 12, pnovat)
        ws_k.cell(idx, 14, 0.0)
        ws_k.cell(idx, 15, 0.0)
        ws_k.cell(idx, 16, 0.0)
        ws_k.cell(idx, 19, 0.0)
        ws_k.cell(idx, 20, pnovat)
        ws_k.cell(idx, 21, sup)
        ws_k.cell(idx, 23, kpp)
        ws_k.cell(idx, 24, inn)
        ws_k.cell(idx, 25, site)
        ws_k.cell(idx, 26, city)
        ws_k.cell(idx, 27, st_code)
        ws_k.cell(idx, 32, docf)
    wb_k.save(os.path.join(kac_dir, "Конъюнктурный_анализ_ЭОМ.xlsx"))

    pdf_idx = {
        "АльфаКабель_501_15_08_2026.pdf": {
            "filename": "АльфаКабель_501_15_08_2026.pdf", "rel_path": "АльфаКабель_501_15_08_2026.pdf",
            "num_pages": 1, "outline_count": 0, "outline": [],
            "pages": [{"page": 1, "text_len": 200, "text": "ООО АльфаКабель ИНН 7801112233 Предложение № 501 от 15.08.2026 Доставка включена Директор Иванов И.И.",
                       "extraction_method": "pdftotext", "ocr_applied": False, "encoding_issue": False, "img_count": 1, "small_imgs": 1, "full_page_scan": False, "blue_px": 1500}],
        },
        "ЗаводАвтоматики_602_15_08_2026.pdf": {
            "filename": "ЗаводАвтоматики_602_15_08_2026.pdf", "rel_path": "ЗаводАвтоматики_602_15_08_2026.pdf",
            "num_pages": 1, "outline_count": 0, "outline": [],
            "pages": [{"page": 1, "text_len": 200, "text": "ООО ЗаводАвтоматики ИНН 7804445566 КП № 602 от 15.08.2026 Доставка включена Директор Петров П.П.",
                       "extraction_method": "pdftotext", "ocr_applied": False, "encoding_issue": False, "img_count": 1, "small_imgs": 1, "full_page_scan": False, "blue_px": 1400}],
        },
        "СветТорг_703_01_01_2025.pdf": {
            "filename": "СветТорг_703_01_01_2025.pdf", "rel_path": "СветТорг_703_01_01_2025.pdf",
            "num_pages": 1, "outline_count": 0, "outline": [],
            "pages": [{"page": 1, "text_len": 200, "text": "ООО СветТорг ИНН 7807778899 КП № 703 от 01.01.2025 Доставка включена",
                       "extraction_method": "pdftotext", "ocr_applied": False, "encoding_issue": False, "img_count": 0, "small_imgs": 0, "full_page_scan": False, "blue_px": 0}],
        },
    }
    idx_file = os.path.join(tmp, "pdf_index.json")
    Path(idx_file).write_text(json.dumps(pdf_idx, ensure_ascii=False), encoding="utf-8")
    return lsr_dir, os.path.join(tmp, "kac"), idx_file


def test_e2e_strict_market_and_actor_tags():
    """Verify --strict-market gating, non-strict warning mode, and actor tags on all ⚠️/❌ recommendations."""
    with tempfile.TemporaryDirectory() as tmp:
        lsr_dir, kac_dir, idx_file = _build_fixture_project(tmp)

        # 1. Invalid market JSON (<3 unique domains) MUST fail under --strict-market (exit code 2)
        bad_market = os.path.join(tmp, "bad_market.json")
        Path(bad_market).write_text(json.dumps({
            "by_pos": {
                "4": {"avg_price_vat": 120.0, "note": "Только 2 сайта: https://etm.ru (115), https://pulscen.ru (125)"}
            }
        }, ensure_ascii=False), encoding="utf-8")
        out_bad = os.path.join(tmp, "should_not_exist.xlsx")
        res_strict_fail = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", bad_market, "--strict-market",
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_bad,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_strict_fail.returncode == 2, f"Expected exit code 2, got {res_strict_fail.returncode}: {res_strict_fail.stderr}"
        assert "[market-validator]" in res_strict_fail.stderr
        assert not os.path.exists(out_bad), "--strict-market must abort before writing workbook"

        # 2. Same invalid market JSON WITHOUT --strict-market warns to stderr and succeeds
        out_warn = os.path.join(tmp, "warn_out.xlsx")
        res_warn = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", bad_market,
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_warn,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_warn.returncode == 0, res_warn.stderr
        assert "[market-validator]" in res_warn.stderr
        assert os.path.exists(out_warn)

        # 3. Valid market JSON (>=3 unique domains) + --strict-market -> exit 0 + verify actor tags & Excel colors
        good_market = os.path.join(tmp, "good_market.json")
        Path(good_market).write_text(json.dumps({
            "by_pos": {
                "4": {
                    "avg_price_vat": 120.0,
                    "note": "Средняя по 3 поставщикам (12.12.2026): https://etm.ru (115), https://vseinstrumenti.ru (120), https://rusklimat.ru (125).",
                },
            },
            "unverified_by_pos": {
                "1": "Не проверено: индивидуальная сборка щита (открытых цен: 0 из 3).",
            },
        }, ensure_ascii=False), encoding="utf-8")
        out_good = os.path.join(tmp, "good_out.xlsx")
        res_ok = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", good_market, "--strict-market",
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_good,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_ok.returncode == 0, f"STDERR:\n{res_ok.stderr}\nSTDOUT:\n{res_ok.stdout}"
        assert res_ok.stderr.strip() == "", f"Expected zero warnings for valid market JSON, got: {res_ok.stderr}"
        assert "Market JSON validation: 1/1 priced entries >=3 domains | errors=0, warnings=0" in res_ok.stdout

        wb = openpyxl.load_workbook(out_good)
        assert len(wb.sheetnames) == 5
        ws1 = wb["Сводная по КП"]
        ws2 = wb["Аудит КАЦ (421пр)"]

        # Sorted descending by total_no_vat:
        # Row 6 (pos 1): Щит 100k -> ⚠️ [Проектировщик]
        # Row 7 (pos 2): Светильник 75k -> ❌ [Поставщик]
        # Row 8 (pos 3): Лоток 60k -> ❌ [Сметчик] (Нет в КАЦ)
        # Row 9 (pos 4): Кабель 10k -> ✅ Принято (market green on H, I, L only!)
        statuses_by_name = {}
        recs_by_name = {}
        for r in range(4, 8):
            nm = ws2.cell(r, 4).value
            st = ws2.cell(r, 6).value
            rec = ws2.cell(r, 8).value
            statuses_by_name[nm] = st
            recs_by_name[nm] = rec
            if st == "✅ Принято":
                assert rec == "Исправления не требуются", f"Clean row should not request fixes: {rec}"
            else:
                assert rec != "Исправления не требуются", f"Flagged row ({st}) must have concrete action!"
                assert any(tag in rec for tag in ("[Сметчик]", "[Поставщик]", "[Проектировщик]")), (
                    f"Missing actor tag in rec: {rec}"
                )

        assert statuses_by_name["Щит автоматики ША-01"] == "⚠️ Требует уточнения"
        assert "[Проектировщик]" in recs_by_name["Щит автоматики ША-01"]

        assert statuses_by_name["Светильник светодиодный IP65"] == "❌ Критическая ошибка"
        assert "[Поставщик]" in recs_by_name["Светильник светодиодный IP65"]

        assert statuses_by_name["Лоток перфорированный 100х50"] == "❌ Критическая ошибка"
        assert "[Сметчик]" in recs_by_name["Лоток перфорированный 100х50"]

        assert statuses_by_name["Кабель ВВГнг(А)-LS 3х2,5"] == "✅ Принято"

        # Verify cell-level market fill ONLY on H(8), I(9), L(12) for pos 4 (row 9), and NO fill on B(2), J(10), N(14)
        def _rgb(cell):
            return (cell.fill.fgColor.rgb or "")[-6:] if (cell.fill and cell.fill.fill_type == "solid" and cell.fill.fgColor) else "NONE"

        assert _rgb(ws1.cell(9, 8)) == "E2EFDA"
        assert _rgb(ws1.cell(9, 9)) == "E2EFDA"
        assert _rgb(ws1.cell(9, 12)) == "E2EFDA"
        assert _rgb(ws1.cell(9, 2)) == "NONE"
        assert _rgb(ws1.cell(9, 10)) == "NONE"
        assert _rgb(ws1.cell(9, 14)) == "NONE"


if __name__ == "__main__":
    test_syntax_and_skill_structure()
    test_pdf_pipeline_core_and_windows()
    test_pdf_matcher_and_homoglyphs()
    test_market_json_validator()
    test_e2e_strict_market_and_actor_tags()
    print("ALL KAC-AUDIT TESTS PASSED (5/5 suites)")
