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
import io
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
from PIL import Image, ImageDraw

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import build_kac_audit_workbook as bkw
import extract_pdfs
import market_validator as mv
import pdf_pipeline


def test_syntax_and_skill_structure():
    """Verify Python syntax and compact SKILL.md with valid reference/script links."""
    for name in ("pdf_pipeline.py", "extract_pdfs.py", "market_validator.py", "build_kac_audit_workbook.py"):
        path = SCRIPTS_DIR / name
        ast.parse(path.read_text(encoding="utf-8"), filename=str(path))

    skill_md = SKILL_ROOT / "SKILL.md"
    content = skill_md.read_text(encoding="utf-8")
    lines = content.splitlines()
    assert len(lines) <= 125, f"SKILL.md should stay concise (<=125 lines), got {len(lines)}"
    assert len(content) < 8500, f"SKILL.md should stay lean (<8500 chars), got {len(content)}"
    assert len(content.encode("utf-8")) < 14000, "SKILL.md should stay under 14 KB UTF-8"
    for kw in ("Шаг 3.5", "--market-scope pareto", "--market-scope all", "--market-scope none", "--strict-coverage", "--export-market-queue"):
        assert kw in content, f"Missing '{kw}' in SKILL.md"

    # Verify all relative markdown links in SKILL.md resolve to existing files
    for rel in re.findall(r"\]\(\./([^)#]+)\)", content):
        target = SKILL_ROOT / rel
        assert target.exists(), f"Broken link in SKILL.md: ./{rel}"

    # Verify required reference files and reporting-standards sections exist
    for ref in (
        "references/pdf-extraction.md",
        "references/checklist-421pr.md",
        "references/market-verification.md",
        "references/excel-design-spec.md",
        "references/reporting-standards.md",
    ):
        assert (SKILL_ROOT / ref).exists(), f"Missing reference file: {ref}"

    rep_std = (SKILL_ROOT / "references/reporting-standards.md").read_text(encoding="utf-8")
    for required_section in ("Бан-лист", "Было → Стало", "Контроль полноты", "Quick Check", "Quality Gate", "40/50"):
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


def test_pareto_scope_math():
    """Verify Pareto cutoff takes max(80% budget count, >=50k RUB count)."""
    # Case A: >=50k covers MORE items (3) than 80% budget (1 item = 850k out of 1M)
    items_a = [
        {"total_no_vat": 850_000.0},
        {"total_no_vat": 70_000.0},
        {"total_no_vat": 60_000.0},
        {"total_no_vat": 15_000.0},
        {"total_no_vat": 5_000.0},
    ]
    p_a = bkw.compute_pareto_scope(items_a, budget_pct=0.80, min_sum_no_vat=50_000.0)
    assert p_a["by_budget_count"] == 1
    assert p_a["by_threshold_count"] == 3
    assert p_a["pareto_count"] == 3
    assert p_a["minor_count"] == 2
    assert round(p_a["pareto_pct"], 1) == 98.0

    # Case B: 80% budget covers MORE items (4) than >=50k (0 items >= 50k)
    items_b = [{"total_no_vat": 20_000.0} for _ in range(5)]
    p_b = bkw.compute_pareto_scope(items_b, budget_pct=0.80, min_sum_no_vat=50_000.0)
    assert p_b["by_threshold_count"] == 0
    assert p_b["by_budget_count"] == 4
    assert p_b["pareto_count"] == 4
    assert p_b["minor_count"] == 1

    # Case C: empty list
    p_c = bkw.compute_pareto_scope([])
    assert p_c["pareto_count"] == 0 and p_c["total_count"] == 0


def test_structured_v2_reconciliation_and_edge_cases():
    """Test post-registry reconciliation, structured offers[], programmatic mean, mass-rule ban, and 520/521 gate."""
    # Build synthetic 4-item registry matching reviewer's experiment
    agg4 = [
        {"name": "Щит ША-01", "unit": "шт", "supplier": "ООО Завод", "unit_price_no_vat": 50000.0, "total_no_vat": 100000.0},
        {"name": "Светильник IP65", "unit": "шт", "supplier": "ООО Свет", "unit_price_no_vat": 1500.0, "total_no_vat": 75000.0},
        {"name": "Лоток 100х50", "unit": "м", "supplier": "ООО Лоток", "unit_price_no_vat": 300.0, "total_no_vat": 60000.0},
        {"name": "Кабель 3х2,5", "unit": "м", "supplier": "ООО Кабель", "unit_price_no_vat": 100.0, "total_no_vat": 10000.0},
    ]
    for it in agg4:
        it["item_id"] = mv.compute_item_id(it["name"], it["unit"], it["supplier"], it["unit_price_no_vat"])
    pareto4 = mv.compute_pareto_scope(agg4)
    assert pareto4["pareto_count"] == 3

    def _mk_offers(unit, prices=(110.0, 120.0, 130.0)):
        domains = ["https://etm.ru/p/1", "https://vseinstrumenti.ru/p/2", "https://rs24.ru/p/3"]
        sups = ["ЭТМ", "ВсеИнструменты", "Русский Свет"]
        return [
            {"supplier": s, "url": u, "price_vat": p, "unit": unit, "checked_at": "2026-12-12"}
            for s, u, p in zip(sups, domains, prices)
        ]

    # Case 1: 0 of 4 checked -> MUST block in both 'all' and 'pareto' under --strict-coverage
    r0 = mv.reconcile_market_coverage(agg4, {}, "all", pareto4, strict_coverage=True)
    assert r0["summary"]["release_allowed"] is False
    assert r0["summary"]["remaining_in_scope"] == 4
    assert r0["summary"]["coverage_pct"] == 0.0

    # Case 2: 1 of 4 checked -> MUST block
    mj_1 = {"items": [{"item_id": agg4[3]["item_id"], "status": "verified", "offers": _mk_offers("м")}]}
    r1 = mv.reconcile_market_coverage(agg4, mj_1, "all", pareto4, strict_coverage=True)
    assert r1["summary"]["release_allowed"] is False
    assert r1["summary"]["documented_in_scope"] == 1
    assert r1["summary"]["remaining_in_scope"] == 3

    # Case 3: Position worth 100,000 RUB missed in PARETO mode -> MUST be ⚪ not_searched (NEVER minor <50k!) and block!
    mj_miss_100k = {
        "items": [
            {"item_id": agg4[1]["item_id"], "status": "verified", "offers": _mk_offers("шт", (1700.0, 1800.0, 1900.0))},
            {"item_id": agg4[2]["item_id"], "status": "not_found", "queries": ["Лоток 100х50 цена"], "checked_at": "2026-12-12", "note": "0 цен"},
        ]
    }
    r_miss = mv.reconcile_market_coverage(agg4, mj_miss_100k, "pareto", pareto4, strict_coverage=True)
    assert r_miss["summary"]["release_allowed"] is False
    assert r_miss["per_item"][1]["status"] == "not_searched"
    assert r_miss["per_item"][1]["status_label"] == "⚪ Поиск не выполнен"
    assert "мелкие" not in r_miss["per_item"][1]["note"].lower()
    assert r_miss["per_item"][4]["status"] == "outside_pareto"
    assert r_miss["per_item"][4]["status_label"] == "➖ Вне отсечки Парето"

    # Case 4: Programmatic average calculation overrides wrong manual avg_price_vat; unit mismatch & duplicate domains rejected
    mj_checks = {
        "items": [
            {
                "item_id": agg4[0]["item_id"],
                "status": "on_request",
                "evidence_url": "",  # MISSING -> unsubstantiated_on_request!
            },
            {
                "item_id": agg4[1]["item_id"],
                "status": "verified",
                "avg_price_vat": 99999.0,  # WRONG manual avg -> overridden with (1700+1800+1900)/3 = 1800.0!
                "offers": _mk_offers("шт", (1700.0, 1800.0, 1900.0)),
            },
            {
                "item_id": agg4[2]["item_id"],
                "status": "verified",
                "offers": [
                    {"supplier": "A", "url": "https://etm.ru/1", "price_vat": 300.0, "unit": "рул", "checked_at": "2026-12-12"},  # unit mismatch!
                    {"supplier": "B", "url": "https://www.etm.ru/2", "price_vat": 310.0, "unit": "м", "checked_at": "2026-12-12"},
                    {"supplier": "C", "url": "https://rs24.ru/3", "price_vat": 320.0, "unit": "м", "checked_at": "2026-12-12"},
                ],
            },
            {
                "item_id": agg4[3]["item_id"],
                "status": "not_found",
                "queries": [],  # MISSING -> unsubstantiated_not_found!
            },
        ],
        "bespoke_suppliers": ["ООО Завод"],  # FORBIDDEN under --strict-coverage!
    }
    r_chk = mv.reconcile_market_coverage(agg4, mj_checks, "all", pareto4, strict_coverage=True)
    err_codes = {e["code"] for e in r_chk["errors"]}
    assert "mass_rule_forbidden" in err_codes
    assert "unsubstantiated_on_request" in err_codes
    assert "offer_unit_mismatch" in err_codes
    assert "unsubstantiated_not_found" in err_codes
    assert r_chk["per_item"][2]["avg_price_vat"] == 1800.0  # computed programmatically, NOT 99999!
    assert any(w["code"] == "avg_price_overridden" for w in r_chk["warnings"])

    # Case 5: Duplicate & dangling entries detected
    mj_dup = {
        "items": [
            {"item_id": agg4[0]["item_id"], "status": "on_request", "evidence_url": "https://zavod.ru/sha01"},
            {"item_id": agg4[0]["item_id"], "status": "on_request", "evidence_url": "https://zavod.ru/sha01"},
            {"item_id": "deadbeef00", "status": "not_found", "queries": ["x"], "checked_at": "2026-12-12"},
        ]
    }
    r_dup = mv.reconcile_market_coverage(agg4, mj_dup, "all", pareto4, strict_coverage=True)
    dup_codes = {e["code"] for e in r_dup["errors"]}
    assert "duplicate_entry" in dup_codes and "dangling_entry" in dup_codes

    # Case 6: 521-item registry with 1 missed item (even costing 150 RUB) -> MUST block!
    agg521 = [
        {
            "name": f"Товар каталожный №{i}",
            "unit": "шт",
            "supplier": f"ООО Поставщик {i % 20}",
            "unit_price_no_vat": float(600 - i),
            "total_no_vat": float((600 - i) * 10),
        }
        for i in range(1, 522)
    ]
    for it in agg521:
        it["item_id"] = mv.compute_item_id(it["name"], it["unit"], it["supplier"], it["unit_price_no_vat"])
    pareto521 = mv.compute_pareto_scope(agg521)

    items_520 = []
    for idx, it in enumerate(agg521[:520], 1):
        if idx % 4 == 1:
            items_520.append({"item_id": it["item_id"], "status": "verified", "offers": _mk_offers("шт")})
        elif idx % 4 == 2:
            items_520.append({"item_id": it["item_id"], "status": "partial", "offers": _mk_offers("шт")[:2]})
        elif idx % 4 == 3:
            items_520.append({"item_id": it["item_id"], "status": "on_request", "evidence_url": f"https://vendor{idx}.ru/item"})
        else:
            items_520.append({"item_id": it["item_id"], "status": "not_found", "queries": [f"Товар {idx} цена"], "checked_at": "2026-12-12", "note": "нет в открытой продаже"})

    r_520 = mv.reconcile_market_coverage(agg521, {"items": items_520}, "all", pareto521, strict_coverage=True)
    assert r_520["summary"]["total_items"] == 521
    assert r_520["summary"]["documented_in_scope"] == 520
    assert r_520["summary"]["remaining_in_scope"] == 1
    assert round(r_520["summary"]["coverage_pct"], 2) == 99.81
    assert r_520["summary"]["release_allowed"] is False
    assert len(r_520["missing_in_scope"]) == 1 and r_520["missing_in_scope"][0]["pos"] == 521

    # Adding the 521st documented record unlocks 100.00% release!
    items_521 = items_520 + [{
        "item_id": agg521[520]["item_id"],
        "status": "not_found",
        "queries": ["Товар каталожный №521 цена"],
        "checked_at": "2026-12-12",
        "note": "0 открытых предложений",
    }]
    r_521 = mv.reconcile_market_coverage(agg521, {"items": items_521}, "all", pareto521, strict_coverage=True)
    assert r_521["summary"]["documented_in_scope"] == 521
    assert r_521["summary"]["remaining_in_scope"] == 0
    assert r_521["summary"]["coverage_pct"] == 100.0
    assert r_521["summary"]["release_allowed"] is True


def test_e2e_strict_coverage_queue_and_521_cli():
    """End-to-end CLI tests: --export-market-queue, --strict-coverage (pareto/all/none), Sheet 1/4 statuses, and 520/521 CLI block."""
    with tempfile.TemporaryDirectory() as tmp:
        lsr_dir, kac_dir, idx_file = _build_fixture_project(tmp)

        # 0. Step 3 initial run with --market-scope none + --export-market-queue
        queue_path = os.path.join(tmp, "market_queue.json")
        out_none = os.path.join(tmp, "none_out.xlsx")
        res_none = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-scope", "none", "--export-market-queue", queue_path,
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_none,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_none.returncode == 0, res_none.stderr
        assert "Market scope preview (for Step 4 choice):" in res_none.stdout
        assert "-> 3/4 pos (95.9% budget" in res_none.stdout
        assert os.path.exists(queue_path)

        queue = json.loads(Path(queue_path).read_text(encoding="utf-8"))
        assert len(queue["items"]) == 4
        assert [it["in_pareto"] for it in queue["items"]] == [True, True, True, False]
        q_ids = {it["pos"]: it["item_id"] for it in queue["items"]}

        wb_none = openpyxl.load_workbook(out_none)
        assert "без рыночной проверки" in wb_none["Сводная по КП"]["L3"].value
        assert wb_none["Сводная по КП"].cell(6, 15).value == "➖ Проверка отключена"

        # 1. --strict-coverage rejects legacy v1 format (without structured offers[])
        legacy_json = os.path.join(tmp, "legacy.json")
        Path(legacy_json).write_text(json.dumps({
            "by_pos": {
                "4": {"avg_price_vat": 120.0, "note": "https://etm.ru (115), https://vseinstrumenti.ru (120), https://rs24.ru (125)"}
            }
        }, ensure_ascii=False), encoding="utf-8")
        out_leg_fail = os.path.join(tmp, "leg_fail.xlsx")
        res_leg_fail = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", legacy_json, "--market-scope", "all", "--strict-coverage",
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_leg_fail,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_leg_fail.returncode == 2
        assert "ЗАБЛОКИРОВАН" in res_leg_fail.stderr
        assert not os.path.exists(out_leg_fail)

        # 2. Structured v2 Pareto JSON (covers all 3 Pareto items pos 1..3, omits minor pos 4)
        pareto_v2 = os.path.join(tmp, "pareto_v2.json")
        pareto_items = [
            {
                "item_id": q_ids[1], "pos": 1, "status": "on_request",
                "evidence_url": "https://zavod.ru/catalog/sha-01", "checked_at": "2026-12-12",
                "note": "Индивидуальная сборка по опросному листу.",
            },
            {
                "item_id": q_ids[2], "pos": 2, "status": "partial",
                "offers": [
                    {"supplier": "ЭТМ", "url": "https://etm.ru/cat/svet1", "price_vat": 1800.0, "unit": "шт", "checked_at": "2026-12-12"},
                    {"supplier": "Лунда", "url": "https://lunda.ru/cat/svet1", "price_vat": 1850.0, "unit": "шт", "checked_at": "2026-12-12"},
                ],
                "queries": ["Светильник светодиодный IP65 купить цена"],
            },
            {
                "item_id": q_ids[3], "pos": 3, "status": "not_found",
                "queries": ["Лоток перфорированный 100х50 цена с НДС"],
                "checked_at": "2026-12-12", "note": "0 открытых предложений на точную модификацию.",
            },
        ]
        Path(pareto_v2).write_text(json.dumps({"schema_version": 2, "items": pareto_items}, ensure_ascii=False), encoding="utf-8")

        # 2a. Passes under --market-scope pareto --strict-coverage!
        out_par = os.path.join(tmp, "par_ok.xlsx")
        res_par = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", pareto_v2, "--market-scope", "pareto", "--strict-coverage",
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_par,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_par.returncode == 0, res_par.stderr
        assert res_par.stderr.strip() == "", res_par.stderr
        assert "Coverage: 3/3 (100.00%) | Release: ✅ Разрешён" in res_par.stdout
        wb_par = openpyxl.load_workbook(out_par)
        assert wb_par["Сводная по КП"].cell(9, 15).value == "➖ Вне отсечки Парето"

        # 2b. Same JSON MUST FAIL under --market-scope all --strict-coverage (pos 4 missing!)
        out_all_fail = os.path.join(tmp, "all_fail.xlsx")
        res_all_fail = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", pareto_v2, "--market-scope", "all", "--strict-coverage",
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_all_fail,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_all_fail.returncode == 2
        assert "Осталось обработать: 1" in res_all_fail.stderr
        assert q_ids[4] in res_all_fail.stderr
        assert not os.path.exists(out_all_fail)

        # 3. Complete 100% v2 JSON (all 4 statuses: on_request, partial, not_found, verified!) -> exit 0!
        full_v2 = os.path.join(tmp, "full_v2.json")
        full_items = pareto_items + [{
            "item_id": q_ids[4], "pos": 4, "status": "verified",
            "offers": [
                {"supplier": "ЭТМ", "url": "https://etm.ru/cat/vvg", "price_vat": 115.0, "unit": "м", "checked_at": "2026-12-12"},
                {"supplier": "ВсеИнструменты", "url": "https://vseinstrumenti.ru/cat/vvg", "price_vat": 120.0, "unit": "м", "checked_at": "2026-12-12"},
                {"supplier": "Русский Свет", "url": "https://rs24.ru/cat/vvg", "price_vat": 125.0, "unit": "м", "checked_at": "2026-12-12"},
            ],
        }]
        Path(full_v2).write_text(json.dumps({"schema_version": 2, "items": full_items}, ensure_ascii=False), encoding="utf-8")
        out_full = os.path.join(tmp, "full_ok.xlsx")
        res_ok = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--market-json", full_v2, "--market-scope", "all", "--strict-coverage",
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out_full,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_ok.returncode == 0, f"STDERR:\n{res_ok.stderr}\nSTDOUT:\n{res_ok.stdout}"
        assert res_ok.stderr.strip() == "", res_ok.stderr
        assert "Coverage: 4/4 (100.00%) | Release: ✅ Разрешён" in res_ok.stdout

        wb = openpyxl.load_workbook(out_full)
        assert len(wb.sheetnames) == 5
        ws1 = wb["Сводная по КП"]
        ws2 = wb["Аудит КАЦ (421пр)"]
        ws4 = wb["Сводка по чек-листу"]

        # Verify Sheet 1 market statuses (col O = 15) and programmatic mean (col L = 12)
        assert ws1.cell(6, 15).value == "🟠 Цена по запросу"
        assert ws1.cell(7, 15).value == "🟡 Частично проверено"
        assert ws1.cell(8, 15).value == "🔴 Цена не найдена"
        assert ws1.cell(9, 15).value == "🟢 Проверено"
        assert ws1.cell(9, 12).value == 120.0  # programmatic mean of (115, 120, 125)
        assert ws1.cell(7, 12).value is None   # partial MUST NOT populate L or color H/I/L

        def _rgb(cell):
            return (cell.fill.fgColor.rgb or "")[-6:] if (cell.fill and cell.fill.fill_type == "solid" and cell.fill.fgColor) else "NONE"

        # Verified row 9 -> green on H(8), I(9), L(12) ONLY
        assert _rgb(ws1.cell(9, 8)) == "E2EFDA"
        assert _rgb(ws1.cell(9, 9)) == "E2EFDA"
        assert _rgb(ws1.cell(9, 12)) == "E2EFDA"
        assert _rgb(ws1.cell(9, 2)) == "NONE"
        assert _rgb(ws1.cell(9, 10)) == "NONE"
        assert _rgb(ws1.cell(9, 14)) == "NONE"
        # Partial row 7 -> NO fill on H, I, L
        assert _rgb(ws1.cell(7, 8)) == "NONE"
        assert _rgb(ws1.cell(7, 9)) == "NONE"
        assert _rgb(ws1.cell(7, 12)) == "NONE"

        # Verify Sheet 4 contains Market Completeness Control table
        ws4_texts = [ws4.cell(r, 1).value for r in range(1, ws4.max_row + 1) if ws4.cell(r, 1).value]
        assert any("Контроль полноты рыночной проверки" in str(t) for t in ws4_texts)
        assert any("🟢 Проверено" in str(t) for t in ws4_texts)
        assert any("ИТОГО охват поиска: 4/4 (100.00%)" in str(t) for t in ws4_texts)

        # Verify actor tags on Sheet 2
        for r in range(4, 8):
            st = ws2.cell(r, 6).value
            rec = ws2.cell(r, 8).value
            if st == "✅ Принято":
                assert rec == "Исправления не требуются"
            else:
                assert rec != "Исправления не требуются"
                assert any(tag in rec for tag in ("[Сметчик]", "[Поставщик]", "[Проектировщик]"))

        # 4. E2E CLI scale test: 521-position LSR -> 520/521 BLOCKED (exit 2), 521/521 PASSED (exit 0)!
        lsr521_dir = os.path.join(tmp, "lsr521")
        kac521_dir = os.path.join(tmp, "kac521")
        os.makedirs(lsr521_dir)
        os.makedirs(kac521_dir)
        wb_l521 = openpyxl.Workbook()
        ws_l521 = wb_l521.active
        ws_l521.cell(5, 1, "ЛОКАЛЬНЫЙ СМЕТНЫЙ РАСЧЕТ № 01-01-01")
        ws_l521.cell(16, 1, "Объект: 521")
        ws_l521.cell(18, 1, "Основание")
        ws_l521.cell(18, 2, "0024-ПД-ОВ")
        for i in range(1, 522):
            row_i = 41 + i
            ws_l521.cell(row_i, 1, str(i))
            ws_l521.cell(row_i, 2, f"ТЦ_20.1.01.01_78_7801112233_15.08.2026_02_{i}.1")
            ws_l521.cell(row_i, 3, f"Позиция сметы №{i}")
            ws_l521.cell(row_i, 8, "шт")
            ws_l521.cell(row_i, 11, 1)
            ws_l521.cell(row_i, 14, float(600 - i))
            ws_l521.cell(row_i, 16, float(600 - i))
        wb_l521.save(os.path.join(lsr521_dir, "ЛСР_521.xlsx"))

        q521_path = os.path.join(tmp, "q521.json")
        out_q521 = os.path.join(tmp, "out_q521.xlsx")
        res_q521 = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr521_dir, "--kac-dir", kac521_dir,
                "--market-scope", "none", "--export-market-queue", q521_path,
                "--audit-date", "2026-12-12", "--out", out_q521,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_q521.returncode == 0, res_q521.stderr
        q521 = json.loads(Path(q521_path).read_text(encoding="utf-8"))
        assert len(q521["items"]) == 521

        recs_520 = [
            {"item_id": it["item_id"], "pos": it["pos"], "status": "not_found", "queries": [f"поз {it['pos']} цена"], "checked_at": "2026-12-12", "note": "0 цен"}
            for it in q521["items"][:520]
        ]
        m520_path = os.path.join(tmp, "m520.json")
        Path(m520_path).write_text(json.dumps({"schema_version": 2, "items": recs_520}, ensure_ascii=False), encoding="utf-8")
        out_520_block = os.path.join(tmp, "should_block_520.xlsx")
        res_520 = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr521_dir, "--kac-dir", kac521_dir,
                "--market-json", m520_path, "--market-scope", "all", "--strict-coverage",
                "--audit-date", "2026-12-12", "--out", out_520_block,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_520.returncode == 2
        assert "Осталось обработать: 1" in res_520.stderr
        assert "99.81%" in res_520.stderr
        assert not os.path.exists(out_520_block)

        recs_521 = recs_520 + [{
            "item_id": q521["items"][520]["item_id"], "pos": 521,
            "status": "not_found", "queries": ["поз 521 цена"], "checked_at": "2026-12-12", "note": "0 цен",
        }]
        m521_path = os.path.join(tmp, "m521.json")
        Path(m521_path).write_text(json.dumps({"schema_version": 2, "items": recs_521}, ensure_ascii=False), encoding="utf-8")
        out_521_ok = os.path.join(tmp, "ok_521.xlsx")
        res_521 = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr521_dir, "--kac-dir", kac521_dir,
                "--market-json", m521_path, "--market-scope", "all", "--strict-coverage",
                "--audit-date", "2026-12-12", "--out", out_521_ok,
            ],
            capture_output=True, text=True, encoding="utf-8",
        )
        assert res_521.returncode == 0, res_521.stderr
        assert "Coverage: 521/521 (100.00%) | Release: ✅ Разрешён" in res_521.stdout
        assert os.path.exists(out_521_ok)


def test_market_validator_hardening_m01_m09():
    """Regression suite for M01-M09, W18, W27, W28 (base-domain eTLD+1, pack_qty, NaN/bool, future date, strict IDs)."""
    agg2 = [
        {"name": "Кабель ВВГнг(А)-LS 3х2,5", "unit": "м", "supplier": "ООО Альфа", "unit_price_no_vat": 100.0, "total_no_vat": 10000.0},
        {"name": "Кабель ВВГнг(А)-LS 3х2,5", "unit": "м", "supplier": "ООО Бета", "unit_price_no_vat": 200.0, "total_no_vat": 2000.0},
    ]
    for it in agg2:
        it["item_id"] = mv.compute_item_id(it["name"], it["unit"], it["supplier"], it["unit_price_no_vat"])
    p2 = mv.compute_pareto_scope(agg2)
    agg1 = [agg2[0]]
    p1 = mv.compute_pareto_scope(agg1)
    id1 = agg1[0]["item_id"]

    def _base_offers():
        return [
            {"supplier": "Тест 1", "url": "https://shop1.example/p/1", "price_vat": 110.0, "unit": "м", "checked_at": "2026-12-12"},
            {"supplier": "Тест 2", "url": "https://shop2.example/p/1", "price_vat": 120.0, "unit": "м", "checked_at": "2026-12-12"},
            {"supplier": "Тест 3", "url": "https://shop3.example/p/1", "price_vat": 130.0, "unit": "м", "checked_at": "2026-12-12"},
        ]

    # M01 / W27: by_name forbidden under strict_coverage
    r_m01 = mv.reconcile_market_coverage(
        agg2, {"by_name": {agg2[0]["name"]: {"status": "verified", "offers": _base_offers()}}},
        "all", p2, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_m01["summary"]["release_allowed"] is False
    assert any(e["code"] == "legacy_key_forbidden" and e["location"] == "by_name" for e in r_m01["errors"])

    # M02: Subdomains of one base domain & duplicate supplier name rejected
    sub_offers = [
        {"supplier": "ООО Единый магазин", "url": f"https://city{i}.shop.example/p/1", "price_vat": 110.0 + i * 10, "unit": "м", "checked_at": "2026-12-12"}
        for i in range(3)
    ]
    r_m02 = mv.reconcile_market_coverage(
        agg1, {"items": [{"item_id": id1, "status": "verified", "offers": sub_offers}]},
        "all", p1, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_m02["summary"]["release_allowed"] is False
    assert r_m02["per_item"][1]["avg_price_vat"] is None
    assert any(e["code"] == "duplicate_offer_domain" for e in r_m02["errors"])
    assert any(e["code"] == "duplicate_offer_supplier" for e in r_m02["errors"])
    assert mv.extract_base_domain("https://spb.store.spb.ru/item/1") == "store.spb.ru"

    # M03: Text-only unit_conversion_note rejected; numeric pack_qty converts programmatically
    o_text_only = _base_offers()
    o_text_only[0] = {"supplier": "Тест 1", "url": "https://shop1.example/p/1", "price_vat": 11000.0, "unit": "бухта", "unit_conversion_note": "100 м", "checked_at": "2026-12-12"}
    r_m03_bad = mv.reconcile_market_coverage(
        agg1, {"items": [{"item_id": id1, "status": "verified", "offers": o_text_only}]},
        "all", p1, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_m03_bad["summary"]["release_allowed"] is False
    assert any(e["code"] == "offer_unit_mismatch" for e in r_m03_bad["errors"])

    o_pack_qty = _base_offers()
    o_pack_qty[0] = {"supplier": "Тест 1", "url": "https://shop1.example/p/1", "price_vat": 11000.0, "unit": "бухта", "pack_qty": 100, "checked_at": "2026-12-12"}
    r_m03_ok = mv.reconcile_market_coverage(
        agg1, {"items": [{"item_id": id1, "status": "verified", "offers": o_pack_qty}]},
        "all", p1, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_m03_ok["summary"]["release_allowed"] is True
    assert r_m03_ok["per_item"][1]["avg_price_vat"] == 120.0  # (11000/100 + 120 + 130) / 3

    # M04 / M05 / M08: not_found requires ALL THREE (queries list, note/result, checked_at)
    for bad_nf in (
        {"item_id": id1, "status": "not_found", "queries": ["Кабель цена"], "note": "Цен нет"},  # M04 no date
        {"item_id": id1, "status": "not_found", "queries": ["Кабель цена"], "checked_at": "2026-12-12"},  # M05 no note
        {"item_id": id1, "status": "not_found", "queries": "строка вместо списка", "checked_at": "2026-12-12", "note": "Цен нет"},  # M08 string queries
    ):
        r_nf = mv.reconcile_market_coverage(agg1, {"items": [bad_nf]}, "all", p1, strict_coverage=True, audit_date="2026-12-12")
        assert r_nf["summary"]["release_allowed"] is False, bad_nf
        assert r_nf["per_item"][1]["status"] == "not_searched"

    # M06: NaN, Inf, bool rejected
    for bad_p in (float("nan"), float("inf"), True):
        o_badp = _base_offers()
        o_badp[0]["price_vat"] = bad_p
        r_m06 = mv.reconcile_market_coverage(agg1, {"items": [{"item_id": id1, "status": "verified", "offers": o_badp}]}, "all", p1, strict_coverage=True, audit_date="2026-12-12")
        assert r_m06["summary"]["release_allowed"] is False
        assert r_m06["per_item"][1]["avg_price_vat"] is None

    # M07: items[] without item_id (pos-only) or mismatched name/unit rejected
    r_m07 = mv.reconcile_market_coverage(
        agg1, {"items": [{"pos": 1, "name": "Другой товар", "status": "verified", "offers": _base_offers()}]},
        "all", p1, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_m07["summary"]["release_allowed"] is False
    assert any(e["code"] == "missing_item_id" for e in r_m07["errors"])

    # M09: future checked_at > audit_date rejected
    o_fut = _base_offers()
    o_fut[0]["checked_at"] = "2027-01-15"
    r_m09 = mv.reconcile_market_coverage(agg1, {"items": [{"item_id": id1, "status": "verified", "offers": o_fut}]}, "all", p1, strict_coverage=True, audit_date="2026-12-12")
    assert r_m09["summary"]["release_allowed"] is False
    assert any(e["code"] == "future_date" for e in r_m09["errors"])

    # W28: invalid legacy v1 record downgraded even when strict_coverage=False
    r_w28 = mv.reconcile_market_coverage(
        agg1, {"by_pos": {"1": {"avg_price_vat": 120.0, "note": "https://one.example/item"}}},
        "all", p1, strict_coverage=False, audit_date="2026-12-12",
    )
    assert r_w28["per_item"][1]["status"] == "partial"
    assert r_w28["per_item"][1]["avg_price_vat"] is None
    assert r_w28["summary"]["documented_in_scope"] == 0

    # W18: empty registry blocks under strict_coverage
    r_w18 = mv.reconcile_market_coverage([], {}, "all", mv.compute_pareto_scope([]), strict_coverage=True, audit_date="2026-12-12")
    assert r_w18["summary"]["empty_registry"] is True
    assert r_w18["summary"]["release_allowed"] is False


def test_pdf_matcher_and_stamp_hardening_p01_p05():
    """Regression suite for P01-P05: duplicate basename disambiguation, whole-token numbers, blue filter, code dates, 0-page PDF."""
    # P01: duplicate basenames disambiguated by INN/supplier regardless of dict order
    idx_dup = {
        "A/КП.pdf": {"num_pages": 1, "pages": [{"text": "Первая организация ИНН 1111111111"}]},
        "B/КП.pdf": {"num_pages": 1, "pages": [{"text": "Вторая организация ИНН 2222222222"}]},
    }
    r1 = bkw.PdfMatcher(idx_dup).resolve("", "КП.pdf", supplier="Вторая организация", inn="2222222222")
    r2 = bkw.PdfMatcher(dict(reversed(list(idx_dup.items())))).resolve("", "КП.pdf", supplier="Вторая организация", inn="2222222222")
    assert r1["matched_pdf"] == "B/КП.pdf" and r2["matched_pdf"] == "B/КП.pdf"

    # P02: whole-token number matching (123 must NOT match 91234 or foreign date/supplier)
    idx_tok = {
        "Сборник.pdf": {
            "num_pages": 1,
            "outline": [{"title": "Гамма [КП № 91234 от 11.07.2026]", "page": 1}],
            "pages": [{"text": "Гамма. Номер 91234, дата 11.07.2026.", "blue_px": 1000}],
        }
    }
    hit = bkw.PdfMatcher(idx_tok).resolve("Сборник.pdf", "Альфа [КП № 123 от 10.08.2026]", "Альфа", "1111111111")
    assert hit["found"] is False and hit["blue_px_max"] == 0

    # P03: small 20x20 solid blue square rejected; realistic blue stamp ring on white canvas detected
    buf_small = io.BytesIO()
    Image.new("RGB", (20, 20), color=(0, 0, 170)).save(buf_small, format="PNG")
    px_small, _ = extract_pdfs.detect_blue_stamp_or_sig(buf_small.getvalue())
    assert px_small == 0

    buf_stamp = io.BytesIO()
    img_s = Image.new("RGB", (140, 140), color=(255, 255, 255))
    draw = ImageDraw.Draw(img_s)
    draw.ellipse((15, 15, 125, 125), outline=(20, 40, 180), width=5)
    draw.ellipse((35, 35, 105, 105), outline=(20, 40, 180), width=3)
    img_s.save(buf_stamp, format="PNG")
    px_stamp, _ = extract_pdfs.detect_blue_stamp_or_sig(buf_stamp.getvalue())
    assert px_stamp >= 350

    # P04: date inside underscores of TC code
    assert bkw.extract_doc_date("", "", "ТЦ_20.1.01.01_78_7801112233_15.08.2026_02_1.1") == "15.08.2026"

    # P05: 0-page empty PDF
    r_empty = bkw.PdfMatcher({"КП.pdf": {"num_pages": 0, "pages": []}}).resolve("", "КП.pdf")
    assert r_empty["found"] is False and r_empty.get("empty_pdf") is True


def test_workbook_audit_hardening_w01_w28():
    """E2E regression suite for W01-W26 (arithmetic, formulas, row-order invariance, multi-sheet, regions, empty registry, unused KAC groups)."""
    def _run_case(mutate_fn, extra_args=None, audit_date="2026-12-12"):
        with tempfile.TemporaryDirectory() as tmp:
            lsr_dir, kac_dir, idx_file = _build_fixture_project(tmp)
            lpath = Path(lsr_dir) / "ЛСР_ЭОМ.xlsx"
            kpath = Path(kac_dir) / "sub_eom" / "Конъюнктурный_анализ_ЭОМ.xlsx"
            wb_l = openpyxl.load_workbook(lpath)
            wb_k = openpyxl.load_workbook(kpath)
            ws_l, ws_k = wb_l.active, wb_k.active
            ws_l.delete_rows(43, 3)
            ws_k.delete_rows(18, 4)
            pdf = json.loads(Path(idx_file).read_text(encoding="utf-8"))
            mutate_fn(wb_l, ws_l, wb_k, ws_k, kpath, pdf, tmp)
            wb_l.save(lpath)
            wb_k.save(kpath)
            Path(idx_file).write_text(json.dumps(pdf, ensure_ascii=False), encoding="utf-8")
            out = os.path.join(tmp, "out.xlsx")
            cmd = [
                sys.executable, "-B", str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--audit-date", audit_date, "--q-end", "2026-09-30", "--out", out,
                *(extra_args or ["--market-scope", "none"]),
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
            wb_out = openpyxl.load_workbook(out) if os.path.exists(out) else None
            return res, wb_out

    # W01: LSR arithmetic mismatch caught & totals consistent across sheets
    res, wb = _run_case(lambda wl, ls, wk, ka, kp, pdf, tmp: ls.__setitem__("P42", 90000))
    assert res.returncode == 0 and wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert wb["Аудит КАЦ (421пр)"]["E4"].value == 10000 and wb["Детализация по ЛСР"]["L4"].value == 10000

    # W02: LSR unit price != KAC smet_price
    def _w02(wl, ls, wk, ka, kp, pdf, tmp):
        ls["N42"], ls["P42"] = 500, 50000
    res, wb = _run_case(_w02)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert "цена ЛСР (500.00) != КАЦ (100.00)" in wb["Сводная по КП"]["AD6"].value

    # W03 + W04 + W05 + W06 + W08 + W09 + W10 + W11 + W12 + W13 + W14
    def _w04(wl, ls, wk, ka, kp, pdf, tmp):
        ka["D15"] = "Насос дренажный"
    _, wb = _run_case(_w04)
    assert wb["Сводная по КП"]["AC6"].value == "⚠️ Требует уточнения"

    def _w05(wl, ls, wk, ka, kp, pdf, tmp):
        ls["N42"] = "=50+50"
    _, wb = _run_case(_w05)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка" and "невычисленн" in wb["Сводная по КП"]["AD6"].value.lower()

    def _w06(wl, ls, wk, ka, kp, pdf, tmp):
        ka["I15"] = "01.01.2020"
    _, wb = _run_case(_w06)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка" and "01.01.2020" in wb["Сводная по КП"]["AD6"].value

    # W07 vs W25: row-order invariance when merging 2 LSR rows into 1 unique item
    def _merge_case(reverse_rows: bool):
        def _mut(wl, ls, wk, ka, kp, pdf, tmp):
            for c in range(1, 17):
                ls.cell(43, c).value = ls.cell(42, c).value
            ls["A43"] = "2"
            ls["B43"] = ls["B42"].value[:-3] + "7.1"
            for c in range(1, 33):
                ka.cell(18, c).value = ka.cell(15, c).value
            ka["A18"], ka["B18"], ka["Z18"], ka["AF18"] = "7.1", ls["B43"].value, None, "Неизвестный_файл.pdf"
            if reverse_rows:
                row42 = [ls.cell(42, c).value for c in range(1, 17)]
                for c in range(1, 17):
                    ls.cell(42, c).value = ls.cell(43, c).value
                    ls.cell(43, c).value = row42[c - 1]
        _, wb_m = _run_case(_mut)
        w1 = wb_m["Сводная по КП"]
        return (w1["AC6"].value, w1["AD6"].value, [w1.cell(6, c).value for c in range(18, 29)], wb_m["Проверка файлов КП (PDF)"].max_row - 3)

    w07_res = _merge_case(False)
    w25_res = _merge_case(True)
    assert w07_res == w25_res and w07_res[0] == "❌ Критическая ошибка" and w07_res[3] == 2

    # W08: local supplier with deliv_rub > 0 accepted cleanly
    def _w08(wl, ls, wk, ka, kp, pdf, tmp):
        ka["N15"], ka["T15"] = 5.0, 105.0
        ls["N42"], ls["P42"] = 105.0, 10500.0
    _, wb = _run_case(_w08)
    assert wb["Сводная по КП"]["AC6"].value == "✅ Принято"

    # W10: position without FIO flagged
    def _w10(wl, ls, wk, ka, kp, pdf, tmp):
        p = next(iter(pdf.values()))["pages"][0]
        p["text"] = "КП № 501 от 15.08.2026. Доставка включена. Должность: менеджер."
        p["text_len"] = len(p["text"])
    _, wb = _run_case(_w10)
    assert "нет ФИО" in wb["Сводная по КП"].cell(6, 23).value

    # W11: malformed code ТЦ_
    def _w11(wl, ls, wk, ka, kp, pdf, tmp):
        ka["B15"] = ls["B42"] = "ТЦ_"
    _, wb = _run_case(_w11)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка" and "ТЦ_" in wb["Сводная по КП"].cell(6, 28).value

    # W12 & W13: Pushkino MO != Pushkin SPb; region mismatch counted as yellow warn on Sheet 4
    def _w12(wl, ls, wk, ka, kp, pdf, tmp):
        ka["Z15"] = "г. Пушкино, Московская область"
    _, wb = _run_case(_w12)
    assert wb["Сводная по КП"]["AC6"].value == "⚠️ Требует уточнения"
    assert [wb["Сводка по чек-листу"].cell(10, c).value for c in (2, 3, 4)] == [0, 1, 0]

    # W14: exactly 6 calendar months (12.03.2026 at 2026-09-12) accepted
    def _w14(wl, ls, wk, ka, kp, pdf, tmp):
        ka["B15"] = ls["B42"] = ka["B15"].value.replace("15.08.2026", "12.03.2026")
        ka["I15"] = "12.03.2026"
        ka["AF15"] = ka["AF15"].value.replace("15.08.2026", "12.03.2026")
        k0 = next(iter(pdf))
        k1 = k0.replace("15_08_2026", "12_03_2026")
        pdf[k1] = pdf.pop(k0)
        pdf[k1]["filename"] = pdf[k1]["rel_path"] = k1
        pdf[k1]["pages"][0]["text"] = pdf[k1]["pages"][0]["text"].replace("15.08.2026", "12.03.2026")
    _, wb = _run_case(_w14, audit_date="2026-09-12")
    assert wb["Сводная по КП"]["AC6"].value == "✅ Принято"

    # W15 / W16 / W17: multi-sheet LSR, row 35 TC row, and non-standard КП_10 blocking
    def _w15(wl, ls, wk, ka, kp, pdf, tmp):
        ws2 = wl.create_sheet("ДопСмета")
        for c in range(1, 17):
            ws2.cell(35, c).value = ls.cell(42, c).value
        ws2["B35"] = ls["B42"].value[:-3] + "10.1"
        ws2["C35"] = "Дополнительный ресурс"
    _, wb = _run_case(_w15)
    assert wb["Сводная по КП"].max_row == 7  # 2 unique rows parsed across 2 sheets & row 35!

    def _w17(wl, ls, wk, ka, kp, pdf, tmp):
        for c in range(1, 17):
            ls.cell(43, c).value = ls.cell(42, c).value
        ls["B43"], ls["C43"] = "КП_10", "Нестандартная строка"
    res_w17, _ = _run_case(_w17, extra_args=["--market-scope", "none", "--strict-coverage"])
    assert res_w17.returncode == 2 and "КП_10" in res_w17.stderr

    # W18: empty registry -> blocks with --strict-coverage AND safe formulas with --market-scope none
    res_e_strict, _ = _run_case(lambda wl, ls, wk, ka, kp, pdf, tmp: ls.delete_rows(42, 1), extra_args=["--market-scope", "all", "--strict-coverage"])
    assert res_e_strict.returncode == 2
    res_e_none, wb_e = _run_case(lambda wl, ls, wk, ka, kp, pdf, tmp: ls.delete_rows(42, 1), extra_args=["--market-scope", "none"])
    assert res_e_none.returncode == 0
    assert "=IF(" in str(wb_e["Сводка по чек-листу"]["E4"].value)
    assert wb_e["Сводка по чек-листу"]["C19"].value == 0.0
    assert "⚠️ Пустой реестр" == wb_e["Сводная по КП"]["O3"].value

    # W21: --strict-coverage without --market-scope exits 2
    res_w21, _ = _run_case(lambda wl, ls, wk, ka, kp, pdf, tmp: None, extra_args=["--strict-coverage"])
    assert res_w21.returncode == 2 and "--market-scope" in res_w21.stderr

    # W24: conflicting duplicate code in second KAC file flagged in ch11
    def _w24(wl, ls, wk, ka, kp, pdf, tmp):
        ka["Z15"] = None
        wk.save(kp.with_name("А_Конфликт.xlsx"))
        ka["Z15"] = "г. Санкт-Петербург"
    _, wb = _run_case(_w24)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка" and "конфликт шифра" in wb["Сводная по КП"].cell(6, 28).value.lower()

    # W26: unused group inside used KAC file appears on Sheet 4 notes
    def _w26(wl, ls, wk, ka, kp, pdf, tmp):
        for c in range(1, 33):
            ka.cell(18, c).value = ka.cell(15, c).value
        ka["A18"], ka["B18"], ka["C18"] = "9.1", ka["B15"].value[:-3] + "9.1", "Материал без ЛСР"
    _, wb = _run_case(_w26)
    s4_notes = [str(r[0]) for r in wb["Сводка по чек-листу"].values if r and r[0] and str(r[0]).startswith("КАЦ без")]
    assert any("поз.9" in n for n in s4_notes), s4_notes


def test_independent_audit_fixes_h1_to_l2():
    """Regression suite for independent audit findings H-1..H-4, M-1..M-4, L-1..L-2."""
    def _run_case(mutate_fn, extra_args=None):
        with tempfile.TemporaryDirectory() as tmp:
            lsr_dir, kac_dir, idx_file = _build_fixture_project(tmp)
            lpath = Path(lsr_dir) / "ЛСР_ЭОМ.xlsx"
            kpath = Path(kac_dir) / "sub_eom" / "Конъюнктурный_анализ_ЭОМ.xlsx"
            wb_l = openpyxl.load_workbook(lpath)
            wb_k = openpyxl.load_workbook(kpath)
            ws_l, ws_k = wb_l.active, wb_k.active
            ws_l.delete_rows(43, 3)
            ws_k.delete_rows(18, 4)
            pdf = json.loads(Path(idx_file).read_text(encoding="utf-8"))
            mutate_fn(wb_l, ws_l, wb_k, ws_k, lpath, kpath, pdf, tmp)
            wb_l.save(lpath)
            wb_k.save(kpath)
            Path(idx_file).write_text(json.dumps(pdf, ensure_ascii=False), encoding="utf-8")
            out = os.path.join(tmp, "out.xlsx")
            cmd = [
                sys.executable, "-B", str(SCRIPTS_DIR / "build_kac_audit_workbook.py"),
                "--lsr-dir", lsr_dir, "--kac-dir", kac_dir, "--pdf-index", idx_file,
                "--audit-date", "2026-12-12", "--q-end", "2026-09-30", "--out", out,
                *(extra_args or ["--market-scope", "none"]),
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
            wb_out = openpyxl.load_workbook(out) if os.path.exists(out) else None
            return res, wb_out

    # H-1: KAC col 8 -> col 11 (k_conv) -> col 12 (p_unit) and ZSR col 15 -> col 16
    def _h1_kconv(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["F15"], ka["G15"], ka["H15"], ka["K15"], ka["L15"], ka["T15"] = "рулон", 12200.0, 10000.0, 100, 10000.0, 10000.0
        ls["N42"], ls["P42"] = 10000.0, 1000000.0
        for r in (16, 17):
            ka[f"G{r}"], ka[f"H{r}"], ka[f"L{r}"], ka[f"T{r}"] = 15000.0, 12295.08, 12295.08, 12295.08
    _, wb = _run_case(_h1_kconv)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert "не применен коэф. гр. 11" in wb["Сводная по КП"]["AD6"].value

    def _h1_zsr(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["O15"], ka["P15"], ka["T15"] = 2.0, 50.0, 150.0  # 2% of 100 is 2.00, not 50.00!
        ls["N42"], ls["P42"] = 150.0, 15000.0
        for r in (16, 17):
            ka[f"G{r}"], ka[f"H{r}"], ka[f"L{r}"], ka[f"T{r}"] = 244.0, 200.0, 200.0, 200.0
    _, wb = _run_case(_h1_zsr)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert "ошибка расчета зср" in wb["Сводная по КП"]["AD6"].value.lower()

    # H-2: LSR unit ("км") != KAC unit_pd ("м") and LSR name != KAC name_pd
    def _h2(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ls["H42"] = "км"
    _, wb = _run_case(_h2)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert "ЛСР 'км' != КАЦ 'м'" in wb["Сводная по КП"].cell(6, 22).value

    # H-3: Cheaper valid alternative in KAC group with blank col 20 (smet_price)
    def _h3(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["G16"], ka["H16"], ka["L16"], ka["T16"] = 73.2, 60.0, 60.0, None
    _, wb = _run_case(_h3)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert "100.00 > 60.00" in wb["Сводная по КП"].cell(6, 27).value

    # H-4: Distinct section folders sharing basename КАЦ.xlsx must BOTH be kept
    with tempfile.TemporaryDirectory() as tmp_c:
        k1, k2 = Path(tmp_c) / "ЭОМ" / "КАЦ.xlsx", Path(tmp_c) / "СС" / "КАЦ.xlsx"
        k1.parent.mkdir(); k2.parent.mkdir()
        openpyxl.Workbook().save(k1); openpyxl.Workbook().save(k2)
        assert len(bkw.discover_unique_kacs(tmp_c)) == 2

    # M-1: USN winner ("Без НДС (УСН)") accepted as "Да, без НДС/УСН", while majority USN does NOT zero project VAT
    def _m1_usn_ok(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["G15"], ka["H15"] = 100.0, 100.0
        ka["G16"], ka["H16"] = 110.0, 110.0
        next(iter(pdf.values()))["pages"][0]["text"] += " Цена указана без НДС (УСН)."
    res_usn, wb = _run_case(_m1_usn_ok)
    assert "VAT: 22%" in res_usn.stdout
    assert wb["Сводная по КП"]["AC6"].value == "✅ Принято"
    assert wb["Сводная по КП"].cell(6, 27).value.startswith("Да, без НДС/УСН")

    # M-2: Nested PDF bookmarks preserve multi-page parent span
    pdf_nested = {
        "Сборник.pdf": {
            "num_pages": 2,
            "outline": [
                {"title": "ООО Альфа [КП № 501 от 15.08.2026]", "page": 1, "depth": 0},
                {"title": "Стр. 2 — подпись", "page": 2, "depth": 1},
            ],
            "pages": [
                {"page": 1, "text_len": 100, "text": "ООО Альфа ИНН 7801112233 КП № 501", "blue_px": 0},
                {"page": 2, "text_len": 100, "text": "Доставка включена. Директор Иванов И.И.", "blue_px": 1500},
            ],
        }
    }
    m_nest = bkw.PdfMatcher(pdf_nested).resolve("Сборник.pdf", "ООО Альфа [КП № 501 от 15.08.2026]")
    assert m_nest["pages_str"] == "с. 1-2" and m_nest["blue_px_max"] == 1500 and m_nest["has_fio"]

    # M-3: Market validator rejects root/search-engine URLs & auto-upgrades partial with >=3 valid offers to verified
    it = {"name": "Щит", "unit": "шт", "supplier": "ООО Завод", "unit_price_no_vat": 500.0, "total_no_vat": 50000.0}
    it["item_id"] = mv.compute_item_id(it["name"], it["unit"], it["supplier"], it["unit_price_no_vat"])
    p_it = mv.compute_pareto_scope([it])
    r_bad_urls = mv.reconcile_market_coverage(
        [it],
        {"items": [{"item_id": it["item_id"], "status": "verified", "offers": [
            {"supplier": "Яндекс", "url": "https://yandex.ru/search/?text=щит", "price_vat": 100.0, "unit": "шт", "checked_at": "2026-12-12"},
            {"supplier": "ЭТМ", "url": "https://etm.ru/", "price_vat": 100.0, "unit": "шт", "checked_at": "2026-12-12"},
            {"supplier": "РС", "url": "https://rs24.ru/product/2", "price_vat": 100.0, "unit": "шт", "checked_at": "2026-12-12"},
        ]}]},
        "all", p_it, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_bad_urls["summary"]["release_allowed"] is False
    url_err_codes = {e["code"] for e in r_bad_urls["errors"]}
    assert "offer_search_engine_url" in url_err_codes and "offer_root_url" in url_err_codes

    r_upgrade = mv.reconcile_market_coverage(
        [it],
        {"items": [{"item_id": it["item_id"], "status": "partial", "offers": [
            {"supplier": "ЭТМ", "url": "https://etm.ru/cat/nn/1", "price_vat": 100.0, "unit": "шт", "checked_at": "2026-12-12"},
            {"supplier": "РС", "url": "https://rs24.ru/product/2", "price_vat": 110.0, "unit": "шт", "checked_at": "2026-12-12"},
            {"supplier": "ВИ", "url": "https://vseinstrumenti.ru/product/3", "price_vat": 120.0, "unit": "шт", "checked_at": "2026-12-12"},
        ]}]},
        "all", p_it, strict_coverage=True, audit_date="2026-12-12",
    )
    assert r_upgrade["summary"]["release_allowed"] is True
    assert r_upgrade["per_item"][1]["status"] == "verified"
    assert r_upgrade["per_item"][1]["avg_price_vat"] == 110.0

    # M-4: Doc type without brackets, EDS/УКЭП stamp accepted in ЧЛ-2, and buyer-expense delivery rejected in ЧЛ-8
    def _m4_eds_and_doctype(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["AF15"] = "КП № 501 от 15.08.2026 ООО АльфаКабель.pdf"
        pg = next(iter(pdf.values()))["pages"][0]
        pg["blue_px"] = 0
        pg["text"] += " ДОКУМЕНТ ПОДПИСАН УСИЛЕННОЙ КВАЛИФИЦИРОВАННОЙ ЭЛЕКТРОННОЙ ПОДПИСЬЮ. Сертификат 01a2b3c4d5e6 Владелец Иванов И.И."
    _, wb = _run_case(_m4_eds_and_doctype)
    assert wb["Сводная по КП"]["AC6"].value == "✅ Принято"
    assert wb["Сводная по КП"].cell(6, 18).value == "Да (КП)"
    assert "признак ЭЦП" in wb["Сводная по КП"].cell(6, 19).value

    def _m4_deliv_neg(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["Z15"] = "г. Москва"
        pg = next(iter(pdf.values()))["pages"][0]
        pg["text"] = pg["text"].replace("Доставка включена", "Возможна доставка на объект за счет Покупателя.")
    _, wb = _run_case(_m4_deliv_neg)
    assert wb["Сводная по КП"]["AC6"].value == "❌ Критическая ошибка"
    assert wb["Сводная по КП"].cell(6, 25).value.startswith("Нет (")

    # L-1: Missing --pdf-index fails with exit 2; leading '=' in user text stored as string data_type='s'
    res_missing, _ = _run_case(lambda *a: None, extra_args=["--pdf-index", "/nonexistent/pdf_index.json", "--market-scope", "none"])
    assert res_missing.returncode == 2

    def _l1_formula_guard(wl, ls, wk, ka, lp, kp, pdf, tmp):
        ka["U15"] = "=ООО ФормулаТест"
        ka["U15"].data_type = "s"
    _, wb = _run_case(_l1_formula_guard)
    c_sup = wb["Сводная по КП"]["C6"]
    assert c_sup.value == "=ООО ФормулаТест" and c_sup.data_type == "s"


if __name__ == "__main__":
    test_syntax_and_skill_structure()
    test_pdf_pipeline_core_and_windows()
    test_pdf_matcher_and_homoglyphs()
    test_market_json_validator()
    test_pareto_scope_math()
    test_structured_v2_reconciliation_and_edge_cases()
    test_e2e_strict_coverage_queue_and_521_cli()
    test_market_validator_hardening_m01_m09()
    test_pdf_matcher_and_stamp_hardening_p01_p05()
    test_workbook_audit_hardening_w01_w28()
    test_independent_audit_fixes_h1_to_l2()
    print("ALL KAC-AUDIT TESTS PASSED (11/11 suites)")
