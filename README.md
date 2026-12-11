# kac-audit

Agent skill for auditing construction cost estimates (ЛСР), market price analyses (КАЦ), and commercial proposal PDF bundles (`КП_*.pdf`) under Russian Ministry of Construction Order **№ 421/пр**.

## What it does

1. **Extracts & deduplicates LSRs:** collects all non-collection commercial-proposal positions (`ТЦ`), automatically drops older duplicate LSR versions, detects VAT rate (`22%` / `20%`), aggregates identical items across sections of project documentation (`Разделы ПД`), and sorts descending by total cost.
2. **Indexes `КП_*.pdf` bundles (`scripts/extract_pdfs.py`):** extracts bookmarks, page ranges, text layer (contact person / delivery / currency / VAT flags), and detects blue/violet stamps & wet-ink signatures vs B&W scans.
3. **Runs an 11-point audit (`references/checklist-421pr.md`):**
   - 8-point document checklist (document type, signature/stamp, date <= 6 months, current price, project/unit match, supplier requisites, region match, extra costs/delivery/VAT).
   - 3 Methodology 421/пр checks (`>= 3` offers from unique INNs, minimum price selection & VAT stripping arithmetic, `ТЦ` resource coding & LSR sync).
4. **Open-source market price check (`>= 3` suppliers):** compares estimate unit prices (with VAT) against open-market averages with supplier URLs in remarks and cell-level color coding on unit prices (`H`, `I`, `L`):
   - `<= 20%`: light green
   - `20% - 40%`: light yellow
   - `> 40%`: light red
   - Unverified / bespoke ("цена по запросу"): no fill
5. **Builds a 5-sheet 11 pt Excel workbook (`scripts/build_kac_audit_workbook.py`):**
   - `Сводная по КП` (4 grouped super-headers, collapsible checklist columns `Q-AA`, dynamic `SUBTOTAL(9, ...)` banner above filter)
   - `Аудит КАЦ (421пр)` (4-column `kac-checker` report)
   - `Детализация по ЛСР`
   - `Сводка по чек-листу` (criteria pass rates, section breakdown, color legend)
   - `Проверка файлов КП (PDF)` (document-level audit with row-level status colors)

## Installation (Antigravity / global skill)

```bash
git clone <repo-url> ~/.gemini/config/skills/kac-audit
```

Requires Python 3.9+ with `openpyxl`, `pypdf`, `pillow`, `numpy`.

## Quick Usage

```bash
# 1. Index KP PDF bundles
python3 ~/.gemini/config/skills/kac-audit/scripts/extract_pdfs.py \
  --pdf-dir "/path/to/КАЦ" \
  --out "./pdf_index.json"

# 2. Build 5-sheet 11 pt Excel audit workbook
python3 ~/.gemini/config/skills/kac-audit/scripts/build_kac_audit_workbook.py \
  --lsr-dir "/path/to/Сметы" \
  --kac-dir "/path/to/КАЦ" \
  --pdf-index "./pdf_index.json" \
  --market-json "./market_prices.json" \
  --audit-date "2026-12-11" \
  --q-end "2026-09-30" \
  --out "./Реестр_позиций_КП_КАЦ.xlsx"
```
