#!/usr/bin/env python3
"""Index КП_*.pdf collections for kac-audit.

Combines kac-audit's bookmark & blue/violet stamp/signature ink detection with
the multi-engine PDF extraction chain from book-to-skill:
  - pdf-inspector (optional preflight: pdf_type, tables, encoding issues, OCR hints)
  - Docling (optional --mode technical: layout/table-aware Markdown per page)
  - pdftotext (poppler) -> pypdf -> pdfminer.six (per-page automatic fallback)
  - ocrmypdf / Docling OCR (optional --ocr for scanned КП)
  - Unicode sanitization & dependency diagnostics (--check)
"""
from __future__ import annotations

import os
import sys

if __name__ == "__main__":
    sys.dont_write_bytecode = True

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import argparse
import io
import json
import logging
from collections import Counter
from typing import Any

from pdf_pipeline import (
    clean_page_text,
    count_pages,
    count_pdf_images,
    extract_page_pdfminer,
    extract_pages_docling,
    extract_pages_pdfminer_batch,
    extract_pages_pdftotext,
    extract_single_page_pdftotext,
    find_system_binary,
    has_broken_encoding,
    inspect_pdf,
    is_usable_page_text,
    ocr_page_images,
    ocr_pdf_with_ocrmypdf,
    python_module_available,
    run_dependency_check,
    sanitize_extracted_text,
    visible_text_len,
)


def detect_blue_stamp_or_sig(img_bytes: bytes) -> tuple[int, tuple[int, int]]:
    """Detect clusters of blue/indigo/violet ink typical of Russian stamps and wet-ink signatures.

    Filters out tiny icons (<40 px) and solid/flat blue rectangles (>80% uniform blue with
    no paper background contrast) so a solid blue graphic swatch isn't mistaken for a stamp.
    """
    try:
        import numpy as np
        from PIL import Image
    except ImportError:
        return 0, (0, 0)

    try:
        im = Image.open(io.BytesIO(img_bytes)).convert("RGB")
        w, h = im.size
        if min(w, h) < 40:
            return 0, (w, h)
        if max(w, h) > 1200:
            scale = 1200 / max(w, h)
            im = im.resize((int(w * scale), int(h * scale)))
        arr = np.asarray(im, dtype=np.int16)
        r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
        blue_mask = (b - r > 30) & (b > 70) & (r < 200) & (g < 210)
        blue_px = int(blue_mask.sum())
        total_px = max(1, int(arr.shape[0] * arr.shape[1]))
        # A real stamp/signature has strokes on a lighter paper background, never >80% solid blue fill
        if blue_px / total_px > 0.80:
            return 0, (w, h)
        return blue_px, (w, h)
    except Exception:
        return 0, (0, 0)


def flatten_outline(reader: Any, outline: Any, depth: int = 0) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    if not outline:
        return items
    for el in outline:
        if isinstance(el, list):
            items.extend(flatten_outline(reader, el, depth + 1))
        else:
            try:
                pg = reader.get_destination_page_number(el) + 1
                items.append({"title": str(el.title), "page": pg, "depth": depth})
            except Exception:
                pass
    return items


def detect_pdf_crypto_signatures(reader: Any) -> tuple[bool, set[int]]:
    """Detect embedded cryptographic PDF signature fields (/FT /Sig) at doc and page levels."""
    if reader is None:
        return False, set()
    doc_sig = False
    sig_pages: set[int] = set()
    try:
        root = reader.trailer.get("/Root", {})
        if hasattr(root, "get_object"):
            root = root.get_object()
        acro = root.get("/AcroForm") if isinstance(root, dict) else None
        if hasattr(acro, "get_object"):
            acro = acro.get_object()
        if isinstance(acro, dict):
            if int(acro.get("/SigFlags", 0) or 0) > 0:
                doc_sig = True
            for fld_ref in acro.get("/Fields", []) or []:
                fld = fld_ref.get_object() if hasattr(fld_ref, "get_object") else fld_ref
                if isinstance(fld, dict) and str(fld.get("/FT", "")) == "/Sig":
                    doc_sig = True
    except Exception:
        pass
    try:
        for idx, page in enumerate(reader.pages, 1):
            annots = page.get("/Annots") or []
            if hasattr(annots, "get_object"):
                annots = annots.get_object()
            for a_ref in annots if isinstance(annots, list) else []:
                annot = a_ref.get_object() if hasattr(a_ref, "get_object") else a_ref
                if isinstance(annot, dict) and (
                    str(annot.get("/FT", "")) == "/Sig" or "/V" in annot and str(annot.get("/Subtype", "")) == "/Widget" and str(annot.get("/FT", "")) == "/Sig"
                ):
                    doc_sig = True
                    sig_pages.add(idx)
    except Exception:
        pass
    return doc_sig, sig_pages


def _pick_best_fallback(candidates: list[tuple[str, str]]) -> tuple[str, str]:
    """Choose best candidate when none passed strict usability threshold."""
    non_empty = [(m, t) for m, t in candidates if visible_text_len(t) > 0]
    if not non_empty:
        return "none", ""
    # Prefer candidates without broken encoding, then longest visible text.
    clean = [(m, t) for m, t in non_empty if not has_broken_encoding(t)]
    pool = clean if clean else non_empty
    return max(pool, key=lambda pair: visible_text_len(pair[1]))


def index_single_pdf(
    path: str,
    *,
    mode: str,
    enable_ocr: bool,
    ocr_lang: str,
    use_inspector: bool,
    max_chars: int,
    export_md_dir: str | None,
    rel_path: str | None = None,
    export_stem: str | None = None,
) -> dict[str, Any]:
    fn = os.path.basename(path)

    # 1. Optional pdf-inspector preflight
    inspection = inspect_pdf(path) if use_inspector else None
    inspector_ocr_pages = set(inspection.get("pages_needing_ocr", [])) if inspection else set()
    inspector_encoding_flag = bool(inspection.get("has_encoding_issues")) if inspection else False

    # 2. Open with pypdf for bookmarks (outline), page count, and embedded images
    reader = None
    outline: list[dict[str, Any]] = []
    if python_module_available("pypdf"):
        try:
            import pypdf
            logging.getLogger("pypdf").setLevel(logging.ERROR)
            reader = pypdf.PdfReader(path)
            try:
                outline = flatten_outline(reader, reader.outline)
            except Exception:
                outline = []
        except Exception as exc:
            print(f"  [warn] pypdf failed to open {fn}: {type(exc).__name__}: {exc}", file=sys.stderr)
            reader = None

    num_pages = len(reader.pages) if reader is not None else count_pages(path)
    if num_pages == 0 and inspection:
        num_pages = int(inspection.get("page_count") or 0)
    doc_has_sig, sig_pages = detect_pdf_crypto_signatures(reader)

    # 3. Collect per-page image & blue stamp/signature stats (always from original PDF)
    img_stats: list[dict[str, Any]] = []
    for idx in range(1, num_pages + 1):
        img_count, total_blue_px, small_imgs = 0, 0, 0
        full_page_scan = False
        if reader is not None and idx <= len(reader.pages):
            try:
                imgs = list(reader.pages[idx - 1].images)
                img_count = len(imgs)
                for im_obj in imgs:
                    bpx, (iw, ih) = detect_blue_stamp_or_sig(im_obj.data)
                    total_blue_px += bpx
                    if iw > 1000 and ih > 1000:
                        full_page_scan = True
                    elif 50 <= iw <= 1000 and 30 <= ih <= 1000:
                        small_imgs += 1
            except Exception:
                pass
        img_stats.append({
            "img_count": img_count,
            "small_imgs": small_imgs,
            "full_page_scan": full_page_scan,
            "blue_px": total_blue_px,
        })

    # 4. Fast native text pass via pdftotext (used both in text mode and to know
    #    which pages had native text before optional Docling OCR)
    has_pdftotext = find_system_binary("pdftotext") is not None
    pdftotext_pages = extract_pages_pdftotext(path, num_pages) if (has_pdftotext and num_pages > 0) else None
    has_pdfminer = python_module_available("pdfminer")

    # 5. Optional Docling layout/table pass in technical mode
    docling_pages: list[str] | None = None
    fallback_reason: str | None = None
    docling_did_ocr = False
    if mode == "technical" and num_pages > 0:
        docling_pages, fallback_reason = extract_pages_docling(
            path, num_pages, do_ocr=enable_ocr
        )
        if docling_pages is not None:
            docling_did_ocr = enable_ocr
        elif fallback_reason:
            print(
                f"  [warn] {fn}: {fallback_reason}; falling back to pdftotext/pypdf/pdfminer",
                file=sys.stderr,
            )

    # 6. Per-page extraction cascade (Docling -> pdftotext -> pypdf), collecting
    #    pages that still need a single-pass pdfminer.six batch fallback.
    raw_texts: list[str] = []
    methods: list[str] = []
    ocr_flags: list[bool] = []
    encoding_flags: list[bool] = []
    page_candidates: list[list[tuple[str, str]]] = []
    pdfminer_needed: list[int] = []
    native_text_pages = 0

    for idx in range(1, num_pages + 1):
        i = idx - 1
        candidates: list[tuple[str, str]] = []
        chosen_method = "none"
        chosen_text = ""
        page_ocr_applied = False

        # Determine native text baseline for OCR provenance when Docling ran with OCR
        pdftotext_txt: str | None = None
        if pdftotext_pages is not None and i < len(pdftotext_pages):
            pdftotext_txt = pdftotext_pages[i]
        elif has_pdftotext and docling_pages is None:
            pdftotext_txt = extract_single_page_pdftotext(path, idx)

        pypdf_txt: str | None = None
        if reader is not None and i < len(reader.pages):
            try:
                pypdf_txt = clean_page_text(reader.pages[i].extract_text() or "")
            except Exception:
                pypdf_txt = ""

        had_native = is_usable_page_text(pdftotext_txt) or is_usable_page_text(pypdf_txt)
        if had_native:
            native_text_pages += 1

        # 6a. Technical mode: Docling Markdown first
        if docling_pages is not None and i < len(docling_pages):
            dt = docling_pages[i]
            candidates.append(("docling", dt))
            if is_usable_page_text(dt):
                chosen_text = dt
                if docling_did_ocr and not had_native:
                    chosen_method = "docling-ocr"
                    page_ocr_applied = True
                else:
                    chosen_method = "docling"

        # 6b. Fast text chain: pdftotext -> pypdf (defer pdfminer to single batch pass)
        if chosen_method == "none":
            if pdftotext_txt is not None:
                candidates.append(("pdftotext", pdftotext_txt))
                if is_usable_page_text(pdftotext_txt):
                    chosen_method = "pdftotext"
                    chosen_text = pdftotext_txt

        if chosen_method == "none" and pypdf_txt is not None:
            candidates.append(("pypdf", pypdf_txt))
            if is_usable_page_text(pypdf_txt):
                chosen_method = "pypdf"
                chosen_text = pypdf_txt

        if chosen_method == "none" and has_pdfminer:
            pdfminer_needed.append(i)

        raw_texts.append(chosen_text)
        methods.append(chosen_method)
        ocr_flags.append(page_ocr_applied)
        encoding_flags.append(False)
        page_candidates.append(candidates)

    # 6c. Single-parse pdfminer.six fallback for only the pages that failed above
    if pdfminer_needed:
        pm_results = extract_pages_pdfminer_batch(path, pdfminer_needed)
        for i in pdfminer_needed:
            pm_txt = pm_results.get(i)
            if pm_txt is None and len(pdfminer_needed) == 1:
                pm_txt = extract_page_pdfminer(path, i)
            if pm_txt is not None:
                page_candidates[i].append(("pdfminer", pm_txt))
                if is_usable_page_text(pm_txt):
                    methods[i] = "pdfminer"
                    raw_texts[i] = pm_txt
                    native_text_pages += 1

    # 6d. Finalize fallback choice & encoding flags
    for i in range(num_pages):
        if methods[i] == "none":
            methods[i], raw_texts[i] = _pick_best_fallback(page_candidates[i])
        encoding_flags[i] = has_broken_encoding(raw_texts[i]) or (
            inspector_encoding_flag and not is_usable_page_text(raw_texts[i])
        )

    # 7. Optional OCR recovery for scanned pages (ocrmypdf or fast macOS Apple Vision ocrmac)
    scanned_indices = [
        i for i in range(num_pages)
        if not is_usable_page_text(raw_texts[i])
    ]
    if enable_ocr and scanned_indices and not docling_did_ocr:
        ocr_pdf_path, ocr_tmp = ocr_pdf_with_ocrmypdf(path, languages=ocr_lang)
        if ocr_pdf_path is not None:
            try:
                ocr_pages = (
                    extract_pages_pdftotext(ocr_pdf_path, num_pages)
                    if has_pdftotext
                    else None
                )
                ocr_reader = None
                if ocr_pages is None and python_module_available("pypdf"):
                    import pypdf
                    ocr_reader = pypdf.PdfReader(ocr_pdf_path)

                for i in scanned_indices:
                    rec_txt = ""
                    rec_src = ""
                    if ocr_pages is not None and i < len(ocr_pages):
                        rec_txt = ocr_pages[i]
                        rec_src = "ocrmypdf+pdftotext"
                    elif ocr_reader is not None and i < len(ocr_reader.pages):
                        try:
                            rec_txt = clean_page_text(ocr_reader.pages[i].extract_text() or "")
                            rec_src = "ocrmypdf+pypdf"
                        except Exception:
                            rec_txt = ""
                    if is_usable_page_text(rec_txt):
                        raw_texts[i] = rec_txt
                        methods[i] = rec_src
                        ocr_flags[i] = True
                        encoding_flags[i] = has_broken_encoding(rec_txt)
            finally:
                if ocr_tmp is not None:
                    ocr_tmp.cleanup()
        elif reader is not None and (
            (sys.platform == "darwin" and python_module_available("ocrmac"))
            or find_system_binary("tesseract") is not None
            or python_module_available("easyocr")
        ):
            recovered_any = False
            for i in scanned_indices:
                if i >= len(reader.pages):
                    continue
                rec_txt, backend = ocr_page_images(reader.pages[i], ocr_lang=ocr_lang)
                if is_usable_page_text(rec_txt):
                    raw_texts[i] = rec_txt or ""
                    methods[i] = backend
                    ocr_flags[i] = True
                    encoding_flags[i] = has_broken_encoding(raw_texts[i])
                    recovered_any = True
            if not recovered_any:
                extra = (
                    " (в изолированной песочнице Apple Vision может быть заблокирован)"
                    if sys.platform == "darwin" and python_module_available("ocrmac")
                    else ""
                )
                print(
                    f"  [warn] {fn}: OCR не вернул текст на {len(scanned_indices)} скан-стр.{extra}.",
                    file=sys.stderr,
                )
        else:
            install_hint = (
                "pip install ocrmac"
                if sys.platform == "darwin"
                else "winget install UB-Mannheim.TesseractOCR или pip install easyocr"
                if sys.platform == "win32"
                else "sudo apt install tesseract-ocr tesseract-ocr-rus или pip install easyocr"
            )
            print(
                f"  [warn] {fn}: --ocr запрошен для {len(scanned_indices)} скан-стр., "
                f"но OCR-движок не установлен ({install_hint}).",
                file=sys.stderr,
            )

    # 8. Sanitize, assemble per-page records, optionally export full Markdown
    pages_info: list[dict[str, Any]] = []
    export_chunks: list[str] = []
    text_pages = 0
    ocr_pages = 0
    total_invisible_removed = 0
    extractor_counter: Counter[str] = Counter()

    for idx in range(1, num_pages + 1):
        i = idx - 1
        sanitized, removed = sanitize_extracted_text(raw_texts[i])
        total_invisible_removed += removed
        tlen = visible_text_len(sanitized)
        if tlen > 30:
            text_pages += 1
        if ocr_flags[i]:
            ocr_pages += 1

        method = methods[i] if tlen > 0 else "none"
        extractor_counter[method] += 1
        st = img_stats[i]
        needs_ocr = (idx in inspector_ocr_pages) or (
            tlen <= 30 and (st["img_count"] > 0 or st["full_page_scan"])
        )

        stored_text = sanitized if max_chars <= 0 else sanitized[:max_chars]
        pages_info.append({
            "page": idx,
            "text_len": tlen,
            "text": stored_text,
            "extraction_method": method,
            "ocr_applied": ocr_flags[i],
            "encoding_issue": encoding_flags[i],
            "needs_ocr": needs_ocr and not ocr_flags[i],
            "img_count": st["img_count"],
            "small_imgs": st["small_imgs"],
            "full_page_scan": st["full_page_scan"],
            "blue_px": st["blue_px"],
            "has_pdf_sig": (idx in sig_pages) or (doc_has_sig and num_pages == 1),
        })

        if export_md_dir is not None:
            export_chunks.append(
                f"<!-- page {idx} | method={method} | ocr={ocr_flags[i]} | "
                f"blue_px={st['blue_px']} | scan={st['full_page_scan']} -->\n"
                f"{sanitized}\n"
            )

    if export_md_dir is not None:
        os.makedirs(export_md_dir, exist_ok=True)
        stem = export_stem or os.path.splitext(fn)[0]
        md_path = os.path.join(export_md_dir, f"{stem}.md")
        with open(md_path, "w", encoding="utf-8") as md_file:
            md_file.write(f"# {rel_path or fn}\n\n" + "\n".join(export_chunks))

    non_none = {k: v for k, v in extractor_counter.items() if k != "none"}
    primary_extractor = max(non_none, key=non_none.get) if non_none else "none"

    images_total = count_pdf_images(path)
    if images_total is None:
        images_total = sum(st["img_count"] for st in img_stats)

    return {
        "filename": fn,
        "rel_path": rel_path or fn,
        "num_pages": num_pages,
        "text_pages": text_pages,
        "native_text_pages": native_text_pages,
        "ocr_pages": ocr_pages,
        "outline_count": len(outline),
        "outline": outline,
        "extraction_mode": mode,
        "primary_extractor": primary_extractor,
        "extractors_used": dict(extractor_counter),
        "fallback_reason": fallback_reason,
        "images_total": images_total,
        "has_pdf_sig": doc_has_sig,
        "invisible_chars_removed": total_invisible_removed,
        "pdf_inspector": inspection,
        "pages": pages_info,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Index justifying PDF files (anthology bundles or individual KP PDFs) for KAC audit."
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Check installed PDF extractors and dependencies, then exit.",
    )
    parser.add_argument(
        "--pdf-dir",
        help="Directory containing any justifying .pdf files (bundles or individual KP files), or a single .pdf path.",
    )
    parser.add_argument(
        "--out",
        help="Output JSON path (pdf_index.json).",
    )
    parser.add_argument(
        "--mode",
        choices=("text", "technical"),
        default="text",
        help="Extraction mode: 'text' (pdftotext->pypdf->pdfminer, fast) or "
             "'technical' (Docling tables/Markdown with fallback to text chain).",
    )
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="Enable OCR on scanned pages without text (Docling OCR or ocrmypdf).",
    )
    parser.add_argument(
        "--ocr-lang",
        default="rus+eng",
        help="OCR languages for ocrmypdf (default: rus+eng).",
    )
    parser.add_argument(
        "--no-inspector",
        action="store_true",
        help="Skip optional pdf-inspector preflight even if installed.",
    )
    parser.add_argument(
        "--max-chars",
        type=int,
        default=20000,
        help="Max extracted chars per page stored in pdf_index.json (0 = unlimited, default: 20000).",
    )
    parser.add_argument(
        "--export-markdown",
        default="",
        help="Optional directory to write full page-annotated Markdown dumps per PDF for grep/sed review.",
    )
    parser.add_argument(
        "-r", "--recursive",
        action="store_true",
        help="Recursively scan subdirectories under --pdf-dir for .pdf files.",
    )
    args = parser.parse_args()

    if args.check:
        sys.exit(run_dependency_check())

    if not args.pdf_dir or not args.out:
        parser.error("--pdf-dir and --out are required unless --check is specified.")

    if not python_module_available("pypdf") and find_system_binary("pdftotext") is None and not python_module_available("pdfminer"):
        print(
            "ERROR: Не найден ни один PDF-парсер (pdftotext, pypdf, pdfminer.six).\n"
            "Запустите с --check для просмотра команд установки.",
            file=sys.stderr,
        )
        sys.exit(1)

    if os.path.isfile(args.pdf_dir):
        pdf_paths = [args.pdf_dir]
    elif args.recursive:
        pdf_paths = []
        for root, dirs, files in os.walk(args.pdf_dir):
            dirs.sort()
            for fn in sorted(files):
                if fn.lower().endswith(".pdf"):
                    pdf_paths.append(os.path.join(root, fn))
    else:
        pdf_paths = [
            os.path.join(args.pdf_dir, fn)
            for fn in sorted(os.listdir(args.pdf_dir))
            if fn.lower().endswith(".pdf")
        ]

    export_md_dir = args.export_markdown.strip() or None
    base_counts = Counter(os.path.basename(p).lower() for p in pdf_paths)
    is_dir_input = os.path.isdir(args.pdf_dir)
    result: dict[str, Any] = {}
    for path in pdf_paths:
        fn = os.path.basename(path)
        rel = os.path.relpath(path, args.pdf_dir).replace("\\", "/") if is_dir_input else fn
        has_dup_base = base_counts[fn.lower()] > 1
        key = rel if has_dup_base else fn
        export_stem = (
            os.path.splitext(rel)[0].replace("/", "__")
            if has_dup_base
            else os.path.splitext(fn)[0]
        )
        info = index_single_pdf(
            path,
            mode=args.mode,
            enable_ocr=args.ocr,
            ocr_lang=args.ocr_lang,
            use_inspector=not args.no_inspector,
            max_chars=args.max_chars,
            export_md_dir=export_md_dir,
            rel_path=rel,
            export_stem=export_stem,
        )
        result[key] = info
        ocr_note = f", {info['ocr_pages']} OCR" if info["ocr_pages"] else ""
        fb_note = f", fallback={info['fallback_reason']}" if info["fallback_reason"] else ""
        print(
            f"{key}: {info['num_pages']} pages, {info['text_pages']} text{ocr_note}, "
            f"{info['outline_count']} bookmarks | primary={info['primary_extractor']}{fb_note}"
        )

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False)
    print(f"Saved PDF index: {args.out}")


if __name__ == "__main__":
    main()
