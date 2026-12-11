#!/usr/bin/env python3
"""Reusable PDF inspection, extraction, sanitization, OCR, and diagnostics pipeline.

Combines the multi-layer PDF extraction strategy from book-to-skill
(pdf-inspector, Docling, pdftotext/poppler, pypdf, pdfminer.six, Unicode
sanitization, dependency diagnostics) adapted for page-aligned indexing of
multi-document КП_*.pdf collections in kac-audit.
"""
from __future__ import annotations

import importlib.metadata
import importlib.util
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path
from typing import Any

# ---------------------------------------------------------------------------
# Unicode sanitization (strips invisible prompt-injection / zero-width chars
# and folds broken Kangxi radicals)
# ---------------------------------------------------------------------------

_INVISIBLE_CODEPOINTS = frozenset({
    # Zero-width & invisible spacers
    0x200B, 0x200C, 0x200D, 0x2060, 0xFEFF, 0x00AD, 0x034F, 0x180E,
    0x2061, 0x2062, 0x2063, 0x2064,
    # Bidi formatting controls
    0x200E, 0x200F, 0x061C, 0x202A, 0x202B, 0x202C, 0x202D, 0x202E,
    0x2066, 0x2067, 0x2068, 0x2069,
    # Invisible fillers
    0x115F, 0x1160, 0x3164, 0xFFA0,
    # Deprecated & interlinear annotation controls
    0x206A, 0x206B, 0x206C, 0x206D, 0x206E, 0x206F,
    0xFFF9, 0xFFFA, 0xFFFB,
    # Default-ignorable carriers
    0x180B, 0x180C, 0x180D, 0x180F, 0x17B4, 0x17B5,
    0x1BCA0, 0x1BCA1, 0x1BCA2, 0x1BCA3,
})

_VARIATION_SELECTOR_RANGES = (
    (0xFE00, 0xFE0F),
    (0xE0100, 0xE01EF),
)
_TAG_BLOCK_RANGE = (0xE0000, 0xE007F)
_MUSICAL_FORMAT_RANGE = (0x1D173, 0x1D17A)

_KANGXI_RADICAL_FOLD = str.maketrans({
    cp: unicodedata.normalize("NFKC", chr(cp))
    for cp in range(0x2F00, 0x2FE0)
    if unicodedata.normalize("NFKC", chr(cp)) != chr(cp)
})

_PDF_HYPHEN_WRAP = re.compile(r"(\w)-\n(\w)")
_CID_TOKEN_RE = re.compile(r"\(cid:\d+\)")
_READABLE_CHAR_RE = re.compile(r"[A-Za-zА-Яа-яЁё0-9]")
_MD_COMMENT_RE = re.compile(r"<!--.*?-->", re.DOTALL)

_EXTRA_BIN_DIRS = ("/opt/homebrew/bin", "/usr/local/bin")


def is_invisible_codepoint(codepoint: int) -> bool:
    if codepoint in _INVISIBLE_CODEPOINTS:
        return True
    if codepoint < _VARIATION_SELECTOR_RANGES[0][0]:
        return False
    return (
        _VARIATION_SELECTOR_RANGES[0][0] <= codepoint <= _VARIATION_SELECTOR_RANGES[0][1]
        or _MUSICAL_FORMAT_RANGE[0] <= codepoint <= _MUSICAL_FORMAT_RANGE[1]
        or _TAG_BLOCK_RANGE[0] <= codepoint <= _TAG_BLOCK_RANGE[1]
        or _VARIATION_SELECTOR_RANGES[1][0] <= codepoint <= _VARIATION_SELECTOR_RANGES[1][1]
    )


def sanitize_extracted_text(text: str) -> tuple[str, int]:
    """Remove invisible Unicode code points and fold Kangxi radicals."""
    if not text or text.isascii():
        return text, 0
    cleaned = text
    for cp in map(ord, set(text)):
        if is_invisible_codepoint(cp):
            cleaned = cleaned.replace(chr(cp), "")
        elif cp in _KANGXI_RADICAL_FOLD:
            cleaned = cleaned.replace(chr(cp), _KANGXI_RADICAL_FOLD[cp])
    return cleaned, len(text) - len(cleaned)


def clean_page_text(text: str) -> str:
    """Normalize line breaks and rejoin hyphen-wrapped words without stripping
    page headers/footers (critical on 1-page КП where company info sits at the
    top and director signature sits at the bottom)."""
    if not text:
        return ""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return _PDF_HYPHEN_WRAP.sub(r"\1\2", text)


def has_broken_encoding(text: str) -> bool:
    """Detect common font/ToUnicode extraction failures in Russian PDFs."""
    if not text:
        return False
    compact = "".join(text.split())
    if not compact:
        return False

    cid_hits = len(_CID_TOKEN_RE.findall(text))
    if cid_hits >= 3:
        return True

    repl_hits = text.count("\ufffd")
    if repl_hits >= 3 and (repl_hits / max(len(compact), 1)) > 0.03:
        return True

    pua_hits = sum(1 for ch in compact if 0xE000 <= ord(ch) <= 0xF8FF)
    if pua_hits >= 5 and (pua_hits / len(compact)) > 0.10:
        return True

    if len(compact) >= 20 and not _READABLE_CHAR_RE.search(compact):
        return True

    return False


def visible_text_len(text: str | None) -> int:
    """Character length ignoring whitespace and Docling HTML comments like `<!-- image -->`."""
    if not text:
        return 0
    without_comments = _MD_COMMENT_RE.sub(" ", text)
    return len(" ".join(without_comments.split()))


def is_usable_page_text(text: str | None, min_chars: int = 30) -> bool:
    if not text:
        return False
    without_comments = _MD_COMMENT_RE.sub(" ", text)
    compact = " ".join(without_comments.split())
    return len(compact) > min_chars and not has_broken_encoding(without_comments)


# ---------------------------------------------------------------------------
# Binary / Python package discovery
# ---------------------------------------------------------------------------

def _extra_bin_dirs() -> list[str]:
    if sys.platform == "win32":
        local_app = os.environ.get("LOCALAPPDATA", "")
        prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
        prog_files_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        dirs = [
            os.path.join(prog_files, "Tesseract-OCR"),
            os.path.join(prog_files_x86, "Tesseract-OCR"),
            os.path.join(prog_files, "poppler", "Library", "bin"),
            os.path.join(prog_files, "poppler", "bin"),
        ]
        if local_app:
            dirs.extend([
                os.path.join(local_app, "Programs", "Tesseract-OCR"),
                os.path.join(local_app, "Microsoft", "WinGet", "Links"),
            ])
        return dirs
    return list(_EXTRA_BIN_DIRS)


def find_system_binary(name: str) -> str | None:
    """Resolve a system binary on PATH, with macOS Homebrew and Windows fallbacks."""
    found = shutil.which(name)
    if found:
        return found
    names = [f"{name}.exe", name] if sys.platform == "win32" else [name]
    for directory in _extra_bin_dirs():
        for exe_name in names:
            candidate = os.path.join(directory, exe_name)
            if os.path.isfile(candidate) and os.access(candidate, os.X_OK):
                return candidate
    return None


def python_module_available(module_name: str) -> bool:
    return importlib.util.find_spec(module_name) is not None


def isolated_install_hint(module_name: str) -> str | None:
    executable = find_system_binary(module_name)
    if not executable:
        return None
    py_name = "python.exe" if sys.platform == "win32" else "python"
    venv_python = Path(executable).resolve().parent / py_name
    where = f"\n        {venv_python} scripts/extract_pdfs.py ..." if venv_python.exists() else ""
    return (
        f"команда `{module_name}` найдена в {executable} (изолированное окружение / pipx?).\n"
        f"        Запустите скрипт через Python этого окружения или установите пакет в текущее:{where}"
    )


# ---------------------------------------------------------------------------
# PDF metadata & preflight inspection
# ---------------------------------------------------------------------------

def _normalise_pdf_type(value: Any) -> str:
    text = str(value or "").strip()
    if not text:
        return "unknown"
    text = text.split(".")[-1]
    out: list[str] = []
    for index, char in enumerate(text):
        if index and char.isupper() and text[index - 1].islower():
            out.append("_")
        out.append(char.lower())
    return "".join(out).replace("-", "_")


def inspect_pdf(pdf_path: str) -> dict[str, Any] | None:
    """Optional preflight inspection with pdf-inspector (if installed).

    Returns classification metadata (pdf_type, confidence, pages_needing_ocr,
    pages_with_tables, has_encoding_issues, is_complex_layout) or None when
    pdf-inspector is unavailable.
    """
    try:
        import pdf_inspector
    except ImportError:
        return None

    try:
        result = pdf_inspector.process_pdf(str(os.path.abspath(pdf_path)))
        try:
            version = importlib.metadata.version("pdf-inspector")
        except importlib.metadata.PackageNotFoundError:
            version = None

        ocr_reasons = []
        for entry in getattr(result, "ocr_reasons_by_page", None) or []:
            ocr_reasons.append({
                "page": getattr(entry, "page", None),
                "reasons": list(getattr(entry, "reasons", None) or []),
            })

        return {
            "engine": "pdf-inspector",
            "version": version,
            "pdf_type": _normalise_pdf_type(getattr(result, "pdf_type", None)),
            "confidence": round(float(getattr(result, "confidence", 0.0) or 0.0), 4),
            "pages_needing_ocr": list(getattr(result, "pages_needing_ocr", None) or []),
            "ocr_reasons_by_page": ocr_reasons,
            "pages_with_tables": list(getattr(result, "pages_with_tables", None) or []),
            "pages_with_columns": list(getattr(result, "pages_with_columns", None) or []),
            "has_encoding_issues": bool(getattr(result, "has_encoding_issues", False)),
            "is_complex_layout": bool(getattr(result, "is_complex_layout", False)),
            "page_count": int(getattr(result, "page_count", 0) or 0),
        }
    except Exception as exc:
        print(
            f"  [warn] pdf-inspector failed on {os.path.basename(pdf_path)}: "
            f"{type(exc).__name__}: {exc}",
            file=sys.stderr,
        )
        return None


def count_pages(pdf_path: str) -> int:
    """Count PDF pages via pdfinfo -> pypdf -> pdfminer."""
    pdfinfo_bin = find_system_binary("pdfinfo")
    if pdfinfo_bin:
        try:
            res = subprocess.run(
                [pdfinfo_bin, "-enc", "UTF-8", os.path.abspath(pdf_path)],
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                timeout=15,
            )
            for line in res.stdout.splitlines():
                if line.startswith("Pages:"):
                    return int(line.split(":", 1)[1].strip())
        except Exception:
            pass

    try:
        import pypdf
        with open(pdf_path, "rb") as stream:
            return len(pypdf.PdfReader(stream).pages)
    except Exception:
        pass

    try:
        from pdfminer.high_level import extract_text
        text = extract_text(pdf_path)
        if text:
            return text.count("\f") + (0 if text.endswith("\f") else 1)
    except Exception:
        pass

    return 0


def count_pdf_images(pdf_path: str) -> int | None:
    """Count distinct embedded/stencil/inline images via `pdfimages -list`."""
    pdfimages_bin = find_system_binary("pdfimages")
    if not pdfimages_bin:
        return None
    try:
        res = subprocess.run(
            [pdfimages_bin, "-list", os.path.abspath(pdf_path)],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=30,
        )
    except Exception as exc:
        print(f"  [warn] pdfimages -list failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        return None
    if res.returncode != 0:
        return None

    objects: set[tuple[str, str]] = set()
    inline = 0
    for line in res.stdout.splitlines()[2:]:
        fields = line.split()
        if len(fields) < 11 or fields[2] not in ("image", "stencil"):
            continue
        if fields[10] == "[inline]":
            inline += 1
        elif len(fields) > 11:
            objects.add((fields[10], fields[11]))
    return len(objects) + inline


def looks_image_only(pdf_path: str, sample_pages: int = 5) -> bool:
    """Quick preflight check via pdftotext whether a PDF has no text layer."""
    pdftotext_bin = find_system_binary("pdftotext")
    if not pdftotext_bin:
        return False
    try:
        abs_path = os.path.abspath(pdf_path)
        res = subprocess.run(
            [pdftotext_bin, "-f", "1", "-l", str(sample_pages), "-enc", "UTF-8", abs_path, "-"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=30,
        )
        if res.returncode != 0 or res.stdout.strip():
            return False
        total_pages = count_pages(pdf_path)
        if total_pages <= 0:
            return False
        if total_pages <= sample_pages:
            return True
        rest = subprocess.run(
            [pdftotext_bin, "-f", str(sample_pages + 1), "-enc", "UTF-8", abs_path, "-"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=60,
        )
        return rest.returncode == 0 and not rest.stdout.strip()
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Page-aligned extractors: Docling, pdftotext, pypdf, pdfminer.six, ocrmypdf
# ---------------------------------------------------------------------------

def extract_pages_pdftotext(pdf_path: str, num_pages: int) -> list[str] | None:
    """Extract per-page layout-preserving text in one fast `pdftotext` pass."""
    pdftotext_bin = find_system_binary("pdftotext")
    if not pdftotext_bin:
        return None
    try:
        abs_path = os.path.abspath(pdf_path)
        res = subprocess.run(
            [pdftotext_bin, "-layout", "-enc", "UTF-8", abs_path, "-"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=180,
        )
        if res.returncode != 0:
            return None
        parts = res.stdout.split("\f")
        if len(parts) == num_pages + 1 and parts[-1] == "":
            parts.pop()
        if len(parts) == num_pages:
            return [clean_page_text(p) for p in parts]
        return None
    except Exception as exc:
        print(f"  [warn] pdftotext failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        return None


def extract_single_page_pdftotext(pdf_path: str, page_num_1: int) -> str | None:
    """Fallback single-page extraction via pdftotext (-f N -l N)."""
    pdftotext_bin = find_system_binary("pdftotext")
    if not pdftotext_bin:
        return None
    try:
        abs_path = os.path.abspath(pdf_path)
        res = subprocess.run(
            [
                pdftotext_bin, "-layout", "-enc", "UTF-8",
                "-f", str(page_num_1), "-l", str(page_num_1),
                abs_path, "-",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=30,
        )
        if res.returncode == 0:
            return clean_page_text(res.stdout.replace("\f", ""))
    except Exception:
        pass
    return None


def extract_page_pdfminer(pdf_path: str, page_index_0: int) -> str | None:
    """Targeted single-page fallback via pdfminer.six."""
    try:
        from pdfminer.high_level import extract_text
        raw = extract_text(pdf_path, page_numbers=[page_index_0])
        return clean_page_text(raw.replace("\f", "")) if raw else ""
    except ImportError:
        return None
    except Exception as exc:
        print(
            f"  [warn] pdfminer failed on page {page_index_0 + 1}: "
            f"{type(exc).__name__}: {exc}",
            file=sys.stderr,
        )
        return None


def extract_pages_pdfminer_batch(
    pdf_path: str,
    page_indices_0: list[int],
) -> dict[int, str]:
    """Extract only requested 0-based pages in a single PDF parse via pdfminer.six.

    Avoids re-parsing huge (50+ MB) multi-document PDFs once per failed page.
    """
    if not page_indices_0:
        return {}
    try:
        from pdfminer.converter import TextConverter
        from pdfminer.layout import LAParams
        from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
        from pdfminer.pdfpage import PDFPage
    except ImportError:
        return {}

    target_set = set(page_indices_0)
    results: dict[int, str] = {}
    try:
        with open(pdf_path, "rb") as fp:
            rsrcmgr = PDFResourceManager()
            laparams = LAParams()
            for idx0, page in enumerate(PDFPage.get_pages(fp, check_extractable=False)):
                if idx0 not in target_set:
                    continue
                buf = io.StringIO()
                device = TextConverter(rsrcmgr, buf, laparams=laparams)
                interpreter = PDFPageInterpreter(rsrcmgr, device)
                try:
                    interpreter.process_page(page)
                    results[idx0] = clean_page_text(buf.getvalue().replace("\f", ""))
                except Exception:
                    results[idx0] = ""
                finally:
                    device.close()
                    buf.close()
    except Exception as exc:
        print(
            f"  [warn] pdfminer batch failed on {os.path.basename(pdf_path)}: "
            f"{type(exc).__name__}: {exc}",
            file=sys.stderr,
        )
    return results


def _configure_docling_ocr(pipeline_options: Any) -> None:
    """Prefer Cyrillic-capable OCR engines for Russian КП scans in Docling."""
    try:
        from docling.datamodel.pipeline_options import (
            EasyOcrOptions,
            OcrMacOptions,
            TesseractCliOcrOptions,
        )
    except ImportError:
        return

    if sys.platform == "darwin" and python_module_available("ocrmac"):
        pipeline_options.ocr_options = OcrMacOptions(lang=["ru-RU", "en-US"])
        return

    tesseract_bin = find_system_binary("tesseract")
    if tesseract_bin:
        pipeline_options.ocr_options = TesseractCliOcrOptions(
            lang=["rus", "eng"],
            tesseract_cmd=tesseract_bin,
        )
        return

    if python_module_available("easyocr"):
        pipeline_options.ocr_options = EasyOcrOptions(lang=["ru", "en"])
        return

    if sys.platform == "darwin":
        ocr_hint = "pip install ocrmac (или brew install tesseract tesseract-lang)"
    elif sys.platform == "win32":
        ocr_hint = "winget install UB-Mannheim.TesseractOCR (с языком rus) или pip install easyocr"
    else:
        ocr_hint = "sudo apt install tesseract-ocr tesseract-ocr-rus или pip install easyocr"
    print(
        "  [warn] Docling OCR использует стандартный RapidOCR (без кириллицы). "
        f"Для качественного русского OCR установите: {ocr_hint}",
        file=sys.stderr,
    )


def extract_pages_docling(
    pdf_path: str,
    num_pages: int,
    *,
    do_ocr: bool = False,
) -> tuple[list[str] | None, str | None]:
    """Layout- and table-aware per-page Markdown extraction via Docling.

    Returns (pages_markdown, fallback_reason). Keeps strict 1-to-1 physical page
    alignment so bookmark page slices in kac-audit remain exact.
    """
    try:
        from docling.datamodel.base_models import InputFormat
        from docling.datamodel.pipeline_options import PdfPipelineOptions
        from docling.datamodel.settings import settings
        from docling.document_converter import DocumentConverter, PdfFormatOption
    except ImportError:
        return None, "docling_unavailable"

    try:
        pipeline_options = PdfPipelineOptions()
        pipeline_options.do_ocr = do_ocr
        pipeline_options.do_table_structure = True
        default_models_dir = Path(settings.cache_dir) / "models"
        if pipeline_options.artifacts_path is None and default_models_dir.is_dir():
            pipeline_options.artifacts_path = default_models_dir
        if do_ocr:
            _configure_docling_ocr(pipeline_options)

        converter = DocumentConverter(
            format_options={
                InputFormat.PDF: PdfFormatOption(pipeline_options=pipeline_options)
            }
        )
        result = converter.convert(os.path.abspath(pdf_path))
        doc = result.document

        # Preferred: Docling v2 per-page export_to_markdown(page_no=1..N)
        pages_md: list[str] | None = None
        try:
            candidate = [
                clean_page_text(doc.export_to_markdown(page_no=p) or "")
                for p in range(1, num_pages + 1)
            ]
            if any(p.strip() for p in candidate):
                pages_md = candidate
        except TypeError:
            pages_md = None

        # Fallback: page_break_placeholder split
        if pages_md is None:
            marker = "\n<<<KAC_DOCLING_PAGE_BREAK>>>\n"
            try:
                full_md = doc.export_to_markdown(page_break_placeholder=marker)
            except TypeError:
                full_md = doc.export_to_markdown()
            parts = full_md.split(marker)
            if len(parts) == num_pages:
                pages_md = [clean_page_text(p) for p in parts]
            else:
                return None, f"docling_page_mismatch({len(parts)}!={num_pages})"

        if not any(p.strip() for p in pages_md):
            return None, "docling_empty"
        return pages_md, None
    except Exception as exc:
        print(
            f"  [warn] Docling failed on {os.path.basename(pdf_path)}: "
            f"{type(exc).__name__}: {exc}",
            file=sys.stderr,
        )
        return None, f"docling_failed:{type(exc).__name__}"


def ocr_page_images_with_ocrmac(page_obj: Any) -> str | None:
    """Fast macOS Apple Vision OCR directly on a scanned page's embedded images.

    Avoids running full Docling across 200+ text pages when only a handful of
    pages in a КП_*.pdf collection are scans.
    """
    if sys.platform != "darwin" or not python_module_available("ocrmac"):
        return None
    try:
        from PIL import Image
        from ocrmac import ocrmac
    except ImportError:
        return None

    chunks: list[str] = []
    try:
        imgs = list(page_obj.images)
    except Exception:
        return None

    for im_obj in imgs:
        try:
            img = Image.open(io.BytesIO(im_obj.data)).convert("RGB")
            w, h = img.size
            if max(w, h) < 250:
                continue  # skip tiny logos/icons
            rows = ocrmac.OCR(
                img,
                recognition_level="accurate",
                language_preference=["ru-RU", "en-US"],
            ).recognize()
            if not rows:
                continue
            # Vision bbox is (x, y, w, h) with y=0 at bottom -> sort top-to-bottom, left-to-right
            rows_sorted = sorted(
                rows,
                key=lambda item: (-round(item[2][1], 2), item[2][0]),
            )
            chunks.append("\n".join(txt for txt, _conf, _bbox in rows_sorted if txt))
        except Exception:
            continue

    return clean_page_text("\n\n".join(c for c in chunks if c.strip())) if chunks else ""


_EASYOCR_READER: Any = None


def ocr_page_images_with_tesseract(
    page_obj: Any,
    *,
    languages: str = "rus+eng",
) -> str | None:
    """Cross-platform Russian+English OCR on a scanned page's images via Tesseract CLI.

    Works on Windows, Linux, and macOS with zero extra Python packages beyond Pillow.
    """
    tesseract_bin = find_system_binary("tesseract")
    if not tesseract_bin:
        return None
    try:
        from PIL import Image
    except ImportError:
        return None

    chunks: list[str] = []
    try:
        imgs = list(page_obj.images)
    except Exception:
        return None

    for im_obj in imgs:
        try:
            img = Image.open(io.BytesIO(im_obj.data)).convert("RGB")
            if max(img.size) < 250:
                continue
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            res = subprocess.run(
                [tesseract_bin, "stdin", "stdout", "-l", languages],
                input=buf.getvalue(),
                capture_output=True,
                timeout=60,
            )
            if res.returncode == 0:
                txt = res.stdout.decode("utf-8", errors="replace").strip()
                if txt:
                    chunks.append(txt)
        except Exception:
            continue

    return clean_page_text("\n\n".join(chunks)) if chunks else ""


def ocr_page_images_with_easyocr(page_obj: Any) -> str | None:
    """Cross-platform Russian+English OCR on a scanned page's images via EasyOCR."""
    global _EASYOCR_READER
    if not python_module_available("easyocr"):
        return None
    try:
        import easyocr
        import numpy as np
        from PIL import Image
    except ImportError:
        return None

    try:
        imgs = list(page_obj.images)
    except Exception:
        return None

    chunks: list[str] = []
    for im_obj in imgs:
        try:
            img = Image.open(io.BytesIO(im_obj.data)).convert("RGB")
            if max(img.size) < 250:
                continue
            if _EASYOCR_READER is None:
                _EASYOCR_READER = easyocr.Reader(["ru", "en"], gpu=False, verbose=False)
            lines = _EASYOCR_READER.readtext(np.asarray(img), detail=0, paragraph=True)
            txt = "\n".join(str(ln) for ln in lines if ln)
            if txt.strip():
                chunks.append(txt)
        except Exception:
            continue

    return clean_page_text("\n\n".join(chunks)) if chunks else ""


def ocr_page_images(
    page_obj: Any,
    *,
    ocr_lang: str = "rus+eng",
) -> tuple[str | None, str]:
    """Run the best locally installed direct image OCR backend on a scanned page.

    Order:
      1. macOS: ocrmac (Apple Vision, ru-RU + en-US)
      2. All OS (Windows/Linux/macOS): Tesseract CLI (-l rus+eng)
      3. All OS: EasyOCR (ru + en)
    Returns (extracted_text_or_none, backend_name).
    """
    if sys.platform == "darwin" and python_module_available("ocrmac"):
        txt = ocr_page_images_with_ocrmac(page_obj)
        if is_usable_page_text(txt):
            return txt, "ocrmac"
    if find_system_binary("tesseract") is not None:
        txt = ocr_page_images_with_tesseract(page_obj, languages=ocr_lang)
        if is_usable_page_text(txt):
            return txt, "tesseract"
    if python_module_available("easyocr"):
        txt = ocr_page_images_with_easyocr(page_obj)
        if is_usable_page_text(txt):
            return txt, "easyocr"
    return None, ""


def ocr_pdf_with_ocrmypdf(
    pdf_path: str,
    *,
    languages: str = "rus+eng",
) -> tuple[str | None, tempfile.TemporaryDirectory | None]:
    """Run ocrmypdf --skip-text into a temporary copy for scanned-page recovery."""
    ocr_bin = find_system_binary("ocrmypdf")
    if not ocr_bin:
        return None, None
    tmp = tempfile.TemporaryDirectory(prefix="kac_ocr_")
    out_pdf = os.path.join(tmp.name, os.path.basename(pdf_path))
    try:
        res = subprocess.run(
            [
                ocr_bin,
                "--skip-text",
                "--language", languages,
                "--quiet",
                os.path.abspath(pdf_path),
                out_pdf,
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=600,
        )
        if res.returncode == 0 and os.path.exists(out_pdf):
            return out_pdf, tmp
        print(
            f"  [warn] ocrmypdf returned {res.returncode} on {os.path.basename(pdf_path)}: "
            f"{res.stderr.strip()[:200]}",
            file=sys.stderr,
        )
    except Exception as exc:
        print(f"  [warn] ocrmypdf failed: {type(exc).__name__}: {exc}", file=sys.stderr)
    tmp.cleanup()
    return None, None


# ---------------------------------------------------------------------------
# Preflight dependency report (--check)
# ---------------------------------------------------------------------------

def build_dependency_groups(platform: str | None = None) -> list[dict[str, Any]]:
    """Build OS-appropriate dependency groups for `--check` (macOS, Windows, Linux)."""
    plat = platform or sys.platform
    if plat == "win32":
        poppler_hint = "winget install oschwartz10612.Poppler  # затем добавьте Library\\bin в PATH"
        ocr_modules = [("easyocr", "easyocr")]
        ocr_system = [
            ("tesseract", "Tesseract OCR (rus)", "winget install UB-Mannheim.TesseractOCR  # выберите русский язык (rus)"),
            ("ocrmypdf", "ocrmypdf", "pip install ocrmypdf  # требует Tesseract и Ghostscript"),
        ]
        ocr_note = "распознавание русских сканов КП: Tesseract OCR, EasyOCR (pip install easyocr) или ocrmypdf"
    elif plat == "darwin":
        poppler_hint = "brew install poppler"
        ocr_modules = [("ocrmac", "ocrmac")]
        ocr_system = [
            ("tesseract", "Tesseract OCR", "brew install tesseract tesseract-lang"),
            ("ocrmypdf", "ocrmypdf", "brew install ocrmypdf tesseract-lang"),
        ]
        ocr_note = "распознавание русских сканов КП: ocrmac (Apple Vision), Tesseract OCR или ocrmypdf"
    else:
        poppler_hint = "sudo apt install poppler-utils"
        ocr_modules = [("easyocr", "easyocr")]
        ocr_system = [
            ("tesseract", "Tesseract OCR (rus)", "sudo apt install tesseract-ocr tesseract-ocr-rus"),
            ("ocrmypdf", "ocrmypdf", "sudo apt install ocrmypdf tesseract-ocr-rus"),
        ]
        ocr_note = "распознавание русских сканов КП: Tesseract OCR, EasyOCR или ocrmypdf"

    return [
        {
            "label": "kac-audit (базовые пакеты: закладки, печати/подписи, Excel)",
            "modules": [
                ("pypdf", "pypdf"),
                ("PIL", "pillow"),
                ("numpy", "numpy"),
                ("openpyxl", "openpyxl"),
            ],
            "any_of_modules": False,
            "required": True,
            "system": [],
            "note": "обязательны для индексации КП_*.pdf и сборки 5-вкладочного отчета Excel",
        },
        {
            "label": "PDF preflight / классификация (pdf-inspector)",
            "modules": [("pdf_inspector", "pdf-inspector>=1.15,<2")],
            "any_of_modules": True,
            "system": [],
            "note": "определяет сканы, сложные таблицы и битые кодировки до парсинга",
        },
        {
            "label": "PDF текстовая цепочка (--mode text и fallback)",
            "modules": [
                ("pypdf", "pypdf"),
                ("pdfminer", "pdfminer.six"),
            ],
            "any_of_modules": True,
            "any_tool_suffices": True,
            "required": True,
            "system": [
                ("pdftotext", "poppler", poppler_hint),
            ],
            "note": "нужен хотя бы один: pdftotext (быстрее и точнее с кириллицей) -> pypdf -> pdfminer.six",
        },
        {
            "label": "PDF метаданные и подсчёт изображений (poppler)",
            "modules": [],
            "any_of_modules": True,
            "system": [
                ("pdfinfo", "poppler", poppler_hint),
                ("pdfimages", "poppler", poppler_hint),
            ],
            "note": "ускоряют подсчёт страниц и встроенных изображений (есть fallback на pypdf)",
        },
        {
            "label": "PDF таблицы и вёрстка (--mode technical)",
            "modules": [("docling", "docling")],
            "any_of_modules": True,
            "system": [],
            "note": "экспорт таблиц КП в Markdown; без него идёт откат на текстовую цепочку",
        },
        {
            "label": "PDF OCR для сканов КП (--ocr)",
            "modules": ocr_modules,
            "any_of_modules": True,
            "any_tool_suffices": True,
            "system": ocr_system,
            "note": ocr_note,
        },
    ]


DEPENDENCY_GROUPS = build_dependency_groups()


def run_dependency_check(platform: str | None = None) -> int:
    """Print per-group PDF & kac-audit dependency report with OS-aware install hints."""
    plat = platform or sys.platform
    groups = build_dependency_groups(plat)
    print("kac-audit — проверка PDF-инструментов и зависимостей\n")
    print(f"Python: {sys.executable} ({plat})\n")

    missing_pip: list[str] = []
    missing_sys: list[tuple[str, str]] = []

    for group in groups:
        print(f"  {group['label']}")
        present_mod = []
        absent_mod = []
        for mod_name, pip_name in group["modules"]:
            ok = python_module_available(mod_name)
            (present_mod if ok else absent_mod).append(mod_name)
            print(f"      {'✓' if ok else '✗'} python: {pip_name}")
            if not ok:
                missing_pip.append(pip_name)
                hint = isolated_install_hint(mod_name)
                if hint:
                    print(f"        ↳ {hint}")

        present_sys = []
        absent_sys = []
        for cmd, pretty, hint in group["system"]:
            path = find_system_binary(cmd)
            ok = path is not None
            (present_sys if ok else absent_sys).append(cmd)
            loc = f" ({path})" if path else f" ({pretty})"
            print(f"      {'✓' if ok else '✗'} system: {cmd}{loc}")
            if not ok:
                missing_sys.append((pretty, hint))

        if group.get("any_tool_suffices"):
            satisfied = bool(present_mod) or bool(present_sys)
        else:
            if group["modules"]:
                satisfied = bool(present_mod) if group.get("any_of_modules") else not absent_mod
            else:
                satisfied = True
            if absent_sys:
                satisfied = False

        if satisfied:
            status = "ready"
        elif group.get("required"):
            status = "MISSING — требуется установка"
        else:
            status = "опционально (есть fallback)"
        print(f"      → {status} — {group['note']}\n")

    missing_pip = list(dict.fromkeys(missing_pip))
    missing_sys = list(dict.fromkeys(missing_sys))

    if not missing_pip and not missing_sys:
        print("Все базовые и опциональные PDF-инструменты установлены.")
        return 0

    print("Команды для установки недостающих компонентов:\n")
    if missing_pip:
        quoted = " ".join(f'"{p}"' if any(c in p for c in "<> ") else p for p in missing_pip)
        print(f"  {sys.executable} -m pip install {quoted}")
    for pretty, hint in missing_sys:
        print(f"  # {pretty}: {hint}")
    return 0
