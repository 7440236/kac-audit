#!/usr/bin/env python3
"""Index КП_*.pdf collections: bookmarks, text layer, scan flags, and blue/violet stamp ink detection."""
import argparse
import io
import json
import os
import pypdf
import numpy as np
from PIL import Image


def detect_blue_stamp_or_sig(img_bytes):
    """Detect clusters of blue/indigo/violet ink typical of Russian stamps and wet-ink signatures."""
    try:
        im = Image.open(io.BytesIO(img_bytes)).convert("RGB")
        w, h = im.size
        if max(w, h) > 1200:
            scale = 1200 / max(w, h)
            im = im.resize((int(w * scale), int(h * scale)))
        arr = np.asarray(im, dtype=np.int16)
        r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
        blue_mask = (b - r > 30) & (b > 70) & (r < 200) & (g < 210)
        blue_px = int(blue_mask.sum())
        return blue_px, (w, h)
    except Exception:
        return 0, (0, 0)


def flatten_outline(reader, outline, depth=0):
    items = []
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


def main():
    parser = argparse.ArgumentParser(description="Index KP PDF collections for KAC audit.")
    parser.add_argument("--pdf-dir", required=True, help="Directory containing КП_*.pdf files")
    parser.add_argument("--out", required=True, help="Output JSON path (pdf_index.json)")
    args = parser.parse_args()

    result = {}
    for fn in sorted(os.listdir(args.pdf_dir)):
        if not fn.lower().endswith(".pdf"):
            continue
        path = os.path.join(args.pdf_dir, fn)
        reader = pypdf.PdfReader(path)
        outline = []
        try:
            outline = flatten_outline(reader, reader.outline)
        except Exception:
            pass
        pages_info = []
        text_pages = 0
        for idx, page in enumerate(reader.pages, 1):
            try:
                txt = page.extract_text() or ""
            except Exception:
                txt = ""
            txt_clean = " ".join(txt.split())
            if len(txt_clean) > 30:
                text_pages += 1
            img_count, total_blue_px, small_imgs = 0, 0, 0
            full_page_scan = False
            try:
                imgs = list(page.images)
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
            pages_info.append({
                "page": idx,
                "text_len": len(txt_clean),
                "text": txt[:4000],
                "img_count": img_count,
                "small_imgs": small_imgs,
                "full_page_scan": full_page_scan,
                "blue_px": total_blue_px,
            })
        result[fn] = {
            "num_pages": len(reader.pages),
            "text_pages": text_pages,
            "outline_count": len(outline),
            "outline": outline,
            "pages": pages_info,
        }
        print(f"{fn}: {len(reader.pages)} pages, {text_pages} text, {len(outline)} bookmarks")

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False)
    print(f"Saved PDF index: {args.out}")


if __name__ == "__main__":
    main()
