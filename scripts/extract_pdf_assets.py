#!/usr/bin/env python3
"""Extract original questions and figures from a textbook PDF (e.g. Glencoe Study Guide).

Why this script exists
----------------------
The proven "use the book's own questions and figures" workflow renders PDF pages and
crops the figure regions directly, instead of redrawing charts with matplotlib or
rewriting questions. Cropped originals keep the book's authentic style and avoid
answer leakage from redrawn labels.

Usage
-----
1. Locate chapters: scans every page for "Chapter N" section-start patterns.
2. Render pages: high-resolution PNG of each page that contains figures.
3. Crop figures: pass crop regions in permille coordinates (0-1000), like
   the coordinates returned by a vision model reading the rendered page.
4. Clean residues: white-out leftover question numbers in the top-left of crops.

Examples
--------
# Render the pages of chapter 2 and 3 that contain figures (216 dpi)
python3 extract_pdf_assets.py "Chapter_02_Data_Analysis.pdf" --render-pages 4,6 -o crops/

# Crop regions from a rendered page (x1,y1,x2,y2 in permille)
python3 extract_pdf_assets.py crops/ch2_p4.png --crop 60,240,880,420 --name targets.png

# White-out the top-left corner (leftover question number) of crops
python3 extract_pdf_assets.py crops/state_a.png --whiteout 0,0,70,70

Typical coordinates come from reading the rendered page with a vision model:
it returns boxes as x1,y1,x2,y2 in permille, top-left origin.
"""

import argparse
import os
import re
import sys


def find_chapter_starts(pdf_path):
    """Return {page_1indexed: chapter_title} for pages beginning a chapter.

    Handles two text-layout flavors of PyMuPDF:
    - v1.21 (vertical): "CHAPTER\\n1\\nIntroduction to Chemistry"
    - v1.28+ (inline) : "CHAPTER 1 STUDY GUIDE FOR CONTENT MASTERY\\nTitle"
    The line right after "CHAPTER N" must be the chapter title — not a
    "Section x.y" line (section / "continued" pages) and not a TOC entry with
    dot leaders. Works on the full book PDF and on per-chapter PDFs.
    """
    import fitz
    doc = fitz.open(pdf_path)
    starts = {}
    for i in range(doc.page_count):
        text = doc[i].get_text("text", sort=True)
        first_lines = [l.strip() for l in text.strip().split("\n") if l.strip()][:14]
        joined = "\n".join(first_lines)
        m = re.search(r"(?i)CHAPTER\s*\n?\s*(\d+)\s*\n?\s*([^\n]+)", joined)
        if not m:
            continue
        title = m.group(2).strip()
        if title == "STUDY GUIDE FOR CONTENT MASTERY":
            # v1.28 inline header: the real chapter title is on the next line
            nxt = [l.strip() for l in joined[m.end():].split("\n") if l.strip()]
            title = nxt[0] if nxt else title
        if re.search(r"(?i)section", title):        # section/continued page
            continue
        if re.search(r"(?:\.\s*){3,}", title):      # TOC dot leaders
            continue
        starts[i + 1] = title
    doc.close()
    return starts


def render_pages(pdf_path, pages, out_dir, dpi=216):
    """Render selected 1-indexed pages to PNG at high resolution."""
    import fitz
    doc = fitz.open(pdf_path)
    os.makedirs(out_dir, exist_ok=True)
    mat = fitz.Matrix(dpi / 72, dpi / 72)
    paths = []
    for pno in pages:
        page = doc[pno - 1]
        pix = page.get_pixmap(matrix=mat, alpha=False)
        path = os.path.join(out_dir, f"page_{pno}.png")
        pix.save(path)
        paths.append((pno, path, pix.width, pix.height))
        print(f"rendered page {pno} -> {path} ({pix.width}x{pix.height})")
    doc.close()
    return paths


def crop_region(image_path, x1, y1, x2, y2, out_path, pad=15):
    """Crop a region given in permille coordinates (top-left origin).

    Permille matches the coordinate system returned by vision models reading
    rendered pages: x1,y1,x2,y2 each in 0-1000.
    """
    from PIL import Image
    img = Image.open(image_path)
    W, H = img.size
    px1 = max(0, int(x1 / 1000 * W) - pad)
    py1 = max(0, int(y1 / 1000 * H) - pad)
    px2 = min(W, int(x2 / 1000 * W) + pad)
    py2 = min(H, int(y2 / 1000 * H) + pad)
    if px2 <= px1 or py2 <= py1:
        raise ValueError(f"invalid crop region {x1},{y1},{x2},{y2} for {image_path}")
    cropped = img.crop((px1, py1, px2, py2))
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    cropped.save(out_path)
    print(f"cropped {image_path} -> {out_path} ({cropped.size[0]}x{cropped.size[1]})")
    return out_path


def whiteout(image_path, x1, y1, x2, y2):
    """Paint a region white (pixels). Used to remove leftover question numbers."""
    from PIL import Image, ImageDraw
    img = Image.open(image_path)
    d = ImageDraw.Draw(img)
    d.rectangle([x1, y1, x2, y2], fill=(255, 255, 255))
    img.save(image_path)
    print(f"whited-out {image_path} region ({x1},{y1})-({x2},{y2})")


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd")

    p1 = sub.add_parser("chapters", help="list chapter start pages")
    p1.add_argument("pdf")
    p1.add_argument("--json", action="store_true")

    p2 = sub.add_parser("render", help="render selected pages to PNG")
    p2.add_argument("pdf")
    p2.add_argument("--pages", required=True, help="comma list, e.g. 4,6")
    p2.add_argument("-o", "--out", default="crops")

    p3 = sub.add_parser("crop", help="crop a permille region from a rendered page")
    p3.add_argument("image")
    p3.add_argument("--region", required=True, help="x1,y1,x2,y2 in permille")
    p3.add_argument("-o", "--out", required=True)
    p3.add_argument("--pad", type=int, default=15)

    p4 = sub.add_parser("whiteout", help="paint a pixel region white")
    p4.add_argument("image")
    p4.add_argument("--region", required=True, help="x1,y1,x2,y2 in pixels")

    args = ap.parse_args()
    if args.cmd == "chapters":
        starts = find_chapter_starts(args.pdf)
        if args.json:
            import json
            print(json.dumps(starts, ensure_ascii=False, indent=2))
        else:
            for page, title in sorted(starts.items()):
                print(f"page {page}: {title}")
    elif args.cmd == "render":
        pages = [int(x) for x in args.pages.split(",")]
        render_pages(args.pdf, pages, args.out)
    elif args.cmd == "crop":
        x1, y1, x2, y2 = (int(x) for x in args.region.split(","))
        crop_region(args.image, x1, y1, x2, y2, args.out, pad=args.pad)
    elif args.cmd == "whiteout":
        x1, y1, x2, y2 = (int(x) for x in args.region.split(","))
        whiteout(args.image, x1, y1, x2, y2)
    else:
        ap.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()
