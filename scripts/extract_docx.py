# -*- coding: utf-8 -*-
"""
extract_docx.py — Pull text and images out of a source exam .docx so you can read
the problems/solutions and reuse the figures in the handout.

A .docx is a zip. This avoids extra dependencies (no pandoc / python-docx needed
for extraction) and, importantly, surfaces a gotcha:

    Equations pasted as OMML/MathType OLE objects do NOT come through as text.
    In flattened extraction their values may be missing or show up as stray
    tokens like "false". When you see that, open the source in Word/WPS and read
    those numbers visually — do not trust the extracted text for those spots.

Usage:
    python extract_docx.py "source.docx" --out-dir extracted/
Produces:
    extracted/text.txt     one line per paragraph, in document order
    extracted/img/*        every embedded image (image1.png, image2.jpeg, ...)

The text.txt is for YOU to read and copy problem stems / answers from. The images
go straight into the handout via Handout.image(name, width_cm).
"""
import argparse
import html
import os
import re
import zipfile


def extract(src, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    img_dir = os.path.join(out_dir, 'img')
    os.makedirs(img_dir, exist_ok=True)

    z = zipfile.ZipFile(src)

    # ---- text, one line per <w:p> ----
    data = z.read('word/document.xml').decode('utf-8', errors='replace')
    paras = re.split(r'(?=<w:p[ >])', data)
    lines = []
    for p in paras:
        t = html.unescape(re.sub(r'<[^>]+>', '', p)).strip()
        if t:
            lines.append(t)
    text_path = os.path.join(out_dir, 'text.txt')
    with open(text_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))

    # ---- images ----
    n_img = 0
    for name in z.namelist():
        if name.startswith('word/media/'):
            base = os.path.basename(name)
            if not base:
                continue
            with open(os.path.join(img_dir, base), 'wb') as f:
                f.write(z.read(name))
            n_img += 1

    flagged = sum(1 for l in lines if 'false' in l)
    print("text  -> %s  (%d paragraphs)" % (text_path, len(lines)))
    print("images-> %s  (%d files)" % (img_dir, n_img))
    if flagged:
        print("WARNING: %d line(s) contain 'false' — likely embedded equation objects. "
              "Read those values from the original in Word/WPS." % flagged)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', help='source .docx path')
    ap.add_argument('--out-dir', default='extracted', help='output directory (default: extracted/)')
    args = ap.parse_args()
    extract(args.source, args.out_dir)
