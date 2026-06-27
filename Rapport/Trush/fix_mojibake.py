# -*- coding: utf-8 -*-
"""
Fix remaining encoding issues in the improved PPTX.
Handle double-encoded UTF-8 characters (Mojibake).
"""
import sys, os
os.environ['PYTHONUTF8'] = '1'

from pptx import Presentation
from pptx.util import Emu

INPUT  = "bike_rental_dashboard_improved.pptx"
OUTPUT = "bike_rental_dashboard_improved.pptx"  # overwrite

prs = Presentation(INPUT)
slides = list(prs.slides)

# Mojibake fix table: double-encoded UTF-8 read as Latin-1
MOJIBAKE_MAP = {
    '\u00c3\u00a9': '\u00e9',  # é
    '\u00c3\u00a8': '\u00e8',  # è
    '\u00c3\u00aa': '\u00ea',  # ê
    '\u00c3\u00ab': '\u00eb',  # ë
    '\u00c3\u00a0': '\u00e0',  # à
    '\u00c3\u00a2': '\u00e2',  # â
    '\u00c3\u00ae': '\u00ee',  # î
    '\u00c3\u00af': '\u00ef',  # ï
    '\u00c3\u00b4': '\u00f4',  # ô
    '\u00c3\u00b9': '\u00f9',  # ù
    '\u00c3\u00bb': '\u00fb',  # û
    '\u00c3\u00bc': '\u00fc',  # ü
    '\u00c3\u00a7': '\u00e7',  # ç
    '\u00c3\u0089': '\u00c9',  # É
    '\u00c3\u0088': '\u00c8',  # È
    '\u00c3\u008a': '\u00ca',  # Ê
    '\u00c3\u0080': '\u00c0',  # À
    '\u00c2\u00b2': '\u00b2',  # ²
    '\u00c2\u00ab': '\u00ab',  # «
    '\u00c2\u00bb': '\u00bb',  # »
    '\u00e2\u0080\u0099': '\u2019',  # '
    '\u00e2\u0080\u0093': '\u2013',  # –
    '\u00e2\u0080\u0094': '\u2014',  # —
    '\u00e2\u0080\u00a2': '\u2022',  # •
    '\u00e2\u0080\u009c': '\u201c',  # "
    '\u00e2\u0080\u009d': '\u201d',  # "
    '\u00e2\u0086\u0092': '\u2192',  # →
    '\u00c2\u00a0': '\u00a0',  # non-breaking space
}

def fix_mojibake(text):
    """Try to fix double-encoded UTF-8 text."""
    fixed = text
    for bad, good in MOJIBAKE_MAP.items():
        fixed = fixed.replace(bad, good)
    return fixed

# Scan and fix all slides
total_fixes = 0
for i, slide in enumerate(slides):
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                original = run.text
                fixed = fix_mojibake(original)
                if fixed != original:
                    run.text = fixed
                    total_fixes += 1
                    print(f"  Slide {i+1} {shape.name}: fixed mojibake")

print(f"\nTotal mojibake fixes: {total_fixes}")

prs.save(OUTPUT)
print("Saved!")
