# -*- coding: utf-8 -*-
"""Verify the improved PPTX - check all text for remaining issues."""
import sys, os
os.environ['PYTHONUTF8'] = '1'

from pptx import Presentation

prs = Presentation('bike_rental_dashboard_improved.pptx')

print("VERIFICATION OF IMPROVED PPTX")
print("=" * 60)

issues = []
for i, slide in enumerate(prs.slides):
    print(f"\n--- Slide {i+1} ---")
    for s in slide.shapes:
        if not s.has_text_frame:
            continue
        for pi, para in enumerate(s.text_frame.paragraphs):
            text = ''.join(r.text for r in para.runs)
            if not text.strip():
                continue
            # Check for corrupted chars
            if '\ufffd' in text:
                issues.append(f"Slide {i+1}, {s.name}, P{pi}: CORRUPTED CHAR in: {text[:80]}")
                print(f"  [ISSUE] {s.name} P{pi}: {text[:80]}")
            else:
                # Print abbreviated
                print(f"  OK {s.name} P{pi}: {text[:80]}...")

print(f"\n{'='*60}")
if issues:
    print(f"ISSUES FOUND: {len(issues)}")
    for iss in issues:
        print(f"  - {iss}")
else:
    print("NO ISSUES FOUND - All text is clean!")
