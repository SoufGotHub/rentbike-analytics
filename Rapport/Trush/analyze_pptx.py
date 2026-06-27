# -*- coding: utf-8 -*-
"""Extract all text from the PPTX for analysis."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
import json

prs = Presentation('bike_rental_dashboard.pptx')

for i, slide in enumerate(prs.slides):
    print(f"\n{'='*80}")
    print(f"=== SLIDE {i+1} (layout: {slide.slide_layout.name}) ===")
    print(f"{'='*80}")
    for s in slide.shapes:
        print(f"\n  Shape: name={s.name!r}, type={s.shape_type}")
        print(f"    Position: left={s.left}, top={s.top}, w={s.width}, h={s.height}")
        if hasattr(s, 'image'):
            print(f"    [IMAGE] content_type={s.image.content_type}")
        if s.has_text_frame:
            for pi, para in enumerate(s.text_frame.paragraphs):
                runs_text = ''.join(r.text for r in para.runs)
                if runs_text.strip():
                    font_info = ""
                    if para.runs:
                        r0 = para.runs[0]
                        font_info = f" [font={r0.font.name}, size={r0.font.size}, bold={r0.font.bold}, color={r0.font.color.rgb if r0.font.color and r0.font.color.type else 'inherit'}]"
                    print(f"    P{pi}: {runs_text!r}{font_info}")
