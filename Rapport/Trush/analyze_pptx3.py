# -*- coding: utf-8 -*-
"""Extract all text from slides 1 and 2 only."""
from pptx import Presentation

prs = Presentation('bike_rental_dashboard.pptx')

for i, slide in enumerate(prs.slides):
    if i >= 2:
        break
    print(f"\n{'='*80}")
    print(f"=== SLIDE {i+1} (layout: {slide.slide_layout.name}) ===")
    print(f"{'='*80}")
    for s in slide.shapes:
        print(f"\n  Shape: name={s.name!r}, type={s.shape_type}")
        print(f"    Position: left={s.left}, top={s.top}, w={s.width}, h={s.height}")
        if hasattr(s, 'image'):
            try:
                print(f"    [IMAGE] content_type={s.image.content_type}")
            except:
                pass
        if s.has_text_frame:
            for pi, para in enumerate(s.text_frame.paragraphs):
                runs_text = ''.join(r.text for r in para.runs)
                if runs_text.strip():
                    font_info = ""
                    if para.runs:
                        r0 = para.runs[0]
                        try:
                            color = r0.font.color.rgb if r0.font.color and r0.font.color.type else 'inherit'
                        except:
                            color = 'inherit'
                        font_info = f" [font={r0.font.name}, size={r0.font.size}, bold={r0.font.bold}, color={color}]"
                    print(f"    P{pi}: {runs_text!r}{font_info}")
        if hasattr(s, 'has_table') and s.has_table:
            print("    [TABLE]")
            for row in s.table.rows:
                cells = [c.text for c in row.cells]
                print(f"      {cells}")
