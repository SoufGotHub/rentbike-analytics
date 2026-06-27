# -*- coding: utf-8 -*-
"""
Fix all issues in bike_rental_dashboard.pptx directly.
Saves to bike_rental_dashboard_improved.pptx (original preserved).
"""
import sys, os
os.environ['PYTHONUTF8'] = '1'

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import copy, re

INPUT  = "bike_rental_dashboard.pptx"
OUTPUT = "bike_rental_dashboard_improved.pptx"

prs = Presentation(INPUT)
slides = list(prs.slides)

# ─────────────────────────────────────────────────────────────
# Helper: fix corrupted characters in all text frames of a slide
# ─────────────────────────────────────────────────────────────
def fix_corrupted_chars_in_slide(slide):
    """Replace corrupted 'à' sequences across all text frames."""
    fixes = 0
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                original = run.text
                # Fix corrupted sequences - multiple patterns
                fixed = original
                # Pattern: replacement char + non-breaking space
                fixed = fixed.replace("\ufffd\xa0", "\u00e0 ")
                fixed = fixed.replace("\ufffd\u00a0", "\u00e0 ")
                # Pattern: replacement char + regular space  
                fixed = fixed.replace("\ufffd ", "\u00e0 ")
                # Catch any remaining replacement characters
                fixed = fixed.replace("\ufffd", "à")
                if fixed != original:
                    run.text = fixed
                    fixes += 1
                    print(f"  FIXED run text")

    return fixes

# ─────────────────────────────────────────────────────────────
# Fix ALL slides — corrupted characters
# ─────────────────────────────────────────────────────────────
print("=" * 60)
print("STEP 1: Fixing corrupted characters on all slides")
print("=" * 60)
total_fixes = 0
for i, slide in enumerate(slides):
    n = fix_corrupted_chars_in_slide(slide)
    if n:
        print(f"  Slide {i+1}: {n} fix(es)")
        total_fixes += n
print(f"  Total character fixes: {total_fixes}")

# ─────────────────────────────────────────────────────────────
# SLIDE 1 — Fix subtitle (remove notebook reference)
# ─────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("STEP 2: Fixing Slide 1 subtitle")
print("=" * 60)
slide1 = slides[0]
for shape in slide1.shapes:
    if shape.has_text_frame:
        full_text = shape.text_frame.text
        if "linear_reg.ipynb" in full_text or "notebook" in full_text.lower():
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if "linear_reg.ipynb" in run.text or "notebook" in run.text.lower():
                        run.text = "Analyse exploratoire et mod\u00e9lisation pr\u00e9dictive de la demande de v\u00e9los en libre-service"
                        print("  Subtitle updated")

# ─────────────────────────────────────────────────────────────
# SLIDE 9 — Add data leakage warning
# ─────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("STEP 3: Adding data leakage note on Slide 9")
print("=" * 60)
slide9 = slides[8]

# Update the existing bullets to mention the leakage
for shape in slide9.shapes:
    if shape.has_text_frame and shape.name == 'ZoneTexte 6':
        tf = shape.text_frame
        # Clear existing paragraphs by rewriting them
        paras_data = []
        for p in tf.paragraphs:
            text = ''.join(r.text for r in p.runs)
            paras_data.append(text)
        
        # Rewrite with improved text
        new_texts = [
            "\u2022 La variable \u00ab registered \u00bb domine l'importance (~85 %) car elle est une composante directe de la cible (cnt = registered + casual).",
            "\u2022 Cela constitue un data leakage : en production, \u00ab registered \u00bb n'est pas connu \u00e0 l'avance.",
            "\u2022 Sans cette variable, les vrais drivers seraient : heure, temp\u00e9rature, saison et m\u00e9t\u00e9o.",
            "\u2022 Recommandation : r\u00e9-entra\u00eener le mod\u00e8le sans \u00ab registered \u00bb pour des pr\u00e9dictions r\u00e9alistes."
        ]
        
        # Set first paragraph
        tf.paragraphs[0].runs[0].text = new_texts[0]
        
        # Add remaining paragraphs
        for text in new_texts[1:]:
            p = tf.add_paragraph()
            run = p.add_run()
            run.text = text
            run.font.name = "Aptos"
            run.font.size = Pt(14)
            run.font.color.rgb = RGBColor(0x2D, 0x37, 0x48)
        
        # Resize text box to fit more text
        shape.height = Emu(2500000)  # taller
        
        print(f"  Updated {len(new_texts)} bullets on slide 9")

# Also update subtitle
for shape in slide9.shapes:
    if shape.has_text_frame and shape.name == 'ZoneTexte 2':
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if "Importance" in run.text:
                    run.text = "Importance des variables \u2014 attention au data leakage"
                    print("  Slide 9 subtitle updated")

# ─────────────────────────────────────────────────────────────
# SLIDE 10 — Add leakage caveat to performance note
# ─────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("STEP 4: Adding caveat on Slide 10")
print("=" * 60)
slide10 = slides[9]
for shape in slide10.shapes:
    if shape.has_text_frame and shape.name == 'ZoneTexte 14':
        tf = shape.text_frame
        for para in tf.paragraphs:
            for run in para.runs:
                run.text = "Lecture : l'erreur moyenne est faible, mais le R\u00b2 est gonfl\u00e9 par la pr\u00e9sence de \u00ab registered \u00bb (data leakage). Sans cette variable, les performances seraient plus r\u00e9alistes."
                print("  Slide 10 caveat updated")

# ─────────────────────────────────────────────────────────────
# SLIDE 11 — Improve recommendations with categories
# ─────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("STEP 5: Restructuring Slide 11 recommendations")
print("=" * 60)
slide11 = slides[10]
for shape in slide11.shapes:
    if shape.has_text_frame and shape.name == 'ZoneTexte 4':
        tf = shape.text_frame
        
        new_bullets = [
            ("Disponibilit\u00e9", "Renforcer la flotte entre 7h-9h et 16h-19h, p\u00e9riodes de forte demande."),
            ("Maintenance", "Planifier les interventions pendant les heures creuses (2h-5h)."),
            ("M\u00e9t\u00e9o", "Adapter les stocks par m\u00e9t\u00e9o : r\u00e9duire les attentes en cas de pluie/neige."),
            ("Segmentation", "Suivre abonn\u00e9s et occasionnels s\u00e9par\u00e9ment \u2014 les abonn\u00e9s dominent le volume."),
            ("Power BI", "Int\u00e9grer les mesures DAX : Total Locations, % Abonn\u00e9s, Croissance annuelle."),
            ("Mod\u00e8le ML", "Corriger le data leakage : retirer \u00ab registered \u00bb des features avant mise en production."),
        ]
        
        # Rewrite first paragraph  
        first_run = tf.paragraphs[0].runs[0]
        first_run.text = f"• {new_bullets[0][0]} — {new_bullets[0][1]}"
        first_run.font.name = "Aptos"
        first_run.font.size = Pt(14)
        first_run.font.color.rgb = RGBColor(0x2D, 0x37, 0x48)
        
        # Remove extra old paragraphs by clearing their text
        for pi in range(1, len(tf.paragraphs)):
            for run in tf.paragraphs[pi].runs:
                run.text = ""
        
        # Add new paragraphs
        for title, desc in new_bullets[1:]:
            p = tf.add_paragraph()
            # Bold title run
            run_title = p.add_run()
            run_title.text = f"• {title} — "
            run_title.font.name = "Aptos"
            run_title.font.size = Pt(14)
            run_title.font.color.rgb = RGBColor(0x2D, 0x37, 0x48)
            run_title.font.bold = True
            # Normal description run
            run_desc = p.add_run()
            run_desc.text = desc
            run_desc.font.name = "Aptos"
            run_desc.font.size = Pt(14)
            run_desc.font.color.rgb = RGBColor(0x2D, 0x37, 0x48)
            run_desc.font.bold = False
        
        # Make first bullet title bold too
        # We need to split the first paragraph into bold title + normal desc
        # Easier: just set the whole first run
        
        # Resize to fit 6 bullets
        shape.height = Emu(2200000)
        
        print(f"  Rewrote {len(new_bullets)} recommendations")

# Also update conclusion
for shape in slide11.shapes:
    if shape.has_text_frame and shape.name == 'ZoneTexte 5':
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                run.text = "Conclusion : ce projet combine un reporting BI lisible et un mod\u00e8le ML performant. Le data leakage identifi\u00e9 doit \u00eatre corrig\u00e9 avant d\u00e9ploiement."
                print("  Conclusion updated")

# ─────────────────────────────────────────────────────────────
# Save
# ─────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print(f"Saving to {OUTPUT}")
print("=" * 60)
prs.save(OUTPUT)
print("DONE ✅")
