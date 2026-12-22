#!/usr/bin/env python3
# Abdel-Daim SPLE Quiz Skill. Created by Mohamed Abdel-Daim. Explain all four, recall none.
"""Build editable PowerPoint decks from a question sheet.
Usage: make_pptx.py FILE.xlsx "Subject" [--sample] [--out DIR]"""
import argparse, pathlib, sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches, Pt
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from check_questions import load, check

NAVY, TEAL, WHITE = RGBColor(10, 32, 54), RGBColor(16, 120, 130), RGBColor(255, 255, 255)
GREEN, GOLD, GREY = RGBColor(22, 130, 70), RGBColor(240, 190, 70), RGBColor(60, 70, 85)
# 13.333 x 7.5 in slide: nothing below 6.0 in (lowest 20% is kept for subtitles).

def slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
    return s

def brand(s):
    box(s, .6, 5.72, 12.1, .28, "Abdel-Daim SPLE Quiz Skill  |  © 2026 Mohamed M. Abdel-Daim", 11, color=GOLD)

def box(s, x, y, w, h, text, size, fill=None, color=WHITE, bold=False):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.line.fill.background()
    if fill is None: sh.fill.background()
    else: sh.fill.solid(); sh.fill.fore_color.rgb = fill
    tf = sh.text_frame; tf.word_wrap = True
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line; p.alignment = 1
        p.font.size = Pt(size); p.font.bold = bold; p.font.color.rgb = color
    return sh

def auto_advance(s, ms):
    s._element.insert_element_before(
        parse_xml(f'<p:transition {nsdecls("p")} advTm="{ms}"/>'), "p:timing", "p:extLst")

def countdown(s, shape, ms=5000):
    """Bar wipes away over 5 s, starting automatically."""
    i = shape.shape_id
    s._element.insert_element_before(parse_xml(f'''<p:timing {nsdecls("p")}><p:tnLst><p:par>
<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="5" presetID="22" presetClass="exit" presetSubtype="8" fill="hold" grpId="0" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:animEffect transition="out" filter="wipe(left)"><p:cBhvr><p:cTn id="6" dur="{ms}"/><p:tgtEl><p:spTgt spid="{i}"/></p:tgtEl></p:cBhvr></p:animEffect>
<p:set><p:cBhvr><p:cTn id="7" dur="1" fill="hold"><p:stCondLst><p:cond delay="{ms-1}"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{i}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="{i}" grpId="0" animBg="1"/></p:bldLst></p:timing>'''), "p:extLst")

def question(prs, subject, n, total, q, reveal):
    s = slide(prs)
    box(s, .6, .25, 12.1, .5, f"{subject}  |  Question {n} of {total}", 18, color=GOLD)
    box(s, .6, .85, 12.1, 1.35, q["stem"], 28, bold=True)
    for i, k in enumerate("ABCD"):
        fill = TEAL if not reveal else (GREEN if k == q["answer"] else GREY)
        box(s, .6 + (i % 2) * 6.15, 2.35 + (i // 2) * 1.05, 5.95, .9, f"{k}.  {q[k]}", 24, fill)
    if reveal:
        text = q["explain_correct"] + "\n" + "\n".join(
            f"{k}: {q['why_'+k]}" for k in "ABCD" if k != q["answer"])
        box(s, .6, 4.4, 12.1, 1.3, text, 16)
        s.notes_slide.notes_text_frame.text = (
            f"The correct answer is {q['answer']}, {q[q['answer']]}. {text}\nReference: {q['reference']}")
    else:
        bar = box(s, .6, 4.75, 12.1, .28, "", 8, GOLD)
        countdown(s, bar)
        auto_advance(s, 5000)
        s.notes_slide.notes_text_frame.text = q["stem"]

def deck(subject, qs, part, first, total, score_max, path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = slide(prs)
    box(s, .6, 1.3, 12.1, 2, f"SPLE {subject} Questions – Part {part}", 44, bold=True)
    box(s, .6, 3.8, 12.1, 1, "Keep your score. You have 5 seconds for each question.", 24, color=GOLD)
    box(s, .6, 4.9, 12.1, .5, "Unofficial practice questions. Not affiliated with SCFHS.", 16)
    for n, q in enumerate(qs, first):
        question(prs, subject, n, total, q, False)
        question(prs, subject, n, total, q, True)
    s = slide(prs)
    carry = "\nCarry your score into Part 2." if part == 1 and score_max < total else ""
    box(s, .6, 1.3, 12.1, 3, f"Your score: ___ / {score_max}\nWrite it in the comments.{carry}", 40, bold=True)
    s = slide(prs)
    refs = list(dict.fromkeys(q["reference"] for q in qs))
    box(s, .6, .3, 12.1, .6, "References", 28, color=GOLD, bold=True)
    box(s, .6, 1.0, 12.1, 3.7, "\n".join(refs), 14 if len(refs) <= 10 else 10)
    box(s, .6, 4.75, 12.1, .95, "Unofficial SPLE-style practice questions; not affiliated with the exam body.\n"
        "Educational content only; it does not replace specialist consultation.", 16, color=GOLD)
    for s in prs.slides: brand(s)
    prs.save(path)
    print("Saved", path)

if __name__ == "__main__":
    a = argparse.ArgumentParser()
    a.add_argument("sheet"); a.add_argument("subject")
    a.add_argument("--sample", action="store_true"); a.add_argument("--out", default=".")
    x = a.parse_args()
    qs = load(x.sheet)
    errs = check(qs, x.sample)
    if errs: sys.exit("Fix the sheet first:\n" + "\n".join(errs))
    out = pathlib.Path(x.out); out.mkdir(parents=True, exist_ok=True)
    name = x.subject.replace(" ", "-")
    if x.sample:
        deck(x.subject, qs, 1, 1, len(qs), len(qs), out / f"SPLE-{name}-sample.pptx")
    else:
        deck(x.subject, qs[:15], 1, 1, 30, 15, out / f"SPLE-{name}-Part-1.pptx")
        deck(x.subject, qs[15:], 2, 16, 30, 30, out / f"SPLE-{name}-Part-2.pptx")
