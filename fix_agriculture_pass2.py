#!/usr/bin/env python3
"""Second pass: entities already decoded by pass 1; fix remaining items."""
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = docx.Document('/Users/chengyiming/ComateProjects/清华nlp/agriculture_revised.docx')
body = doc.element.body
WP, WR, WT = qn('w:p'), qn('w:r'), qn('w:t')

def para_text(p):
    return ''.join(t.text or '' for t in p.iter(WT))

def unsafe(p):
    for tag in ('w:fldSimple', 'm:oMath', 'w:object', 'w:drawing', 'w:instrText'):
        if next(p.iter(qn(tag)), None) is not None:
            return True
    return False

def set_para_text(p, new):
    if unsafe(p):
        return False
    runs = p.findall(WR)
    first = None
    for r in runs:
        if r.find(WT) is not None or r.find(qn('w:rPr')) is not None:
            first = r
            break
    if first is None:
        first = OxmlElement('w:r')
        p.insert(0, first)
    for r in runs:
        if r is not first:
            p.remove(r)
    for t in list(p.iter(WT)):
        if t.getparent() is not first:
            t.text = ''
    t = first.find(WT)
    if t is None:
        t = OxmlElement('w:t')
        first.append(t)
    t.set(qn('xml:space'), 'preserve')
    t.text = new
    return True

R = [
("with an estimated coefficient of 0.045 for ln(OOP+1).In contrast",
 "with an estimated semi-elasticity of 0.045 for ln(OOP + 1), corresponding to approximately a 4.5% increase in out-of-pocket medical expenditure. In contrast"),
("there is a 4.5% increase in short-term precautionary OOP medical expenditure (ln(OOP+1) coefficient = 0.045, p < 0.01)",
 "there is a 4.5% increase in short-term precautionary out-of-pocket medical expenditure (semi-elasticity: ln(OOP + 1) coefficient = 0.045, p < 0.01)"),
("(generalized margin, p < 0.01)", "(extensive margin, p < 0.01)"),
("Generalized Marginal—Pr(OOP > 0), Logit Marginal Effect", "Extensive margin — Pr(OOP > 0), logit marginal effect"),
("Dense Margin — ln(OOP + 1) | OOP > 0", "Intensive margin — ln(OOP + 1) | OOP > 0"),
("However, the wet-bulb temperature (Tw) analysis indicated that the combined effect of heat and humidity is more strongly associated",
 "However, the wet-bulb temperature analysis indicated that the combined effect of heat and humidity is more strongly associated"),
("However, the wet-bulb temperature (Tw) analysis indicated", "However, the wet-bulb temperature analysis indicated"),
("28-Day Average Wet-Bulb Temperature (Tw)", "28-day average wet-bulb temperature"),
("28-Day Wet-Bulb Temperature (Tw), °C", "28-day wet-bulb temperature, °C"),
("Household Healthcare Burden Under Wet-Bulb Temperature (Tw) Exposure",
 "Household Healthcare Burden Under Wet-Bulb Temperature Exposure"),
("under conditions of high humidity and temperature, sanitation facilities could nearly offset the increase in medical costs. In rural contexts, sanitation facilities are therefore not merely general public infrastructure; they are targeted adaptive assets that can disrupt pathogen transmission pathways activated by the combination of high temperature and humidity.",
 "under conditions of high humidity and temperature, sanitation facilities could largely offset the temperature-related increase in medical costs. In rural contexts, sanitation facilities are therefore not merely general public infrastructure; they are targeted adaptive assets that can disrupt pathogen transmission pathways activated by the combination of high temperature and humidity."),
("Results based on Tw, a measure of temperature and relative humidity, further indicate",
 "Results based on wet-bulb temperature, a measure combining temperature and relative humidity, further indicate"),
("WBGT analysis indicated", "wet-bulb temperature analysis indicated"),
]

paras = list(body.iter(WP))
missed = []
for old, new in R:
    hits = 0
    for p in paras:
        txt = para_text(p)
        if old in txt:
            if set_para_text(p, txt.replace(old, new)):
                hits += 1
    if hits == 0:
        missed.append(old[:60])
print(f'pass2 applied: {len(R)-len(missed)}/{len(R)}')
for m in missed:
    print('  MISSED:', m)

# verify no stray WBGT remains
stray = [pt(p) for p in paras if 'WBGT' in para_text(p)]
print('stray WBGT paragraphs:', len(stray))
for s in stray[:5]:
    print('  ', s[:120])

doc.save('/Users/chengyiming/ComateProjects/清华nlp/agriculture_revised.docx')
print('saved')
