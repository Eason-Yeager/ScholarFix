#!/usr/bin/env python3
"""Pass 3: residual fixes after pass 1+2.
- drop the temporary (Tw) abbreviation entirely (pass1 introduced it as a bridge)
- rewrite Table 16 note without "Tw"
- fix the last "Temperature outliers were ..." sentence in 4.6.5
"""
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = '/Users/chengyiming/ComateProjects/清华nlp/agriculture_revised.docx'
doc = docx.Document(PATH)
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
    """Collapse paragraph into its first run with new text, preserving that run's rPr."""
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
    # remove "(Tw)" abbreviation everywhere; keep plain "wet-bulb temperature"
    ("wet-bulb temperature (Tw)", "wet-bulb temperature"),
    ("Exposure (Tw)", "Exposure"),
    # Table 16 note: spell out instead of "Tw refers to ..."
    ("Tw refers to the 28-day moving average wet-bulb temperature calculated from ERA5 temperature and relative humidity using the Stull [31] approximation.",
     "Wet-bulb temperature refers to the 28-day moving average wet-bulb temperature calculated from ERA5 temperature and relative humidity using the Stull [31] approximation."),
    # last "Temperature outliers" leftover in 4.6.5 discussion
    ("Temperature outliers were positively correlated with per capita income",
     "The 28-day temperature anomaly was positively correlated with per capita income"),
]

paras = list(body.iter(WP))
for old, new in R:
    n = 0
    for p in paras:
        t = para_text(p)
        if old in t:
            if set_para_text(p, t.replace(old, new)):
                n += 1
    print(f'{old[:50]!r}: {n} hit(s)')

doc.save(PATH)
print('saved:', PATH)

# verify no stray Tw / WBGT remains
doc2 = docx.Document(PATH)
full = '\n'.join(para_text(p) for p in doc2.element.body.iter(WP))
print('stray "Tw":', full.count('Tw'), ' stray "WBGT":', full.count('WBGT'))
