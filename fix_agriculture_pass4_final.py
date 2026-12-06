#!/usr/bin/env python3
"""Pass 4 (final): merge broken keywords line, verify everything.

The keywords line in the original file is split across two paragraphs:
    "Keywords: ...; drinking water and sanitation facilities;"
    "                          climate adaptation; rural household livelihood resilience"
This script merges them, then runs the full verification sweep:
zip integrity + absent-list + present-list checks.
"""
import docx
import zipfile
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = '/Users/chengyiming/ComateProjects/清华nlp/agriculture_revised.docx'

# ---------- helper: same edit primitives as earlier passes ----------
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

# ---------- merge keywords continuation ----------
paras = list(body.iter(WP))
for i, p in enumerate(paras):
    t = para_text(p)
    if t.strip().startswith('Keywords:') and i + 1 < len(paras):
        cont = para_text(paras[i + 1]).strip()
        if cont and not cont.startswith('Keywords'):
            merged = t.rstrip() + ' ' + cont
            set_para_text(p, merged)
            paras[i + 1].getparent().remove(paras[i + 1])
            print('keywords merged:', merged)
            break

doc.save(PATH)
print('saved after keywords merge')

# ---------- final verification sweep ----------
print('\n===== FINAL VERIFICATION =====')
print('zip integrity:', 'OK' if zipfile.ZipFile(PATH).testzip() is None else 'BAD')
doc = docx.Document(PATH)
full = '\n'.join(para_text(p) for p in doc.element.body.iter(WP))
print('total chars:', len(full))

must_absent = [
    'WBGT', '(Tw)', 'generalized margin', 'Dense Margin', 'Generalized Marginal',
    'Number of Toilets', 'Number of Restrooms', 'Toilet Usage',
    'Figure A', 'Figure B', 'column (2) of Table 2',
    '0.0112 per', '0.0181',
    'temperatH3a', 'positive tIf', 'core estTo', 'x indooT',
    'as follows. as follows', 'exposure cTable', 'Secondly，',
    'hospitalisation', 'Wet-Bulb Globe',
    'Temperature outliers +', 'Temperature anomaly on the 28th',
    'Normalized temperature anomaly', 'Temperature outliers were',
    'wet bulb globe',
]
must_present = [
    '0.0105', '0.0175', '0.082', 'semi-elasticity', 'extensive margin',
    'Intensive margin', 'Panel A', 'Panel B', 'Research Gaps',
    '3. Materials and Methods', '5.3 Policy Implications',
    'provincial level for the IV',
    'descriptive rather than a formal causal mediation',
    '13. Qi, J.', '14. Zhang, Y.',
    'household and year fixed effects, province-year linear trends',
    'Stull [31]', 'wet-bulb temperature',
    'drinking water and sanitation facilities; climate adaptation',
]
ok = True
for k in must_absent:
    if k in full:
        print('FAIL still present:', k); ok = False
for k in must_present:
    if k not in full:
        print('FAIL missing:', k); ok = False
print('ALL CHECKS PASSED' if ok else 'CHECKS FAILED')
