"""
Table 14.1.4.1.p3m — Demographics and Baseline Characteristics
All Randomized Population (Phase 2 cross-over subjects)

Inputs : data/Combined_Datasets.xlsx  (DM sheet)
         data/RAND.xlsx               (RAND sheet)
Output : output/t1dm.docx

Run    : python3 run_t1dm.py
"""

import os
import pandas as pd
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Paths ─────────────────────────────────────────────────────────────────
BASE   = os.path.dirname(os.path.abspath(__file__))
DM_FILE   = os.path.join(BASE, 'data', 'Combined_Datasets.xlsx')
RAND_FILE = os.path.join(BASE, 'data', 'RAND.xlsx')
OUT_FILE  = os.path.join(BASE, 'output', 't1dm.docx')
os.makedirs(os.path.join(BASE, 'output'), exist_ok=True)

FONT = 'Courier New'
FONT_SIZE = Pt(10)

# ── Load data ─────────────────────────────────────────────────────────────
dm   = pd.read_excel(DM_FILE,   sheet_name='DM')
rand = pd.read_excel(RAND_FILE, sheet_name='RAND')

# Population: Phase 2 subjects with explicit Sequence assignment
rand_seq = rand[rand['SEQUENCE'].notna()][['SUBJECTID', 'SEQUENCE']].copy()
df = rand_seq.merge(
    dm[['SUBJECTID', 'AGE', 'SEX_STD',
        'RACEA', 'RACEB', 'RACEC', 'RACED', 'RACEE', 'RACEO', 'RACENR', 'RACEU',
        'ETHNIC', 'ETHNIC_STD']],
    on='SUBJECTID', how='left'
)

groups = {
    'A': df[df['SEQUENCE'] == 'Sequence A'],
    'B': df[df['SEQUENCE'] == 'Sequence B'],
    'T': df,
}
N = {g: len(d) for g, d in groups.items()}

# ── Stat helpers ──────────────────────────────────────────────────────────
def fp(n, N):
    return '0' if n == 0 else f'{n} ({n / N * 100:.1f})'

def age_cat(series, lo, hi):
    if lo is None: return series < hi
    if hi is None: return series >= lo
    return (series >= lo) & (series < hi)

def stat(fn):
    return {g: fn(d) for g, d in groups.items()}

# ── Compute all rows ───────────────────────────────────────────────────────
# Each entry: (label, is_section, vA, vB, vTotal)
ROWS = []

def section(label):
    ROWS.append((label, True, '', '', ''))

def data(label, vA, vB, vT):
    ROWS.append((label, False, vA, vB, vT))

def race_row(label, col):
    s = stat(lambda d, c=col: fp(int(d[c].fillna(0).sum()), len(d)))
    data(label, s['A'], s['B'], s['T'])

def eth_row(label, std_val):
    s = stat(lambda d, v=std_val: fp(int((d['ETHNIC_STD'] == v).sum()), len(d)))
    data(label, s['A'], s['B'], s['T'])

# Age
section('Age (years)')
data('n',
     str(N['A']), str(N['B']), str(N['T']))
data('Mean (SD)',
     f"{groups['A']['AGE'].mean():.1f} ({groups['A']['AGE'].std():.2f})",
     f"{groups['B']['AGE'].mean():.1f} ({groups['B']['AGE'].std():.2f})",
     f"{df['AGE'].mean():.1f} ({df['AGE'].std():.2f})")
data('Median',
     f"{groups['A']['AGE'].median():.1f}",
     f"{groups['B']['AGE'].median():.1f}",
     f"{df['AGE'].median():.1f}")
data('Min, Max',
     f"{int(groups['A']['AGE'].min())}, {int(groups['A']['AGE'].max())}",
     f"{int(groups['B']['AGE'].min())}, {int(groups['B']['AGE'].max())}",
     f"{int(df['AGE'].min())}, {int(df['AGE'].max())}")

# Age Category 1
section('Age Category, n (%)')
for lbl, lo, hi in [('<18 years', None, 18), ('18 to <65 years', 18, 65),
                     ('65 to <75 years', 65, 75), ('>=75 years', 75, None)]:
    s = stat(lambda d, lo=lo, hi=hi: fp(int(age_cat(d['AGE'], lo, hi).sum()), len(d)))
    data(lbl, s['A'], s['B'], s['T'])

# Age Category 2
section('Age Category, n (%)')
for lbl, lo, hi in [('< 75 years', None, 75), ('>= 75 years', 75, None)]:
    s = stat(lambda d, lo=lo, hi=hi: fp(int(age_cat(d['AGE'], lo, hi).sum()), len(d)))
    data(lbl, s['A'], s['B'], s['T'])

# Sex  (SEX_STD: 1=Female, 2=Male)
section('Sex, n (%)')
for lbl, code in [('Male', 2), ('Female', 1)]:
    s = stat(lambda d, c=code: fp(int((d['SEX_STD'] == c).sum()), len(d)))
    data(lbl, s['A'], s['B'], s['T'])

# Race
section('Race, n (%)')
race_row('American Indian or Alaska Native', 'RACEA')
race_row('Asian',                            'RACEC')
race_row('Black or African American',        'RACEB')
race_row('Native Hawaiian',                  'RACED')
race_row('White',                            'RACEE')
race_row('Other',                            'RACEO')
race_row('Not Reported',                     'RACENR')
race_row('Unknown',                          'RACEU')

# Ethnicity  (ETHNIC_STD: 1=Hispanic, 2=Not Hispanic, 3=Not Reported, 4=Unknown)
section('Ethnicity, n (%)')
eth_row('Hispanic or Latino',     1)
eth_row('Not Hispanic or Latino', 2)
eth_row('Not Reported',           3)
eth_row('Unknown',                4)

# ── Word document ─────────────────────────────────────────────────────────
doc = Document()

# Landscape layout (Letter)
section_el = doc.sections[0]
section_el.orientation = 1          # landscape
section_el.page_width  = Inches(11)
section_el.page_height = Inches(8.5)
section_el.left_margin   = Inches(0.5)
section_el.right_margin  = Inches(0.5)
section_el.top_margin    = Inches(0.5)
section_el.bottom_margin = Inches(0.5)

def styled_para(text, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after  = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    run = p.add_run(text)
    run.bold      = bold
    run.font.name = FONT
    run.font.size = FONT_SIZE
    return p

# Title
styled_para('Table 14.1.4.1.p3m', bold=True, space_after=0)
styled_para('Demographics and Baseline Characteristics', bold=True, space_after=0)
styled_para('All Randomized Population', bold=True, space_after=8)

# ── Table ─────────────────────────────────────────────────────────────────
nA, nB, nT = N['A'], N['B'], N['T']
HDR_LABELS = [
    '',
    f'Sequence A\n(N={nA})\nn (%)',
    f'Sequence B\n(N={nB})\nn (%)',
    f'Total\n(N={nT})\nn (%)',
]
COL_W = [Inches(3.8), Inches(1.9), Inches(1.9), Inches(1.9)]  # total ~9.5"

tbl = doc.add_table(rows=0, cols=4)
tbl.style = 'Table Grid'

def set_cell_border(cell, **kwargs):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge, attrs in kwargs.items():
        el = OxmlElement(f'w:{edge}')
        for k, v in attrs.items():
            el.set(qn(f'w:{k}'), str(v))
        tcBorders.append(el)
    tcPr.append(tcBorders)

def add_cell_text(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for i, line in enumerate(text.split('\n')):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(0)
        if indent:
            p.paragraph_format.left_indent = Pt(12)
        run = p.add_run(line)
        run.bold      = bold
        run.font.name = FONT
        run.font.size = FONT_SIZE

NONE_BORDER  = {'val': 'none', 'sz': '0', 'color': 'FFFFFF'}
THIN_BORDER  = {'val': 'single', 'sz': '4',  'color': '000000'}
THICK_BORDER = {'val': 'single', 'sz': '12', 'color': '000000'}

def add_header_row():
    row = tbl.add_row()
    for i, (lbl, w) in enumerate(zip(HDR_LABELS, COL_W)):
        cell = row.cells[i]
        cell.width = w
        add_cell_text(cell, lbl, bold=True,
                      align=WD_ALIGN_PARAGRAPH.CENTER if i > 0 else WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_border(cell,
            top=THICK_BORDER, bottom=THIN_BORDER,
            left=NONE_BORDER, right=NONE_BORDER)

def add_spacer_row():
    row = tbl.add_row()
    for i, w in enumerate(COL_W):
        c = row.cells[i]
        c.width = w
        add_cell_text(c, '')
        set_cell_border(c,
            top=NONE_BORDER, bottom=NONE_BORDER,
            left=NONE_BORDER, right=NONE_BORDER)
    for cell in row.cells:
        tc = cell._tc
        trPr = tc.getparent().get_or_add_trPr()
        trHeight = OxmlElement('w:trHeight')
        trHeight.set(qn('w:val'), '80')
        trHeight.set(qn('w:hRule'), 'exact')
        trPr.append(trHeight)

def add_data_row(label, vA, vB, vT, is_section=False, bottom=NONE_BORDER):
    if is_section:
        add_spacer_row()
    row = tbl.add_row()
    vals = [label, vA, vB, vT]
    for i, (val, w) in enumerate(zip(vals, COL_W)):
        c = row.cells[i]
        c.width = w
        align = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.CENTER
        indent = (i == 0 and not is_section)
        add_cell_text(c, val, bold=is_section, align=align, indent=indent)
        top_b = NONE_BORDER
        bot_b = bottom if i == 0 else bottom
        set_cell_border(c,
            top=top_b, bottom=bot_b,
            left=NONE_BORDER, right=NONE_BORDER)

# Build table
add_header_row()

prev_is_section = False
for idx, (label, is_sec, vA, vB, vT) in enumerate(ROWS):
    is_last = (idx == len(ROWS) - 1)
    bottom  = THICK_BORDER if is_last else NONE_BORDER
    add_data_row(label, vA, vB, vT, is_section=is_sec, bottom=bottom)

# Fix column widths via XML
for row in tbl.rows:
    for i, cell in enumerate(row.cells):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        dxa = int(COL_W[i].twips)
        tcW.set(qn('w:w'),    str(dxa))
        tcW.set(qn('w:type'), 'dxa')
        tcPr.insert(0, tcW)

doc.save(OUT_FILE)
print(f'Saved: {OUT_FILE}')
print(f'Population: Sequence A N={nA}, Sequence B N={nB}, Total N={nT}')
