"""
ADSL – Analysis Dataset Subject Level
ASTX030-01 Study

Inputs : data/Combined_Datasets.xlsx  (DM, EX, EX1, EX2, EX4 sheets)
         data/RAND.xlsx               (RAND, SUBJECT, SITE sheets)
Output : output/ADSL.xlsx

Run    : python3 run_adsl.py
"""

import os
import re
import numpy as np
import pandas as pd
from datetime import date

BASE = os.path.dirname(os.path.abspath(__file__))
COMB = os.path.join(BASE, 'data', 'Combined_Datasets.xlsx')
RAND_FILE = os.path.join(BASE, 'data', 'RAND.xlsx')
OUT = os.path.join(BASE, 'output', 'ADSL.xlsx')
os.makedirs(os.path.join(BASE, 'output'), exist_ok=True)

CUTOFF = date(2026, 3, 15)

# ── Load source data ──────────────────────────────────────────────────────────
print('Reading source data...')
dm   = pd.read_excel(COMB,      sheet_name='DM')
ex   = pd.read_excel(COMB,      sheet_name='EX')
ex1  = pd.read_excel(COMB,      sheet_name='EX1')
ex2  = pd.read_excel(COMB,      sheet_name='EX2')
ex4  = pd.read_excel(COMB,      sheet_name='EX4')
rand = pd.read_excel(RAND_FILE, sheet_name='RAND')
subj = pd.read_excel(RAND_FILE, sheet_name='SUBJECT')
site = pd.read_excel(RAND_FILE, sheet_name='SITE')

# ── Country mapping from SITE sheet ──────────────────────────────────────────
# SITE__ like "ASTX030-01-103", extract "103"
site['SITE_CODE'] = site['SITE__'].str.extract(r'-(\d+)$')
site_country = site.set_index('SITE_CODE')['COUNTRY_NAME'].to_dict()

# DM SITENUMBER like "103_ASTX030", extract "103"
dm['SITE_CODE'] = dm['SITENUMBER'].str.extract(r'^(\d+)')
dm['COUNTRY_NAME'] = dm['SITE_CODE'].map(site_country)

# Map COUNTRY_NAME to ISO-like code used in REGION derivation
country_iso = {
    'United States': 'USA',
    'Canada':        'CAN',
    'France':        'FRA',
    'Germany':       'DEU',
    'Italy':         'ITA',
    'Czech Republic':'CZE',
    'Spain':         'ESP',
    'Hungary':       'HUN',
    'Poland':        'POL',
}
dm['COUNTRY'] = dm['COUNTRY_NAME'].map(country_iso)

# REGION
def get_region(country):
    if country == 'USA' or country == 'CAN':
        return 'North America'
    if country in ('FRA', 'DEU', 'ITA', 'CZE', 'ESP', 'HUN', 'POL'):
        return 'Europe'
    return np.nan

dm['REGION'] = dm['COUNTRY'].map(get_region)

# ── Merge SUBJID from SUBJECT sheet ──────────────────────────────────────────
subj_slim = subj[['SUBJECTID', 'SUBJID']].drop_duplicates('SUBJECTID')
dm = dm.merge(subj_slim, on='SUBJECTID', how='left')

# ── RAND-derived variables ────────────────────────────────────────────────────
rand_slim = rand[['SUBJECTID', 'SUBJECT', 'SEQUENCE', 'SEQUENCE_STD',
                  'PHASE', 'COHORT', 'RANDDAT']].drop_duplicates('SUBJECTID')
adsl = dm.merge(rand_slim, on='SUBJECTID', how='left', suffixes=('', '_RAND'))

# RANDFL: randomized if they have a RANDDAT
adsl['RANDFL'] = np.where(adsl['RANDDAT'].notna(), 'Y', 'N')

# RANDDT: as date
adsl['RANDDT'] = pd.to_datetime(adsl['RANDDAT'], errors='coerce').dt.date

# ── ARM / ARMCD / ACTARM / ACTARMCD ──────────────────────────────────────────
adsl['ARM']     = adsl['SEQUENCE']
adsl['ACTARM']  = adsl['SEQUENCE']

def seq_to_cd(seq):
    if pd.isna(seq):
        return np.nan
    m = re.search(r'Sequence\s+([A-Z])', str(seq), re.IGNORECASE)
    return m.group(1) if m else np.nan

adsl['ARMCD']    = adsl['SEQUENCE'].apply(seq_to_cd)
adsl['ACTARMCD'] = adsl['ARMCD'].copy()

# ARMNRS not available
adsl['ARMNRS'] = np.nan

# ── PHASE (from RAND) ─────────────────────────────────────────────────────────
adsl['PHASE'] = adsl['PHASE']  # already merged from RAND

# ── TRT01P / TRT01PN ─────────────────────────────────────────────────────────
TRT01P_MAP = {
    'cohort 1':                        'Cohort 1 100 mg AZA + 100 mg CED',
    'cohort 101 phase 1b expansion':   'Cohort 101 100 mg AZA + 100 mg CED',
    'cohort 102 phase 1b expansion':   'Cohort 102 80 mg AZA + 100 mg CED',
    'cohort 103 phase 1b expansion':   'Cohort 103 144 mg AZA + 20 mg CED',
    'cohort 104 phase 1b expansion':   'Cohort 104 136 mg AZA + 20 mg CED',
    'cohort 2a':                       'Cohort 2a 100 mg AZA + 80 mg CED',
    'cohort 2b':                       'Cohort 2b 80 mg AZA + 100 mg CED',
    'cohort 3':                        'Cohort 3 60 mg AZA + 100 mg CED',
    'cohort 4':                        'Cohort 4 60 mg AZA + 60 mg CED',
    'cohort 5':                        'Cohort 5 60 mg AZA + 40 mg CED',
    'cohort 6':                        'Cohort 6 100 mg AZA + 20 mg CED',
    'cohort 7':                        'Cohort 7 136 mg AZA + 20 mg CED',
}
TRT01PN_MAP = {
    'cohort 1':                        1,
    'cohort 101 phase 1b expansion':   101,
    'cohort 102 phase 1b expansion':   102,
    'cohort 103 phase 1b expansion':   103,
    'cohort 104 phase 1b expansion':   104,
    'cohort 2a':                       2.1,
    'cohort 2b':                       2.2,
    'cohort 3':                        3,
    'cohort 4':                        4,
    'cohort 5':                        5,
    'cohort 6':                        6,
    'cohort 7':                        7,
}

def get_trt01p(row):
    cohort = str(row['COHORT']).strip().lower() if pd.notna(row['COHORT']) else ''
    seq    = str(row['SEQUENCE']).strip() if pd.notna(row['SEQUENCE']) else ''
    # Phase 2 crossover override
    if 'sequence a' in seq.lower():
        return 'ASTX030 Cycle 1'
    if 'sequence b' in seq.lower():
        return 'SC azacitidine Cycle 1'
    return TRT01P_MAP.get(cohort, np.nan)

def get_trt01pn(row):
    cohort = str(row['COHORT']).strip().lower() if pd.notna(row['COHORT']) else ''
    seq    = str(row['SEQUENCE']).strip() if pd.notna(row['SEQUENCE']) else ''
    if 'sequence a' in seq.lower():
        return 21
    if 'sequence b' in seq.lower():
        return 31
    return TRT01PN_MAP.get(cohort, np.nan)

adsl['TRT01P']  = adsl.apply(get_trt01p,  axis=1)
adsl['TRT01PN'] = adsl.apply(get_trt01pn, axis=1)

# ── TRT02P / TRT02PN (Phase 2 only, second-period treatment) ─────────────────
def get_trt02p(row):
    seq = str(row['SEQUENCE']).strip() if pd.notna(row['SEQUENCE']) else ''
    if 'sequence a' in seq.lower():
        return 'SC azacitidine Cycle 2'
    if 'sequence b' in seq.lower():
        return 'ASTX030 Cycle 2'
    return np.nan

def get_trt02pn(row):
    seq = str(row['SEQUENCE']).strip() if pd.notna(row['SEQUENCE']) else ''
    if 'sequence a' in seq.lower():
        return 22
    if 'sequence b' in seq.lower():
        return 32
    return np.nan

adsl['TRT02P']  = adsl.apply(get_trt02p,  axis=1)
adsl['TRT02PN'] = adsl.apply(get_trt02pn, axis=1)

# ── TRT03P / TRT03PN (Phase 2, continuation) ─────────────────────────────────
def get_trt03p(row):
    seq = str(row['SEQUENCE']).strip() if pd.notna(row['SEQUENCE']) else ''
    if seq.lower().startswith('sequence'):
        return 'ASTX030 Cycle >=3'
    return np.nan

adsl['TRT03P']  = adsl.apply(get_trt03p, axis=1)
adsl['TRT03PN'] = adsl['TRT03P'].apply(lambda v: 23 if pd.notna(v) else np.nan)

# ── Treatment exposure from EX sheets ─────────────────────────────────────────
# EX  : oral ASTX030 (Cycle 1 for Seq A or Cycle 2 for Seq B Phase 2) — EXDSTXT is dose
# EX1 : SC azacitidine — EXP1DOS is dose
# EX2 : Phase 1 combination oral — EXPIDOSE
# EX4 : Phase 1 oral — EXYN4='Yes' implies dosed
# Positive dose = non-null, non-zero EXDSTXT / EXP1DOS / EXPIDOSE; or EXYN4='Yes'

def parse_date(s):
    """Return date or NaT."""
    try:
        v = pd.to_datetime(s, errors='coerce')
        return v if pd.notna(v) else pd.NaT
    except Exception:
        return pd.NaT

# Build per-subject exposure records
ex_dates = []

# Use EXYN='Yes' as the dose indicator across all EX sheets;
# EXDSTXT/EXDSTXT1 in EX can each be zero while the other drug component is given.
# A subject is "dosed" on a day when EXYN='Yes' (drug administration occurred).

# EX: oral ASTX030 (either AZA or CED component may be 0 but drug was administered)
ex_dosed = ex[(ex['EXYN'] == 'Yes') & (
    ex['EXDSTXT'].notna() | ex['EXDSTXT1'].notna()
)].copy()
ex_dosed['src_date'] = pd.to_datetime(ex_dosed['EXSTDAT'], errors='coerce')
ex_dates.append(ex_dosed[['SUBJECTID', 'src_date']].dropna())

# EX1: SC azacitidine
ex1_dosed = ex1[(ex1['EXYN'] == 'Yes') & ex1['EXP1DOS'].notna()].copy()
ex1_dosed['src_date'] = pd.to_datetime(ex1_dosed['EXSTDAT'], errors='coerce')
ex_dates.append(ex1_dosed[['SUBJECTID', 'src_date']].dropna())

# EX2: Phase 2 oral ASTX030 (EXPIDOSE like "140/20")
ex2_dosed = ex2[(ex2['EXYN'] == 'Yes') & ex2['EXPIDOSE'].notna()].copy()
ex2_dosed['src_date'] = pd.to_datetime(ex2_dosed['EXSTDAT'], errors='coerce')
ex_dates.append(ex2_dosed[['SUBJECTID', 'src_date']].dropna())

# EX4: Phase 1 continuation
ex4_dosed = ex4[ex4['EXYN4'] == 'Yes'].copy()
ex4_dosed['src_date'] = pd.to_datetime(ex4_dosed['EXSTDAT4'], errors='coerce')
ex_dates.append(ex4_dosed[['SUBJECTID', 'src_date']].dropna())

all_dates = pd.concat(ex_dates, ignore_index=True)

# SAFFL: subject appears in any dosed EX sheet
dosed_subjects = set(all_dates['SUBJECTID'].unique())
adsl['SAFFL'] = adsl['SUBJECTID'].apply(lambda s: 'Y' if s in dosed_subjects else 'N')

# TRTSDT: earliest dose date per subject
trts = (all_dates.groupby('SUBJECTID')['src_date']
        .min()
        .dt.date
        .rename('TRTSDT'))
adsl = adsl.merge(trts, on='SUBJECTID', how='left')

# TRTEDT: latest dose date per subject  (label = "Date of Last Exposure")
trte = (all_dates.groupby('SUBJECTID')['src_date']
        .max()
        .dt.date
        .rename('TRTEDT'))
adsl = adsl.merge(trte, on='SUBJECTID', how='left')

# TRTDURD: last - first + 1
def calc_dur(row):
    if pd.isna(row['TRTSDT']) or pd.isna(row['TRTEDT']):
        return np.nan
    return (row['TRTEDT'] - row['TRTSDT']).days + 1

adsl['TRTDURD'] = adsl.apply(calc_dur, axis=1)

# TRTSDTM / TRTEDTM: use same dates (time not available in source)
adsl['TRTSDTM'] = adsl['TRTSDT']
adsl['TRTEDTM'] = adsl['TRTEDT']

# ── TRT01A / TRT01AN (actual first treatment) ─────────────────────────────────
# EX2 = Phase 2 oral ASTX030 (both Seq A Cycle1 and Seq B Cycle2+)
# EX1 = SC azacitidine (Phase 1 and Phase 2)
# EX  = Phase 1 oral ASTX030

ex2_c1 = ex2[ex2['EXYN'] == 'Yes'].copy()
ex2_c1['FOLDERNAME_LOWER'] = ex2_c1['FOLDERNAME'].str.lower().fillna('')
ex2_c1_subj = set(ex2_c1[ex2_c1['FOLDERNAME_LOWER'].str.contains(r'cycle 1\b')]['SUBJECTID'])

ex1_c1 = ex1[ex1['EXYN'] == 'Yes'].copy()
ex1_c1['FOLDERNAME_LOWER'] = ex1_c1['FOLDERNAME'].str.lower().fillna('')
ex1_c1_subj = set(ex1_c1[ex1_c1['FOLDERNAME_LOWER'].str.contains(r'cycle 1\b')]['SUBJECTID'])

def get_trt01a(row):
    seq   = str(row['SEQUENCE']).strip() if pd.notna(row['SEQUENCE']) else ''
    phase = str(row['PHASE']).strip()    if pd.notna(row['PHASE'])    else ''
    sid   = row['SUBJECTID']
    if 'phase 2' in phase.lower() or 'phase 3' in phase.lower():
        # Phase 2 crossover: check EX2 for Cycle 1 ASTX030 or EX1 for Cycle 1 SC AZA
        if sid in ex2_c1_subj:
            return 'ASTX030 Cycle 1'
        if sid in ex1_c1_subj:
            return 'SC azacitidine Cycle 1'
        return np.nan
    # Phase 1: TRT01A = TRT01P if dosed
    if sid in dosed_subjects:
        return row['TRT01P']
    return np.nan

def get_trt01an(row):
    trt = row['TRT01A']
    if pd.isna(trt):
        return np.nan
    if trt == 'ASTX030 Cycle 1':
        return 21
    if trt == 'SC azacitidine Cycle 1':
        return 31
    # Phase 1: use TRT01PN
    return row['TRT01PN']

adsl['TRT01A']  = adsl.apply(get_trt01a, axis=1)
adsl['TRT01AN'] = adsl.apply(get_trt01an, axis=1)

# ── ENRLFL: Phase 1 subjects enrolled (no DS sheet → set 'N' for all) ─────────
adsl['ENRLFL'] = 'N'

# ── BRTHDTC ────────────────────────────────────────────────────────────────────
adsl['BRTHDTC'] = adsl['BRTHDAT'].apply(
    lambda v: str(int(v)) if pd.notna(v) and v != 0 else np.nan
)

# ── AGEU ───────────────────────────────────────────────────────────────────────
adsl['AGEU'] = 'Years'

# ── RACE derivation from binary flag columns ──────────────────────────────────
RACE_LABELS = {
    'RACEA': 'American Indian or Alaska Native',
    'RACEB': 'Black or African American',
    'RACEC': 'Asian',
    'RACED': 'Native Hawaiian or Other Pacific Islander',
    'RACEE': 'White',
    'RACEO': 'Other',
}

def derive_race(row):
    flags = {col: row.get(col, 0) for col in RACE_LABELS}
    active = [label for col, label in RACE_LABELS.items()
              if pd.notna(flags.get(col)) and flags.get(col) == 1]
    if len(active) > 1:
        return 'MULTIPLE'
    if len(active) == 1:
        return active[0]
    if pd.notna(row.get('RACENR')) and row.get('RACENR') == 1:
        return 'NOT REPORTED'
    if pd.notna(row.get('RACEU')) and row.get('RACEU') == 1:
        return 'UNKNOWN'
    return 'UNKNOWN'

adsl['RACE'] = adsl.apply(derive_race, axis=1)

# ── Assemble final column order — Include=Y variables only (per spec) ────────
# ORDER: 1–10, 11–12, 17–18, 24–26, 31, 34–36, 38–40, 41–45
COLS_ORDER = [
    'STUDYID', 'USUBJID', 'SUBJID', 'SITEID', 'ARM', 'ARMCD',
    'ACTARM', 'ACTARMCD', 'ARMNRS', 'PHASE',
    'TRT01P', 'TRT01PN',
    'TRT01A', 'TRT01AN',
    'ENRLFL', 'RANDFL', 'SAFFL',
    'RANDDT', 'BRTHDTC', 'AGE', 'AGEU',
    'ETHNIC', 'RACE', 'SEX',
    'TRTSDT', 'TRTSDTM', 'TRTEDT', 'TRTEDTM', 'TRTDURD',
]

# Create derived cols
adsl['STUDYID'] = 'S001-001'
adsl['USUBJID'] = adsl['SUBJECT']

# Ensure all columns exist
for col in COLS_ORDER:
    if col not in adsl.columns:
        adsl[col] = np.nan

out = adsl[COLS_ORDER].copy()

# Sort by USUBJID
out = out.sort_values('USUBJID').reset_index(drop=True)

# ── Write to Excel ─────────────────────────────────────────────────────────────
print(f'Writing {len(out)} rows x {len(out.columns)} columns to {OUT}')
with pd.ExcelWriter(OUT, engine='openpyxl', date_format='YYYY-MM-DD',
                    datetime_format='YYYY-MM-DD') as writer:
    out.to_excel(writer, sheet_name='ADSL', index=False)
    ws = writer.sheets['ADSL']
    # Auto-width columns
    for col_cells in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value is not None else 0
                      for cell in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 2, 40)

print('Done.')
print(f'Columns ({len(out.columns)}): {out.columns.tolist()}')
print(f'SAFFL=Y: {(out["SAFFL"]=="Y").sum()}')
print(f'RANDFL=Y: {(out["RANDFL"]=="Y").sum()}')
print(f'Unique RACE: {out["RACE"].value_counts().to_dict()}')
