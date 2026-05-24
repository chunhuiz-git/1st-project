/*=============================================================================
  ADSL – Analysis Dataset Subject Level
  ASTX030-01 Study

  Inputs : data/Combined_Datasets.xlsx  (DM, EX, EX1, EX2, EX4 sheets)
           data/RAND.xlsx               (RAND, SUBJECT, SITE sheets)
  Output : output/ADSL.xlsx

  Run    : Submit in SAS 9.4+
           Variables included: Include=Y only (29 variables per spec)
=============================================================================*/

%let base = /Users/ericz/Desktop/claude-project1;

/* ── 1. Import all source sheets ─────────────────────────────────────────── */

%macro imp(file, sheet, out);
  proc import datafile="&file" out=&out dbms=xlsx replace;
    sheet="&sheet";
    getnames=yes;
  run;
%mend;

%imp(&base/data/Combined_Datasets.xlsx, DM,      raw_dm)
%imp(&base/data/Combined_Datasets.xlsx, EX,      raw_ex)
%imp(&base/data/Combined_Datasets.xlsx, EX1,     raw_ex1)
%imp(&base/data/Combined_Datasets.xlsx, EX2,     raw_ex2)
%imp(&base/data/Combined_Datasets.xlsx, EX4,     raw_ex4)
%imp(&base/data/RAND.xlsx,              RAND,    raw_rand)
%imp(&base/data/RAND.xlsx,              SUBJECT, raw_subj)
%imp(&base/data/RAND.xlsx,              SITE,    raw_site)

/* ── 2. Site → Country mapping ───────────────────────────────────────────── */
/* SITE__ like "ASTX030-01-103" – extract last numeric token ("103")         */
data site_map;
  set raw_site (keep=SITE__ COUNTRY_NAME rename=(SITE__=SITE_FULL));
  site_code = scan(strip(SITE_FULL), -1, '-');
  keep site_code COUNTRY_NAME;
run;
proc sort data=site_map; by site_code; run;

/* ── 3. DM: extract site code, derive COUNTRY ────────────────────────────── */
/* SITENUMBER like "103_ASTX030" – extract first numeric token ("103")       */
data dm_work;
  set raw_dm;
  site_code = scan(strip(SITENUMBER), 1, '_');
run;
proc sort data=dm_work; by site_code; run;

data dm_work;
  merge dm_work (in=a) site_map;
  by site_code;
  if a;
  length COUNTRY $3;
  select (strip(COUNTRY_NAME));
    when ('United States')  COUNTRY = 'USA';
    when ('Canada')         COUNTRY = 'CAN';
    when ('France')         COUNTRY = 'FRA';
    when ('Germany')        COUNTRY = 'DEU';
    when ('Italy')          COUNTRY = 'ITA';
    when ('Czech Republic') COUNTRY = 'CZE';
    when ('Spain')          COUNTRY = 'ESP';
    when ('Hungary')        COUNTRY = 'HUN';
    when ('Poland')         COUNTRY = 'POL';
    otherwise               COUNTRY = '';
  end;
  drop site_code COUNTRY_NAME;
run;

/* ── 4. SUBJID from SUBJECT sheet ────────────────────────────────────────── */
proc sort data=raw_subj (keep=SUBJECTID SUBJID)
  out=subj_slim nodupkey;
  by SUBJECTID;
run;

proc sort data=dm_work; by SUBJECTID; run;
data dm_work;
  merge dm_work (in=a) subj_slim;
  by SUBJECTID;
  if a;
run;

/* ── 5. Merge RAND; derive ARM, TRT01P, RACE, population flags ───────────── */
/* Drop SUBJECT from RAND to avoid collision with DM.SUBJECT                 */
proc sort data=raw_rand (keep=SUBJECTID SEQUENCE PHASE COHORT RANDDAT)
  out=rand_slim nodupkey;
  by SUBJECTID;
run;

proc sort data=dm_work; by SUBJECTID; run;

data adsl_base;
  merge dm_work  (in=a)
        rand_slim;
  by SUBJECTID;
  if a;

  length STUDYID  $20
         USUBJID  $25
         ARM      $200
         ACTARM   $200
         ARMCD    $1
         ACTARMCD $1
         ARMNRS   $200
         TRT01P   $200
         TRT01A   $200
         BRTHDTC  $4
         AGEU     $5
         RACE     $50
         ENRLFL   RANDFL SAFFL $1;

  /* ── Fixed ── */
  STUDYID = 'S001-001';
  USUBJID = strip(SUBJECT);
  AGEU    = 'Years';
  ENRLFL  = 'N';    /* DS sheet not available */
  ARMNRS  = '';

  /* ── RANDFL / RANDDT ── */
  if not missing(RANDDAT) then do;
    RANDFL = 'Y';
    RANDDT = RANDDAT;
  end;
  else do;
    RANDFL = 'N';
    RANDDT = .;
  end;
  format RANDDT date9.;

  /* ── ARM / ARMCD ── */
  ARM     = strip(SEQUENCE);
  ACTARM  = strip(SEQUENCE);
  if      index(upcase(SEQUENCE), 'SEQUENCE A') > 0 then do; ARMCD='A'; ACTARMCD='A'; end;
  else if index(upcase(SEQUENCE), 'SEQUENCE B') > 0 then do; ARMCD='B'; ACTARMCD='B'; end;

  /* ── TRT01P / TRT01PN ── */
  /* Phase 2 crossover: determined by SEQUENCE                               */
  if index(upcase(SEQUENCE), 'SEQUENCE A') > 0 then do;
    TRT01P = 'ASTX030 Cycle 1';          TRT01PN = 21;
  end;
  else if index(upcase(SEQUENCE), 'SEQUENCE B') > 0 then do;
    TRT01P = 'SC azacitidine Cycle 1';   TRT01PN = 31;
  end;
  /* Phase 1: determined by COHORT                                           */
  else do;
    select (lowcase(strip(COHORT)));
      when ('cohort 1')
        do; TRT01P='Cohort 1 100 mg AZA + 100 mg CED';    TRT01PN=1;   end;
      when ('cohort 101 phase 1b expansion')
        do; TRT01P='Cohort 101 100 mg AZA + 100 mg CED';  TRT01PN=101; end;
      when ('cohort 102 phase 1b expansion')
        do; TRT01P='Cohort 102 80 mg AZA + 100 mg CED';   TRT01PN=102; end;
      when ('cohort 103 phase 1b expansion')
        do; TRT01P='Cohort 103 144 mg AZA + 20 mg CED';   TRT01PN=103; end;
      when ('cohort 104 phase 1b expansion')
        do; TRT01P='Cohort 104 136 mg AZA + 20 mg CED';   TRT01PN=104; end;
      when ('cohort 2a')
        do; TRT01P='Cohort 2a 100 mg AZA + 80 mg CED';    TRT01PN=2.1; end;
      when ('cohort 2b')
        do; TRT01P='Cohort 2b 80 mg AZA + 100 mg CED';    TRT01PN=2.2; end;
      when ('cohort 3')
        do; TRT01P='Cohort 3 60 mg AZA + 100 mg CED';     TRT01PN=3;   end;
      when ('cohort 4')
        do; TRT01P='Cohort 4 60 mg AZA + 60 mg CED';      TRT01PN=4;   end;
      when ('cohort 5')
        do; TRT01P='Cohort 5 60 mg AZA + 40 mg CED';      TRT01PN=5;   end;
      when ('cohort 6')
        do; TRT01P='Cohort 6 100 mg AZA + 20 mg CED';     TRT01PN=6;   end;
      when ('cohort 7')
        do; TRT01P='Cohort 7 136 mg AZA + 20 mg CED';     TRT01PN=7;   end;
      otherwise
        do; TRT01P=''; TRT01PN=.; end;
    end;
  end;

  /* ── BRTHDTC: source has birth year only ── */
  if not missing(BRTHDAT) then BRTHDTC = strip(put(BRTHDAT, best4.));
  else                          BRTHDTC = '';

  /* ── RACE from binary flag columns ── */
  _nrace = sum(RACEA, RACEB, RACEC, RACED, RACEE, RACEO);
  if      _nrace > 1 then RACE = 'MULTIPLE';
  else if RACEA  = 1 then RACE = 'American Indian or Alaska Native';
  else if RACEB  = 1 then RACE = 'Black or African American';
  else if RACEC  = 1 then RACE = 'Asian';
  else if RACED  = 1 then RACE = 'Native Hawaiian or Other Pacific Islander';
  else if RACEE  = 1 then RACE = 'White';
  else if RACEO  = 1 then RACE = 'Other';
  else if RACENR = 1 then RACE = 'NOT REPORTED';
  else                    RACE = 'UNKNOWN';
  drop _nrace;

run;

/* ── 6. Exposure dates: pool EX, EX1, EX2, EX4 ──────────────────────────── */

/* EX: Phase 1 oral ASTX030 – dosed when EXYN='Yes' and either dose column   */
/*     is non-missing (one drug component may be 0 while the other is given) */
data ex_dates;
  set raw_ex (keep=SUBJECTID EXSTDAT EXYN EXDSTXT EXDSTXT1
              where=(EXYN='Yes' and
                     (not missing(EXDSTXT) or not missing(EXDSTXT1))));
  EX_DATE = EXSTDAT;    /* PROC IMPORT reads Excel date cells as SAS dates   */
  keep SUBJECTID EX_DATE;
run;

/* EX1: SC azacitidine */
data ex1_dates;
  set raw_ex1 (keep=SUBJECTID EXSTDAT EXYN EXP1DOS
               where=(EXYN='Yes' and not missing(EXP1DOS)));
  EX_DATE = EXSTDAT;
  keep SUBJECTID EX_DATE;
run;

/* EX2: Phase 2 oral ASTX030 */
data ex2_dates;
  set raw_ex2 (keep=SUBJECTID EXSTDAT EXYN EXPIDOSE
               where=(EXYN='Yes' and not missing(EXPIDOSE)));
  EX_DATE = EXSTDAT;
  keep SUBJECTID EX_DATE;
run;

/* EX4: Phase 1 continuation */
data ex4_dates;
  set raw_ex4 (keep=SUBJECTID EXSTDAT4 EXYN4
               where=(EXYN4='Yes'));
  EX_DATE = EXSTDAT4;
  keep SUBJECTID EX_DATE;
run;

/* Combined pool of all dosed records */
data all_ex_dates;
  set ex_dates ex1_dates ex2_dates ex4_dates;
  where not missing(EX_DATE);
  format EX_DATE date9.;
run;

/* SAFFL indicator: any row in combined pool = dosed */
proc sort data=all_ex_dates nodupkey out=dosed_subj;
  by SUBJECTID;
run;
data dosed_subj;
  set dosed_subj (keep=SUBJECTID);
  SAFFL = 'Y';
run;

/* TRTSDT (earliest) and TRTEDT (latest) dose date per subject */
proc means data=all_ex_dates noprint nway;
  class SUBJECTID;
  var EX_DATE;
  output out=trt_dates (drop=_type_ _freq_) min=TRTSDT max=TRTEDT;
run;

/* ── 7. TRT01A: actual Cycle 1 treatment ─────────────────────────────────── */

/* EX2 subjects who have a "Cycle 1" FOLDERNAME record (oral ASTX030 Cycle 1) */
data ex2_c1;
  set raw_ex2 (keep=SUBJECTID EXYN FOLDERNAME
               where=(EXYN='Yes'));
  if prxmatch('/cycle\s+1\b/i', strip(FOLDERNAME)) > 0;
  EX2_C1 = 1;
  keep SUBJECTID EX2_C1;
run;
proc sort data=ex2_c1 nodupkey; by SUBJECTID; run;

/* EX1 subjects who have a "Cycle 1" FOLDERNAME record (SC AZA Cycle 1)      */
data ex1_c1;
  set raw_ex1 (keep=SUBJECTID EXYN FOLDERNAME
               where=(EXYN='Yes'));
  if prxmatch('/cycle\s+1\b/i', strip(FOLDERNAME)) > 0;
  EX1_C1 = 1;
  keep SUBJECTID EX1_C1;
run;
proc sort data=ex1_c1 nodupkey; by SUBJECTID; run;

/* ── 8. Merge exposure flags back; derive SAFFL, TRTSDT, TRTEDT, TRT01A ─── */
proc sort data=adsl_base;  by SUBJECTID; run;
proc sort data=dosed_subj; by SUBJECTID; run;
proc sort data=trt_dates;  by SUBJECTID; run;
proc sort data=ex2_c1;     by SUBJECTID; run;
proc sort data=ex1_c1;     by SUBJECTID; run;

data adsl_work;
  merge adsl_base  (in=a)
        dosed_subj
        trt_dates
        ex2_c1
        ex1_c1;
  by SUBJECTID;
  if a;

  /* SAFFL */
  if SAFFL ne 'Y' then SAFFL = 'N';

  /* TRTDURD = last dose − first dose + 1 */
  if not missing(TRTSDT) and not missing(TRTEDT)
    then TRTDURD = TRTEDT - TRTSDT + 1;
  else TRTDURD = .;

  /* TRTSDTM / TRTEDTM: no time component available; same values as date */
  TRTSDTM = TRTSDT;
  TRTEDTM = TRTEDT;

  /* TRT01A / TRT01AN */
  length TRT01A $200;
  if index(upcase(PHASE), 'PHASE 2') > 0 or
     index(upcase(PHASE), 'PHASE 3') > 0 then do;
    if      EX2_C1 = 1 then do;
      TRT01A = 'ASTX030 Cycle 1';          TRT01AN = 21;
    end;
    else if EX1_C1 = 1 then do;
      TRT01A = 'SC azacitidine Cycle 1';   TRT01AN = 31;
    end;
  end;
  else if SAFFL = 'Y' then do;
    /* Phase 1: actual = planned if dosed */
    TRT01A  = TRT01P;
    TRT01AN = TRT01PN;
  end;

  format TRTSDT TRTEDT TRTSDTM TRTEDTM date9.;
  drop EX2_C1 EX1_C1;

run;

/* ── 9. Final dataset: Include=Y variables in spec order ─────────────────── */
data adsl_final;
  retain
    STUDYID USUBJID SUBJID SITEID
    ARM ARMCD ACTARM ACTARMCD ARMNRS PHASE
    TRT01P TRT01PN
    TRT01A TRT01AN
    ENRLFL RANDFL SAFFL
    RANDDT BRTHDTC AGE AGEU
    ETHNIC RACE SEX
    TRTSDT TRTSDTM TRTEDT TRTEDTM TRTDURD;
  keep
    STUDYID USUBJID SUBJID SITEID
    ARM ARMCD ACTARM ACTARMCD ARMNRS PHASE
    TRT01P TRT01PN
    TRT01A TRT01AN
    ENRLFL RANDFL SAFFL
    RANDDT BRTHDTC AGE AGEU
    ETHNIC RACE SEX
    TRTSDT TRTSDTM TRTEDT TRTEDTM TRTDURD;
  set adsl_work;
run;

proc sort data=adsl_final; by USUBJID; run;

/* ── 10. Export to Excel ──────────────────────────────────────────────────── */
proc export data=adsl_final
  outfile="&base/output/ADSL.xlsx"
  dbms=xlsx replace;
  sheet='ADSL';
run;

/* ── Summary ─────────────────────────────────────────────────────────────── */
title 'ADSL Population Counts';
proc freq data=adsl_final;
  tables SAFFL RANDFL ENRLFL RACE / nocum nopercent;
run;
title;
