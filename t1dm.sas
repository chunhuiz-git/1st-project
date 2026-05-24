/***********************************************************************
 * Table 14.1.4.1.p3m - Demographics and Baseline Characteristics
 * All Randomized Population (Phase 2 cross-over subjects)
 *
 * Inputs  : data/Combined_Datasets.xlsx  (DM sheet)
 *           data/RAND.xlsx               (RAND sheet)
 * Output  : output/t1dm.docx
 *
 * Requires: SAS 9.4+ (ODS DOCX, PROC IMPORT xlsx engine)
 * Run     : Submit in SAS Display Manager or batch with:
 *           sas t1dm.sas
 ***********************************************************************/

options nodate nonumber ls=256 ps=max;

%let base = /Users/ericz/Desktop/claude-project1;

/* ══════════════════════════════════════════════════════════════════════
   1.  IMPORT
   ══════════════════════════════════════════════════════════════════════ */
proc import datafile="&base/data/RAND.xlsx"
    out=rand_raw dbms=xlsx replace;
    sheet='RAND';
    getnames=yes;
run;

proc import datafile="&base/data/Combined_Datasets.xlsx"
    out=dm_raw dbms=xlsx replace;
    sheet='DM';
    getnames=yes;
run;

/* ══════════════════════════════════════════════════════════════════════
   2.  PREPARE ANALYSIS DATASET  (Phase 2, SEQUENCE assigned)
   ══════════════════════════════════════════════════════════════════════ */
data rand_ph2;
    set rand_raw;
    where not missing(SEQUENCE) and SEQUENCE ne '';
    keep SUBJECTID SEQUENCE;
run;

proc sort data=rand_ph2 nodupkey; by SUBJECTID; run;
proc sort data=dm_raw;            by SUBJECTID; run;

data adsl;
    merge rand_ph2 (in=inr)
          dm_raw   (keep=SUBJECTID AGE SEX_STD
                         RACEA RACEB RACEC RACED RACEE RACEO RACENR RACEU
                         ETHNIC ETHNIC_STD);
    by SUBJECTID;
    if inr;

    /* Replace missing race flags with 0 */
    array rf(*) RACEA RACEB RACEC RACED RACEE RACEO RACENR RACEU;
    do i = 1 to dim(rf);
        if rf(i) = . then rf(i) = 0;
    end;
    drop i;
run;

/* ══════════════════════════════════════════════════════════════════════
   3.  GROUP Ns
   ══════════════════════════════════════════════════════════════════════ */
proc sql noprint;
    select count(*) into :nA trimmed from adsl where SEQUENCE = 'Sequence A';
    select count(*) into :nB trimmed from adsl where SEQUENCE = 'Sequence B';
    select count(*) into :nT trimmed from adsl;
quit;

%put NOTE: Population — Seq A=&nA  Seq B=&nB  Total=&nT;

/* ══════════════════════════════════════════════════════════════════════
   4.  AGE CONTINUOUS STATISTICS
   ══════════════════════════════════════════════════════════════════════ */
proc means data=adsl noprint;
    class SEQUENCE;
    types () SEQUENCE;
    var AGE;
    output out=age_out (drop=_type_ _freq_)
        n=_n mean=_mean std=_std median=_mdn min=_min max=_max;
run;

/* Pull stats into macro variables */
proc sql noprint;
    select _mean, _std, _mdn, _min, _max
        into :mA trimmed, :sA trimmed, :medA trimmed, :minA trimmed, :maxA trimmed
        from age_out where SEQUENCE = 'Sequence A';

    select _mean, _std, _mdn, _min, _max
        into :mB trimmed, :sB trimmed, :medB trimmed, :minB trimmed, :maxB trimmed
        from age_out where SEQUENCE = 'Sequence B';

    select _mean, _std, _mdn, _min, _max
        into :mT trimmed, :sT trimmed, :medT trimmed, :minT trimmed, :maxT trimmed
        from age_out where missing(SEQUENCE);
quit;

/* ══════════════════════════════════════════════════════════════════════
   5.  CATEGORICAL COUNTS
       Each %get_cnt call stores cntA_<name>, cntB_<name>, cntT_<name>
   ══════════════════════════════════════════════════════════════════════ */
%macro get_cnt(name, cond);
    proc sql noprint;
        select
            sum(case when SEQUENCE='Sequence A' and (&cond) then 1 else 0 end),
            sum(case when SEQUENCE='Sequence B' and (&cond) then 1 else 0 end),
            sum(case when                          (&cond) then 1 else 0 end)
          into :cntA_&name trimmed,
               :cntB_&name trimmed,
               :cntT_&name trimmed
          from adsl;
    quit;
%mend get_cnt;

/* Age categories */
%get_cnt(ac_lt18,   AGE <  18)
%get_cnt(ac_18_65,  18 <= AGE < 65)
%get_cnt(ac_65_75,  65 <= AGE < 75)
%get_cnt(ac_ge75,   AGE >= 75)

/* Age categories (2-group) */
%get_cnt(ac_lt75,   AGE <  75)
%get_cnt(ac_ge75b,  AGE >= 75)

/* Sex  (SEX_STD: 1=Female, 2=Male) */
%get_cnt(male,      SEX_STD = 2)
%get_cnt(female,    SEX_STD = 1)

/* Race flag columns */
%get_cnt(racea,     RACEA  = 1)
%get_cnt(racec,     RACEC  = 1)
%get_cnt(raceb,     RACEB  = 1)
%get_cnt(raced,     RACED  = 1)
%get_cnt(racee,     RACEE  = 1)
%get_cnt(raceo,     RACEO  = 1)
%get_cnt(racenr,    RACENR = 1)
%get_cnt(raceu,     RACEU  = 1)

/* Ethnicity  (ETHNIC_STD: 1=Hispanic, 2=Not Hispanic, 3=Not Reported, 4=Unknown) */
%get_cnt(eth1,      ETHNIC_STD = 1)
%get_cnt(eth2,      ETHNIC_STD = 2)
%get_cnt(eth3,      ETHNIC_STD = 3)
%get_cnt(eth4,      ETHNIC_STD = 4)

/* ══════════════════════════════════════════════════════════════════════
   6.  BUILD FORMATTED RESULTS DATASET
       SECTION=1 → bold section header row
       SECTION=0 → indented data row
   ══════════════════════════════════════════════════════════════════════ */

/* Inline n(%) formatter — used inside the DATA step */
%macro npct(cnt, N);
    iif(&cnt = 0,
        '0',
        strip(put(&cnt, best8.)) || ' (' ||
        strip(put(&cnt / &N * 100, 5.1)) || ')')
%mend npct;

data results;
    length ORDER 8 SECTION 8 LABEL $60 COL_A $20 COL_B $20 COL_T $20;

    /* ── Age ─────────────────────────────────────────────────────── */
    ORDER=10; SECTION=1; LABEL='Age (years)';
    COL_A=''; COL_B=''; COL_T=''; output;

    ORDER=11; SECTION=0; LABEL='n';
    COL_A=strip(put(&nA, best8.));
    COL_B=strip(put(&nB, best8.));
    COL_T=strip(put(&nT, best8.));
    output;

    ORDER=12; SECTION=0; LABEL='Mean (SD)';
    COL_A=strip(put(&mA,   5.1)) || ' (' || strip(put(&sA, 5.2)) || ')';
    COL_B=strip(put(&mB,   5.1)) || ' (' || strip(put(&sB, 5.2)) || ')';
    COL_T=strip(put(&mT,   5.1)) || ' (' || strip(put(&sT, 5.2)) || ')';
    output;

    ORDER=13; SECTION=0; LABEL='Median';
    COL_A=strip(put(&medA, 5.1));
    COL_B=strip(put(&medB, 5.1));
    COL_T=strip(put(&medT, 5.1));
    output;

    ORDER=14; SECTION=0; LABEL='Min, Max';
    COL_A=strip(put(&minA, 4.)) || ', ' || strip(put(&maxA, 4.));
    COL_B=strip(put(&minB, 4.)) || ', ' || strip(put(&maxB, 4.));
    COL_T=strip(put(&minT, 4.)) || ', ' || strip(put(&maxT, 4.));
    output;

    /* ── Age Category 1 ──────────────────────────────────────────── */
    ORDER=20; SECTION=1; LABEL='Age Category, n (%)';
    COL_A=''; COL_B=''; COL_T=''; output;

    ORDER=21; SECTION=0; LABEL='<18 years';
    COL_A=%npct(&cntA_ac_lt18,  &nA);
    COL_B=%npct(&cntB_ac_lt18,  &nB);
    COL_T=%npct(&cntT_ac_lt18,  &nT);
    output;

    ORDER=22; SECTION=0; LABEL='18 to <65 years';
    COL_A=%npct(&cntA_ac_18_65, &nA);
    COL_B=%npct(&cntB_ac_18_65, &nB);
    COL_T=%npct(&cntT_ac_18_65, &nT);
    output;

    ORDER=23; SECTION=0; LABEL='65 to <75 years';
    COL_A=%npct(&cntA_ac_65_75, &nA);
    COL_B=%npct(&cntB_ac_65_75, &nB);
    COL_T=%npct(&cntT_ac_65_75, &nT);
    output;

    ORDER=24; SECTION=0; LABEL='>=75 years';
    COL_A=%npct(&cntA_ac_ge75,  &nA);
    COL_B=%npct(&cntB_ac_ge75,  &nB);
    COL_T=%npct(&cntT_ac_ge75,  &nT);
    output;

    /* ── Age Category 2 ──────────────────────────────────────────── */
    ORDER=30; SECTION=1; LABEL='Age Category, n (%)';
    COL_A=''; COL_B=''; COL_T=''; output;

    ORDER=31; SECTION=0; LABEL='< 75 years';
    COL_A=%npct(&cntA_ac_lt75,  &nA);
    COL_B=%npct(&cntB_ac_lt75,  &nB);
    COL_T=%npct(&cntT_ac_lt75,  &nT);
    output;

    ORDER=32; SECTION=0; LABEL='>= 75 years';
    COL_A=%npct(&cntA_ac_ge75b, &nA);
    COL_B=%npct(&cntB_ac_ge75b, &nB);
    COL_T=%npct(&cntT_ac_ge75b, &nT);
    output;

    /* ── Sex ─────────────────────────────────────────────────────── */
    ORDER=40; SECTION=1; LABEL='Sex, n (%)';
    COL_A=''; COL_B=''; COL_T=''; output;

    ORDER=41; SECTION=0; LABEL='Male';
    COL_A=%npct(&cntA_male,   &nA);
    COL_B=%npct(&cntB_male,   &nB);
    COL_T=%npct(&cntT_male,   &nT);
    output;

    ORDER=42; SECTION=0; LABEL='Female';
    COL_A=%npct(&cntA_female, &nA);
    COL_B=%npct(&cntB_female, &nB);
    COL_T=%npct(&cntT_female, &nT);
    output;

    /* ── Race ────────────────────────────────────────────────────── */
    ORDER=50; SECTION=1; LABEL='Race, n (%)';
    COL_A=''; COL_B=''; COL_T=''; output;

    ORDER=51; SECTION=0; LABEL='American Indian or Alaska Native';
    COL_A=%npct(&cntA_racea,  &nA); COL_B=%npct(&cntB_racea,  &nB); COL_T=%npct(&cntT_racea,  &nT); output;

    ORDER=52; SECTION=0; LABEL='Asian';
    COL_A=%npct(&cntA_racec,  &nA); COL_B=%npct(&cntB_racec,  &nB); COL_T=%npct(&cntT_racec,  &nT); output;

    ORDER=53; SECTION=0; LABEL='Black or African American';
    COL_A=%npct(&cntA_raceb,  &nA); COL_B=%npct(&cntB_raceb,  &nB); COL_T=%npct(&cntT_raceb,  &nT); output;

    ORDER=54; SECTION=0; LABEL='Native Hawaiian';
    COL_A=%npct(&cntA_raced,  &nA); COL_B=%npct(&cntB_raced,  &nB); COL_T=%npct(&cntT_raced,  &nT); output;

    ORDER=55; SECTION=0; LABEL='White';
    COL_A=%npct(&cntA_racee,  &nA); COL_B=%npct(&cntB_racee,  &nB); COL_T=%npct(&cntT_racee,  &nT); output;

    ORDER=56; SECTION=0; LABEL='Other';
    COL_A=%npct(&cntA_raceo,  &nA); COL_B=%npct(&cntB_raceo,  &nB); COL_T=%npct(&cntT_raceo,  &nT); output;

    ORDER=57; SECTION=0; LABEL='Not Reported';
    COL_A=%npct(&cntA_racenr, &nA); COL_B=%npct(&cntB_racenr, &nB); COL_T=%npct(&cntT_racenr, &nT); output;

    ORDER=58; SECTION=0; LABEL='Unknown';
    COL_A=%npct(&cntA_raceu,  &nA); COL_B=%npct(&cntB_raceu,  &nB); COL_T=%npct(&cntT_raceu,  &nT); output;

    /* ── Ethnicity ───────────────────────────────────────────────── */
    ORDER=60; SECTION=1; LABEL='Ethnicity, n (%)';
    COL_A=''; COL_B=''; COL_T=''; output;

    ORDER=61; SECTION=0; LABEL='Hispanic or Latino';
    COL_A=%npct(&cntA_eth1, &nA); COL_B=%npct(&cntB_eth1, &nB); COL_T=%npct(&cntT_eth1, &nT); output;

    ORDER=62; SECTION=0; LABEL='Not Hispanic or Latino';
    COL_A=%npct(&cntA_eth2, &nA); COL_B=%npct(&cntB_eth2, &nB); COL_T=%npct(&cntT_eth2, &nT); output;

    ORDER=63; SECTION=0; LABEL='Not Reported';
    COL_A=%npct(&cntA_eth3, &nA); COL_B=%npct(&cntB_eth3, &nB); COL_T=%npct(&cntT_eth3, &nT); output;

    ORDER=64; SECTION=0; LABEL='Unknown';
    COL_A=%npct(&cntA_eth4, &nA); COL_B=%npct(&cntB_eth4, &nB); COL_T=%npct(&cntT_eth4, &nT); output;
run;

/* ══════════════════════════════════════════════════════════════════════
   7.  OUTPUT  →  output/t1dm.docx
   ══════════════════════════════════════════════════════════════════════ */
ods listing close;

ods docx file="&base/output/t1dm.docx"
    style=journal
    options(orientation = 'landscape'
            margin_top    = '0.5in'
            margin_bottom = '0.5in'
            margin_left   = '0.5in'
            margin_right  = '0.5in');

title1 justify=center font_face='Courier New' font_size=10pt
    "Table 14.1.4.1.p3m";
title2 justify=center font_face='Courier New' font_size=10pt
    "Demographics and Baseline Characteristics";
title3 justify=center font_face='Courier New' font_size=10pt
    "All Randomized Population";

proc report data=results nowd split='|'
    style(report) = [font_face='Courier New' font_size=10pt
                     rules=none frame=hsides
                     bordertopcolor=black    bordertopwidth=2pt
                     borderbottomcolor=black borderbottomwidth=2pt]
    style(header) = [font_face='Courier New' font_size=10pt font_weight=bold
                     just=center background=white color=black
                     bordertopcolor=black    bordertopwidth=2pt
                     borderbottomcolor=black borderbottomwidth=1pt]
    style(column) = [font_face='Courier New' font_size=10pt
                     background=white color=black];

    columns ORDER SECTION LABEL COL_A COL_B COL_T;

    define ORDER   / order   noprint;
    define SECTION / display noprint;
    define LABEL   / display ' '
        style(column)=[cellwidth=3.8in just=left];
    define COL_A   / display "Sequence A|(N=&nA)|n (%)"
        style(column)=[cellwidth=1.9in just=center];
    define COL_B   / display "Sequence B|(N=&nB)|n (%)"
        style(column)=[cellwidth=1.9in just=center];
    define COL_T   / display "Total|(N=&nT)|n (%)"
        style(column)=[cellwidth=1.9in just=center];

    /* Bold section headers; indent data sub-rows */
    compute LABEL / character length=60;
        if SECTION = 1 then
            call define(_col_, 'style',
                'style=[font_weight=bold just=left cellwidth=3.8in
                        font_face="Courier New" font_size=10pt]');
        else
            call define(_col_, 'style',
                'style=[leftmargin=0.25in just=left cellwidth=3.8in
                        font_face="Courier New" font_size=10pt]');
    endcomp;

    /* Blank line before each section header */
    compute before ORDER;
        if SECTION = 1 then line ' ';
    endcomp;

run;

ods docx close;
ods listing;
title;

%put NOTE: Done — output saved to &base/output/t1dm.docx;
