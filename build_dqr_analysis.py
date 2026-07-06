"""
Build a WHO DQR Module 1 analysis workbook (DQR_Analysis.xlsx) from aggregated
DHIS2 exports.

Dimension 1 : report completeness & timeliness (reference year), per dataset x org unit.
Dimension 2a: consistency over time (reference year vs 3-year mean), sub-unit ratio
              vs district ratio, +/-33%.
Dimension 2b: outliers (reference-year monthly values, +/-2 SD moderate, +/-3 SD extreme).
Dimension 2c: related-indicator pairs (reference-year totals), +/-10%, with pairs
              pre-classified as validation-rule-constrained [fx] or free.
Plus        : four-year trend sheet (persistence of anomalies and rule behaviour).

Quick demo (synthetic data, no setup beyond `pip install xlrd openpyxl`):

    python build_dqr_analysis.py

Real use:

    python build_dqr_analysis.py --data-dir path/to/exports \
        --district "102 SANKHUWASABHA" --ref-year 2081

Expected files in --data-dir (Excel .xls exports from the DHIS2 pivot table /
reporting-rate apps; see README for the export recipe):

    mnh.xls              volume: maternal & newborn health elements
    immunization.xls     volume: immunization elements
    imnci.xls            volume: IMNCI / child-health elements
    nutrition.xls        volume: nutrition elements
    family_planning.xls  volume: family-planning elements
    tb.xls               volume: tuberculosis elements
    *rates*.xls          reporting rates: any file whose name contains "rates"
                         (dataset - "Reporting rate" / "Reporting rate on time",
                         one column per fiscal year)

The tracer-indicator registry (IND) and pair list (PAIRS) below are the
Sankhuwasabha, Nepal configuration described in the accompanying paper. Element
names differ between DHIS2 instances: adapt the matchers to your own data
dictionary before running on another district or country (a config-file
interface is planned; see README roadmap).

Months follow the Nepali fiscal year (Shrawan..Asar). For a Gregorian-calendar
DHIS2 instance, replace MONTHS/MONTH_ORDER and parse_month().
"""
import argparse, glob, os, sys
from collections import defaultdict
from statistics import mean, pstdev

import xlrd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding='utf-8')

# ── CLI ───────────────────────────────────────────────────────────────────────
ap = argparse.ArgumentParser(description='WHO DQR Module 1 workbook from DHIS2 exports')
ap.add_argument('--data-dir', default='example_data',
                help='folder with the .xls exports (default: example_data — synthetic demo)')
ap.add_argument('--out', default=None,
                help='output workbook path (default: <data-dir>/DQR_Analysis.xlsx)')
ap.add_argument('--district', default='000 DEMO DISTRICT',
                help='org-unit name of the district row in the exports')
ap.add_argument('--ref-year', type=int, default=2081,
                help='reference fiscal year start (default 2081 = FY 2081/82 BS)')
args = ap.parse_args()

ROOT = args.data_dir
OUT = args.out or os.path.join(ROOT, 'DQR_Analysis.xlsx')
DISTRICT = args.district
REF = args.ref_year
COMP = [REF - 3, REF - 2, REF - 1]

# ── Nepali fiscal-year month mapping ──────────────────────────────────────────
MONTHS = {'Shrawan':1,'Bhadra':2,'Ashwin':3,'Kartik':4,'Mangsir':5,'Poush':6,
          'Magh':7,'Falgun':8,'Chaitra':9,'Baishak':10,'Jestha':11,'Asar':12}
MONTH_ORDER = ['Shrawan','Bhadra','Ashwin','Kartik','Mangsir','Poush',
               'Magh','Falgun','Chaitra','Baishak','Jestha','Asar']

def fylab(y):
    return f'FY{y}/{str(y + 1)[-2:]}'

def parse_month(h):
    name, y = h.rsplit(' ', 1)
    name = name.strip(); y = int(y)
    mno = MONTHS[name]
    fy = y - (1 if mno >= 10 else 0)     # Baishak/Jestha/Asar belong to prior FY start
    return fy, mno

# ── Volume-file loading ───────────────────────────────────────────────────────
def load_volume(f):
    wb = xlrd.open_workbook(f); sh = wb.sheet_by_index(0)
    hdr = [str(sh.cell_value(1, c)).strip() for c in range(sh.ncols)]
    monthcols = {c: parse_month(hdr[c]) for c in range(2, sh.ncols) if hdr[c]}
    data = defaultdict(dict)
    for r in range(2, sh.nrows):
        ou = str(sh.cell_value(r, 0)).strip(); dn = str(sh.cell_value(r, 1)).strip()
        if not ou or not dn:
            continue
        vals = {}
        for c in monthcols:
            v = sh.cell_value(r, c)
            vals[c] = float(v) if isinstance(v, (int, float)) else 0.0
        data[ou][dn] = vals
    return data, monthcols

def series_for(data_org, monthcols, matcher):
    s = defaultdict(float)
    for dn, vals in data_org.items():
        if matcher(dn):
            for c, v in vals.items():
                s[monthcols[c]] += v
    return s

def annual(series, fy):
    return sum(v for (f, m), v in series.items() if f == fy)

def ref_months(series):
    return [series.get((REF, m), 0.0) for m in range(1, 13)]

# ── Matchers ──────────────────────────────────────────────────────────────────
def pref(p):   return lambda dn: dn.startswith(p)
def exact(*n): s = set(n); return lambda dn: dn in s
def fp_new(dn): return ('Temporary FP Method-' in dn) and ('-New Users' in dn)

# volume file map
VF = {k: os.path.join(ROOT, v) for k, v in {
    'mnh':'mnh.xls','imm':'immunization.xls','imnci':'imnci.xls',
    'nut':'nutrition.xls','fp':'family_planning.xls','tb':'tb.xls'}.items()}
missing = [f for f in VF.values() if not os.path.exists(f)]
if missing:
    sys.exit('Missing volume export(s): ' + ', '.join(missing) +
             '\nRun make_synthetic_data.py first for the demo, or point --data-dir at your exports.')

# ══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION — tracer indicators and related pairs (Sankhuwasabha, Nepal).
# Adapt element names/matchers to your DHIS2 data dictionary before real use.
# ══════════════════════════════════════════════════════════════════════════════

# indicator registry: key -> (label, file, matcher, T?, O?)
IND = {
 'ANC1':      ('ANC 1st visit (any time)', 'mnh', pref('Safe Motherhood Program-Antenatal Checkup-First ANC Visit (any time)'), 1,1),
 'INSTDEL':   ('Institutional delivery (Σ delivery types)', 'mnh', pref('Safe Motherhood Program-Type of Delivery-'), 1,1),
 'SBA':       ('SBA-attended deliveries (facility)', 'mnh', exact('MNH-Delivery Service-Skilled Birth Attendants (SBA)Facility'), 0,0),
 'BCG':       ('BCG doses', 'imm', exact('Immunization Program-Vaccine Type-Children Immunized-BCG Doses'), 1,1),
 'PENTA1':    ('Penta 1 (DPT-HepB-Hib 1st)', 'imm', exact('Immunization Program-Vaccine Type-Dose-Children Immunized-DPT-HepB-Hib-1st'), 1,1),
 'PENTA3':    ('Penta 3 (DPT-HepB-Hib 3rd)', 'imm', exact('Immunization Program-Vaccine Type-Dose-Children Immunized-DPT-HepB-Hib-3rd'), 0,0),
 'PCV1':      ('PCV 1st', 'imm', exact('Immunization Program-Vaccine Type-Dose-Children Immunized-PCV-1st'), 0,0),
 'MR1':       ('Measles/Rubella 9-11 m', 'imm', exact('Immunization Program-Children Immunized-Measles/Rubella-9-11 Months'), 1,1),
 'FPNEW':     ('New FP acceptors (Σ Pills+Depo+IUCD+Implant)', 'fp', fp_new, 1,1),
 'IRON':      ('Iron tablets at 1st time', 'nut', exact('Nutrition-Pregnant Women Receiving-Iron Tablets at 1st time'), 0,0),
 'DEWORM':    ('Deworming tablets (pregnant women)', 'nut', exact('Nutrition-Pregnant Women Receiving-Deworming Tablets'), 0,0),
 'GM011':     ('Growth monitoring 0-11 m (Σ N+M+S)', 'nut', pref('Nutrition-Registered for GM-New Visit 0-11 Months'), 1,1),
 'DIAR':      ('Diarrhoea cases 2-59 m (Σ classes)', 'imnci', pref('CBIMCI-(2-59Months)-Classification-Diarrhoea-'), 1,0),
 'ORS':       ('ORS & Zinc treated', 'imnci', exact('CBIMCI-(2-59Months)-Treatment-ORS & Zinc'), 0,0),
 'PNEU':      ('Pneumonia cases 2-59 m', 'imnci', exact('CBIMCI-(2-59Months)-Classification-ARI-Pneumonia'), 0,0),
 'AMOX':      ('Amoxicillin treated 2-59 m', 'imnci', exact('CBIMCI-(2-59Months)-Treatment-Amoxicillin'), 0,0),
 'TBNOTIF':   ('TB notified (New + Relapse)', 'tb', exact('TB-Age group-All New','TB-Age group-All Relapse'), 1,1),
}
T_KEYS = [k for k,v in IND.items() if v[3]]
O_KEYS = [k for k,v in IND.items() if v[4]]

# related pairs: (id, A, B, type, note)  type: eq | dropout | ratio
# [fx] = pair enforced by a DHIS2 validation rule at data entry in this
# configuration -> interpret only as rule compliance, never as independent
# agreement (see paper / Table S2).
PAIRS = [
 ('P1','ANC1','DEWORM','eq','Deworming given at 1st ANC'),
 ('P2','IRON','DEWORM','eq','[fx] Iron 1st time = Deworming'),
 ('P3','INSTDEL','SBA','ratio','SBA-attended ≤ institutional; ratio stable vs district'),
 ('P4','PENTA1','PENTA3','dropout','Penta1 → Penta3 dropout'),
 ('P5','PENTA1','PCV1','eq','[fx] PCV1 = Penta1'),
 ('P6','BCG','PENTA1','eq','Birth cohort reaching vaccination'),
 ('P7','DIAR','ORS','eq','[fx] Diarrhoea = ORS & Zinc'),
 ('P8','PNEU','AMOX','eq','Pneumonia should be antibiotic-treated'),
]
FX = {'P2','P5','P7','P8'}

# ── Load all volume files & build per-org indicator series ────────────────────
loaded = {k: load_volume(f) for k, f in VF.items()}
orgs = sorted(loaded['imm'][0].keys())
if DISTRICT not in orgs:
    sys.exit(f'District org unit "{DISTRICT}" not found in exports. '
             f'Org units present: {", ".join(orgs)}')
palikas = [o for o in orgs if o != DISTRICT]

# series[key][org] = {(fy,mno):val}
series = {k: {} for k in IND}
for k,(lab,fk,matcher,_,_) in IND.items():
    data, mcols = loaded[fk]
    for o in data:
        series[k][o] = series_for(data[o], mcols, matcher)

# ── Dimension 1: completeness & timeliness (reporting-rate files) ─────────────
RATE_FILES = sorted(glob.glob(os.path.join(ROOT, '*rates*.xls')))
if not RATE_FILES:
    sys.exit(f'No reporting-rate export found (looked for *rates*.xls in {ROOT}).')

def load_rates(f):
    wb = xlrd.open_workbook(f); sh = wb.sheet_by_index(0)
    hdr = [str(sh.cell_value(1,c)).strip() for c in range(sh.ncols)]
    yidx = hdr.index(str(REF))
    rows = defaultdict(dict)   # (org, dataset) -> {metric: value}
    for r in range(2, sh.nrows):
        ou = str(sh.cell_value(r,0)).strip(); dn = str(sh.cell_value(r,1)).strip()
        if ' - ' not in dn: continue
        ds, metric = dn.rsplit(' - ',1)
        v = sh.cell_value(r, yidx)
        rows[(ou, ds.strip())][metric.strip()] = (float(v) if isinstance(v,(int,float)) else None)
    return rows

d1 = {}
for f in RATE_FILES:
    d1.update(load_rates(f))
datasets = sorted({ds for (_,ds) in d1})

# ── openpyxl workbook ─────────────────────────────────────────────────────────
wb = openpyxl.Workbook()
BOLD = Font(bold=True); WHITEB = Font(bold=True, color='FFFFFF')
HDR = PatternFill('solid', fgColor='305496')
FLAG = PatternFill('solid', fgColor='FFC7CE')     # red-ish
OKF  = PatternFill('solid', fgColor='C6EFCE')     # green
WARN = PatternFill('solid', fgColor='FFEB9C')     # amber
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
thin = Side(style='thin', color='D9D9D9'); BORD = Border(thin,thin,thin,thin)

def sheet(title):
    ws = wb.create_sheet(title); return ws
def hrow(ws, r, cells, widths=None):
    for c, val in enumerate(cells, 1):
        cell = ws.cell(r, c, val); cell.font = WHITEB; cell.fill = HDR
        cell.alignment = CEN; cell.border = BORD
    if widths:
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
def short(o):   # readable district label
    return f'District ({DISTRICT.title()})' if o == DISTRICT else o

# —— README ——
ws = wb.active; ws.title = '0_README'
ws.column_dimensions['A'].width = 100
lines = [
 ('WHO DQR Module 1 — routine data quality analysis', True),
 ('', False),
 (f'District org unit: {DISTRICT}', False),
 (f'Reference year: {fylab(REF)} (Shrawan {REF} – Asar {REF+1}).', False),
 (f'Comparison years: {", ".join(fylab(y) for y in COMP)}.', False),
 (f'Org units: district + {len(palikas)} sub-district local levels.', False),
 ('', False),
 ('Sheets:', True),
 ('  1_D1_Completeness_Timeliness — % reporting completeness & on-time, per dataset x org (ref year). Flag <90%.', False),
 ('  2_D2a_Consistency_Over_Time  — sub-unit ref-year/3-yr-mean ratio vs district ratio. Flag if outside ±33%.', False),
 ('  3_D2b_Outliers               — ref-year monthly values; moderate ±2 SD, extreme ±3 SD. Flag unit if ≥5% moderate.', False),
 ('  4_D2c_Related_Pairs          — ref-year totals; predictable pairs within ±10% (dropout/logical checks noted).', False),
 ('  5_Summary_Report_Card        — per-unit composite of all four dimensions.', False),
 ('  6_Trends_4yr                 — district annual totals & pair metrics across all 4 years; persistence of anomalies and validation-rule (fx) behaviour over time.', False),
 ('', False),
 ('Benchmarks: completeness 100% target / ≥90% acceptable; timeliness ≥90%; consistency-over-time ±33%;', False),
 (f'outliers ±2/±3 SD (flag ≥5% moderate over {len(O_KEYS)} indicators × 12 months = {len(O_KEYS)*12}); related pairs ±10%.', False),
 ('Pairs marked [fx] are enforced by DHIS2 validation rules at data entry: they measure rule', False),
 ('compliance, not independent agreement. Consistency conclusions should rest on the free pairs.', False),
 ('Derived indicators are summed from component DHIS2 elements (see the IND registry in the script).', False),
 ('Generated by build_dqr_analysis.py (https://github.com/-/dhis2-dqr-pipeline).', False),
]
for i,(txt,b) in enumerate(lines,1):
    c = ws.cell(i,1,txt); c.font = Font(bold=b, size=13 if (b and i==1) else 11)
    c.alignment = Alignment(wrap_text=True, vertical='top')

# —— Sheet 1: D1 ——
ws = sheet('1_D1_Completeness_Timeliness')
hrow(ws,1,['Dataset','Org unit','Completeness %','Timeliness %','Flag'],
      [40,34,16,16,26])
r = 2
d1_flags = defaultdict(list)  # org -> list of dataset flags
ord_orgs = [DISTRICT] + palikas
for ds in datasets:
    for o in ord_orgs:
        rec = d1.get((o, ds))
        comp = rec.get('Reporting rate') if rec else None
        timel = rec.get('Reporting rate on time') if rec else None
        ws.cell(r,1,ds).alignment = CEN
        ws.cell(r,2,short(o)).alignment = CEN
        cc = ws.cell(r,3, round(comp,1) if comp is not None else 'NR')
        ct = ws.cell(r,4, round(timel,1) if timel is not None else 'NR')
        flags = []
        if isinstance(comp,float) and comp < 90:
            cc.fill = FLAG; flags.append('completeness<90%')
        elif isinstance(comp,float):
            cc.fill = OKF
        if isinstance(timel,float) and timel < 90:
            ct.fill = FLAG; flags.append('timeliness<90%')
        elif isinstance(timel,float):
            ct.fill = OKF
        fl = ws.cell(r,5, '; '.join(flags) if flags else 'OK')
        fl.alignment = CEN
        if flags and o != DISTRICT: d1_flags[o].append(ds)
        for c in range(1,6): ws.cell(r,c).border = BORD
        r += 1
ws.freeze_panes = 'A2'

# —— Sheet 2: D2a consistency over time ——
ws = sheet('2_D2a_Consistency_Over_Time')
hrow(ws,1,['Indicator','Org unit','Ref-yr total','3-yr mean','Unit ratio',
           'District ratio','Deviation (U/D)','Flag (±33%)'],
      [38,30,13,12,12,13,15,16])
r = 2
cot_flags = defaultdict(int)
for k in T_KEYS:
    lab = IND[k][0]
    d_ref = annual(series[k][DISTRICT], REF)
    d_mean = mean([annual(series[k][DISTRICT], y) for y in COMP])
    ratio_d = (d_ref/d_mean) if d_mean else None
    for o in palikas:
        p_ref = annual(series[k][o], REF)
        p_mean = mean([annual(series[k][o], y) for y in COMP])
        ratio_p = (p_ref/p_mean) if p_mean else None
        dev = (ratio_p/ratio_d) if (ratio_p is not None and ratio_d) else None
        ws.cell(r,1,lab).alignment = CEN
        ws.cell(r,2,short(o)).alignment = CEN
        ws.cell(r,3,round(p_ref,0))
        ws.cell(r,4,round(p_mean,1))
        ws.cell(r,5,round(ratio_p,2) if ratio_p is not None else 'NR')
        ws.cell(r,6,round(ratio_d,2) if ratio_d is not None else 'NR')
        cd = ws.cell(r,7,round(dev,2) if dev is not None else 'NR')
        flagged = dev is not None and (dev < 0.67 or dev > 1.33)
        fc = ws.cell(r,8,'FLAG' if flagged else ('NR' if dev is None else 'OK'))
        if flagged:
            cd.fill = FLAG; fc.fill = FLAG; cot_flags[o]+=1
        elif dev is not None:
            fc.fill = OKF
        for c in range(1,9): ws.cell(r,c).border = BORD; ws.cell(r,c).alignment = CEN
        r += 1
ws.freeze_panes = 'C2'

# —— Sheet 3: D2b outliers ——
ws = sheet('3_D2b_Outliers')
hdr3 = ['Indicator','Org unit','Mean','SD','#Moderate(±2SD)','#Extreme(±3SD)','Flagged months']
hrow(ws,1,hdr3,[36,30,10,10,15,15,52])
r = 2
out_mod = defaultdict(int)   # org -> moderate flagged months
OUT_DEN = len(O_KEYS) * 12
for k in O_KEYS:
    lab = IND[k][0]
    for o in palikas:
        vals = ref_months(series[k][o])
        m = mean(vals); sd = pstdev(vals)
        mod = ext = 0; flagged_mo = []
        for i,v in enumerate(vals):
            if sd == 0: continue
            z = (v - m)/sd
            if abs(z) > 3: ext += 1; mod += 1; flagged_mo.append(f'{MONTH_ORDER[i]}(E)')
            elif abs(z) > 2: mod += 1; flagged_mo.append(f'{MONTH_ORDER[i]}(M)')
        ws.cell(r,1,lab).alignment = CEN
        ws.cell(r,2,short(o)).alignment = CEN
        ws.cell(r,3,round(m,1)); ws.cell(r,4,round(sd,1))
        cm = ws.cell(r,5,mod); ce = ws.cell(r,6,ext)
        ws.cell(r,7,', '.join(flagged_mo) if flagged_mo else '—').alignment = Alignment(wrap_text=True)
        if mod: cm.fill = WARN
        if ext: ce.fill = FLAG
        out_mod[o] += mod
        for c in range(1,7): ws.cell(r,c).border = BORD
        r += 1
ws.freeze_panes = 'C2'

# —— Sheet 4: D2c related pairs ——
ws = sheet('4_D2c_Related_Pairs')
hrow(ws,1,['Pair','Indicator A','Indicator B','Org unit','A (ref yr)','B (ref yr)',
           'Ratio/Metric','Check','Flag'],[6,30,30,30,11,11,14,26,10])
r = 2
pair_flags = defaultdict(int)
for pid, ak, bk, ptype, note in PAIRS:
    la, lb = IND[ak][0], IND[bk][0]
    dA = annual(series[ak][DISTRICT], REF); dB = annual(series[bk][DISTRICT], REF)
    dratio = (dB/dA) if dA else None      # district reference ratio (for 'ratio' pairs)
    for o in ([DISTRICT] + palikas):
        A = annual(series[ak][o], REF); B = annual(series[bk][o], REF)
        flagged = False; metric = ''; check = ''
        if ptype == 'dropout':
            drop = ((A-B)/A*100) if A else None
            metric = f'{drop:.1f}% dropout' if drop is not None else 'NR'
            check = 'dropout ≤10% & Penta1≥Penta3'
            flagged = drop is None or drop > 10 or drop < 0
        elif ptype == 'ratio':
            ratio = (B/A) if A else None
            metric = (f'{ratio:.2f} (dist {dratio:.2f})' if ratio is not None and dratio
                      else 'NR')
            check = 'B≤A; ratio within ±10% of district'
            if ratio is None or dratio is None:
                flagged = True
            elif B > A * 1.02:                      # B exceeds A -> logical error
                flagged = True
            else:
                flagged = abs(ratio/dratio - 1) > 0.10
        else:  # eq
            ratio = (A/B) if B else None
            metric = f'{ratio:.2f}' if ratio is not None else 'NR'
            check = 'within ±10%'
            flagged = ratio is None or ratio > 1.10 or ratio < 0.90
        ws.cell(r,1,pid + (' [fx]' if pid in FX else '')); ws.cell(r,2,la); ws.cell(r,3,lb)
        ws.cell(r,4,short(o)); ws.cell(r,5,round(A,0)); ws.cell(r,6,round(B,0))
        cmet = ws.cell(r,7,metric); cf = ws.cell(r,8,check)
        cfl = ws.cell(r,9,'FLAG' if flagged else 'OK')
        if flagged:
            cmet.fill = FLAG; cfl.fill = FLAG
            if o != DISTRICT: pair_flags[o]+=1
        else:
            cfl.fill = OKF
        for c in range(1,10): ws.cell(r,c).border = BORD; ws.cell(r,c).alignment = CEN
        r += 1
ws.freeze_panes = 'E2'

# —— Sheet 5: summary report card ——
ws = sheet('5_Summary_Report_Card')
hrow(ws,1,['Local level','D1 datasets <90%','D2a over-time flags (of %d)'%len(T_KEYS),
           'D2b moderate outlier %% (of %d)'%OUT_DEN,'D2c pair flags (of %d)'%len(PAIRS),'Overall'],
      [32,20,22,24,20,16])
r = 2
for o in palikas:
    d1n = len(d1_flags.get(o,[]))
    cot = cot_flags.get(o,0)
    outp = out_mod.get(o,0)/OUT_DEN*100
    pf = pair_flags.get(o,0)
    ws.cell(r,1,short(o)).alignment = CEN
    c1 = ws.cell(r,2,d1n); c2 = ws.cell(r,3,cot)
    c3 = ws.cell(r,4,f'{outp:.1f}%'); c4 = ws.cell(r,5,pf)
    if d1n: c1.fill = FLAG
    else: c1.fill = OKF
    if cot: c2.fill = WARN if cot<=2 else FLAG
    else: c2.fill = OKF
    if outp >= 5: c3.fill = FLAG
    else: c3.fill = OKF
    if pf: c4.fill = WARN if pf<=2 else FLAG
    else: c4.fill = OKF
    issues = (1 if d1n else 0)+(1 if cot else 0)+(1 if outp>=5 else 0)+(1 if pf else 0)
    ov = ws.cell(r,6, 'Good' if issues==0 else ('Review' if issues<=2 else 'Priority'))
    ov.fill = OKF if issues==0 else (WARN if issues<=2 else FLAG)
    for c in range(1,7): ws.cell(r,c).border = BORD; ws.cell(r,c).alignment = CEN
    r += 1
ws.freeze_panes = 'A2'

# —— Sheet 6: 4-year trends (district + sub-unit persistence) ——
ws = sheet('6_Trends_4yr')
YEARS = COMP + [REF]

r = 1
c = ws.cell(r,1,'A. District annual totals by tracer indicator'); c.font = BOLD; r += 1
hrow(ws,r,['Indicator'] + [fylab(y) for y in YEARS] + [f'Δ ref vs {fylab(YEARS[0])} (%)'],
      [42,12,12,12,12,18]); r += 1
for k,(lab,_,_,_,_) in IND.items():
    vals = [annual(series[k][DISTRICT], y) for y in YEARS]
    ws.cell(r,1,lab)
    for j,v in enumerate(vals):
        ws.cell(r,2+j,round(v,0))
    chg = ((vals[-1]-vals[0])/vals[0]*100) if vals[0] else None
    cc = ws.cell(r,6, f'{chg:+.1f}%' if chg is not None else 'NR')
    if chg is not None and abs(chg) > 33: cc.fill = WARN
    for cc2 in range(1,7): ws.cell(r,cc2).border = BORD
    r += 1
r += 1

c = ws.cell(r,1,'B. District pair metrics by year (fx pairs marked — validation-rule behaviour over time)'); c.font = BOLD; r += 1
hrow(ws,r,['Pair','Metric'] + [fylab(y) for y in YEARS],[8,46,12,12,12,12]); r += 1
for pid, ak, bk, ptype, note in PAIRS:
    la, lb = IND[ak][0], IND[bk][0]
    ws.cell(r,1,pid + (' [fx]' if pid in FX else ''))
    if ptype == 'dropout':
        desc = f'{la} → {lb} dropout %'
    elif ptype == 'ratio':
        desc = f'{lb} / {la}'
    else:
        desc = f'{la} / {lb}'
    ws.cell(r,2,desc)
    for j,y in enumerate(YEARS):
        A = annual(series[ak][DISTRICT], y); B = annual(series[bk][DISTRICT], y)
        if ptype == 'dropout':
            v = ((A-B)/A*100) if A else None
            cell = ws.cell(r,3+j, f'{v:+.1f}%' if v is not None else 'NR')
            if v is not None and (v < 0 or v > 10): cell.fill = FLAG
        elif ptype == 'ratio':
            v = (B/A) if A else None
            cell = ws.cell(r,3+j, round(v,2) if v is not None else 'NR')
        else:
            v = (A/B) if B else None
            cell = ws.cell(r,3+j, round(v,2) if v is not None else 'NR')
            if v is not None and (v < 0.90 or v > 1.10): cell.fill = FLAG
            elif v is not None: cell.fill = OKF
    for cc2 in range(1,7): ws.cell(r,cc2).border = BORD
    r += 1
r += 1

c = ws.cell(r,1,'C. Penta-1 → Penta-3 dropout (%) by unit and year — persistence of the negative-dropout anomaly'); c.font = BOLD; r += 1
hrow(ws,r,['Org unit'] + [fylab(y) for y in YEARS] + ['Years negative (of 4)'],
      [32,12,12,12,12,18]); r += 1
for o in [DISTRICT] + palikas:
    ws.cell(r,1,short(o))
    neg = 0
    for j,y in enumerate(YEARS):
        A = annual(series['PENTA1'][o], y); B = annual(series['PENTA3'][o], y)
        v = ((A-B)/A*100) if A else None
        cell = ws.cell(r,2+j, f'{v:+.1f}%' if v is not None else 'NR')
        if v is not None and v < 0: cell.fill = FLAG; neg += 1
    cn = ws.cell(r,6,neg)
    if neg >= 3: cn.fill = FLAG
    elif neg: cn.fill = WARN
    for cc2 in range(1,7): ws.cell(r,cc2).border = BORD
    r += 1
r += 1

c = ws.cell(r,1,'D. BCG / Penta-1 ratio by unit and year — persistence of BCG < Penta-1'); c.font = BOLD; r += 1
hrow(ws,r,['Org unit'] + [fylab(y) for y in YEARS] + ['Years <0.90 (of 4)'],
      [32,12,12,12,12,18]); r += 1
for o in [DISTRICT] + palikas:
    ws.cell(r,1,short(o))
    low = 0
    for j,y in enumerate(YEARS):
        A = annual(series['BCG'][o], y); B = annual(series['PENTA1'][o], y)
        v = (A/B) if B else None
        cell = ws.cell(r,2+j, round(v,2) if v is not None else 'NR')
        if v is not None and v < 0.90: cell.fill = FLAG; low += 1
    cl = ws.cell(r,6,low)
    if low >= 3: cl.fill = FLAG
    elif low: cl.fill = WARN
    for cc2 in range(1,7): ws.cell(r,cc2).border = BORD
    r += 1
ws.freeze_panes = 'B2'

wb.save(OUT)
print(f'Saved {OUT}')
print(f'Datasets (D1): {len(datasets)} | Sub-units: {len(palikas)} | T:{len(T_KEYS)} O:{len(O_KEYS)} pairs:{len(PAIRS)}')
print('Sanity — district ANC1 ref-year total:', annual(series["ANC1"][DISTRICT], REF))
print('Sanity — district Inst.delivery ref-year total:', annual(series["INSTDEL"][DISTRICT], REF))
print('Sanity — district TB notified ref-year total:', annual(series["TBNOTIF"][DISTRICT], REF))
