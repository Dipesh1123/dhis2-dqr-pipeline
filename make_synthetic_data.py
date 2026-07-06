"""
Generate the synthetic demo exports in example_data/.

Every number is invented (fixed random seed, so the output is reproducible).
The files imitate the layout of DHIS2 pivot-table .xls exports: one row per
(org unit, data element), one column per month across four Nepali fiscal
years, plus a reporting-rates export for completeness/timeliness.

The synthetic district deliberately reproduces the *kinds* of patterns the
pipeline is designed to surface, so the demo workbook is instructive:

  - two related-indicator pairs snap to exact 1.00 agreement from FY2080/81
    (simulating DHIS2 validation rules taking effect),
  - Penta-1 -> Penta-3 dropout drifts negative over the four years,
  - BCG < Penta-1 everywhere except one unit (a birthing-centre pattern),
  - one unit under-records SBA attendance relative to deliveries,
  - a handful of extreme monthly outliers,
  - a few reporting rates below the 90% benchmark.

Run:  python make_synthetic_data.py     (needs xlwt: pip install xlwt)
Then: python build_dqr_analysis.py
"""
import os, random, sys

try:
    import xlwt
except ImportError:
    sys.exit("xlwt is required to (re)generate the demo data: pip install xlwt")

random.seed(20260702)

OUTDIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'example_data')
os.makedirs(OUTDIR, exist_ok=True)

FYS = [2078, 2079, 2080, 2081]           # fiscal-year starts (BS)
MONTH_ORDER = ['Shrawan','Bhadra','Ashwin','Kartik','Mangsir','Poush',
               'Magh','Falgun','Chaitra','Baishak','Jestha','Asar']
DISTRICT = '000 DEMO DISTRICT'
PALIKAS = [f'Demo Palika {i:02d}' for i in range(1, 11)]

def month_label(fy, mi):
    # last three months of the fiscal year carry the next calendar-year label
    return f'{MONTH_ORDER[mi]} {fy + (1 if mi >= 9 else 0)}'

ALL_MONTHS = [(fy, mi) for fy in FYS for mi in range(12)]

def series(mean_val, cv=0.15, season=None, trend=None):
    """Random monthly counts around mean_val for all four years."""
    vals = {}
    for fy in FYS:
        t = trend.get(fy, 1.0) if trend else 1.0
        for mi in range(12):
            sfac = season[mi] if season else 1.0
            m = mean_val * t * sfac
            vals[(fy, mi)] = max(0, int(round(random.gauss(m, m * cv + 0.3))))
    return vals

def addv(*srcs):
    return {k: sum(s[k] for s in srcs) for k in ALL_MONTHS}

def derived(src, factor_by_fy):
    """Copy src scaled per fiscal year: factor None => exact copy (rule-enforced)."""
    vals = {}
    for k, v in src.items():
        fac, cv = factor_by_fy[k[0]]
        if fac is None:
            vals[k] = v
        else:
            vals[k] = max(0, int(round(v * fac * random.gauss(1, cv))))
    return vals

# element names (must match the matchers in build_dqr_analysis.py)
E_ANC_LT  = 'Safe Motherhood Program-Antenatal Checkup-First ANC Visit (any time)-< 20 Years'
E_ANC_GE  = 'Safe Motherhood Program-Antenatal Checkup-First ANC Visit (any time)-≥ 20 Years'
DELIV = [f'Safe Motherhood Program-Type of Delivery-{t}' for t in
         ['Spontaneous Vaginal Delivery-Cephalic', 'Spontaneous Vaginal Delivery-Breech',
          'Vaccum Delivery-Cephalic', 'Vaccum Delivery-Breech',
          'C-S Delivery-Cephalic', 'C-S Delivery-Breech', 'C-S Delivery-Shoulder']]
DELIV_MEANS = [12, 0.8, 1.2, 0.3, 2.5, 0.4, 0.2]
E_SBA = 'MNH-Delivery Service-Skilled Birth Attendants (SBA)Facility'
E_BCG = 'Immunization Program-Vaccine Type-Children Immunized-BCG Doses'
E_P1  = 'Immunization Program-Vaccine Type-Dose-Children Immunized-DPT-HepB-Hib-1st'
E_P3  = 'Immunization Program-Vaccine Type-Dose-Children Immunized-DPT-HepB-Hib-3rd'
E_PCV = 'Immunization Program-Vaccine Type-Dose-Children Immunized-PCV-1st'
E_MR  = 'Immunization Program-Children Immunized-Measles/Rubella-9-11 Months'
E_IRON = 'Nutrition-Pregnant Women Receiving-Iron Tablets at 1st time'
E_DEW  = 'Nutrition-Pregnant Women Receiving-Deworming Tablets'
GM = [f'Nutrition-Registered for GM-New Visit 0-11 Months - {g}' for g in
      ['Normal', 'Moderate', 'Severe']]
GM_MEANS = [30, 3, 0.5]
DIAR = [f'CBIMCI-(2-59Months)-Classification-Diarrhoea-{d}' for d in
        ['No Dehydration', 'Some Dehydration', 'Severe Dehydration',
         'Dysentery', 'Prolonged Diarrhoea']]
DIAR_MEANS = [20, 4, 0.5, 1, 0.3]
E_ORS  = 'CBIMCI-(2-59Months)-Treatment-ORS & Zinc'
E_PNEU = 'CBIMCI-(2-59Months)-Classification-ARI-Pneumonia'
E_AMOX = 'CBIMCI-(2-59Months)-Treatment-Amoxicillin'
FP = [f'Family Planning Program-Temporary FP Method-{m}-New Users-{a}'
      for m in ['Pills', 'Depo', 'IUCD', 'Implant (5 Years)']
      for a in ['< 20 Years', '≥ 20 Years']]
FP_MEANS = [0.8, 4, 1, 5, 0.2, 1, 0.5, 2]
E_TBN = 'TB-Age group-All New'
E_TBR = 'TB-Age group-All Relapse'

SUMMER = [1.5 if mi in (0, 10, 11) else 1.0 for mi in range(12)]   # diarrhoea season
WINTER = [1.6 if mi in (5, 6, 7) else 1.0 for mi in range(12)]     # pneumonia season

# rule-enforcement timelines (None = exact copy = validation rule active)
RULE_2080 = {2078: (None, 0), 2079: (None, 0), 2080: (None, 0), 2081: (None, 0)}
def before_rule(f78, cv78, f79, cv79):
    return {2078: (f78, cv78), 2079: (f79, cv79), 2080: (None, 0), 2081: (None, 0)}

data = {}   # org -> element -> {(fy,mi): value}
for idx, p in enumerate(PALIKAS):
    s = 0.55 + 0.11 * idx          # size gradient across units
    E = {}

    # ANC and the nutrition elements tied to it
    anc_lt = series(3 * s, 0.25)
    anc_ge = series(15 * s, 0.15)
    E[E_ANC_LT], E[E_ANC_GE] = anc_lt, anc_ge
    iron = derived(addv(anc_lt, anc_ge), {fy: (1.0, 0.05) for fy in FYS})
    E[E_IRON] = iron
    # deworming converges to exact equality with iron once the rule is on
    E[E_DEW] = derived(iron, before_rule(1/1.45, 0.06, 1/1.06, 0.03))
    for el, m in zip(GM, GM_MEANS):
        E[el] = series(m * s, 0.2)

    # deliveries and SBA attendance
    for el, m in zip(DELIV, DELIV_MEANS):
        E[el] = series(m * s, 0.2)
    inst = addv(*[E[el] for el in DELIV])
    sba_frac = 0.70 if idx == 7 else 0.95      # one unit under-records SBA
    E[E_SBA] = {k: min(v, int(round(v * sba_frac * random.gauss(1, 0.03))))
                for k, v in inst.items()}

    # immunization: negative dropout drifts in; BCG < Penta1 except unit 01
    p1 = series(19 * s, 0.12)
    E[E_P1] = p1
    if idx == 2:
        p3_mult = {fy: (0.94, 0.02) for fy in FYS}         # the one healthy unit
    else:
        p3_mult = {2078: (0.965, 0.02), 2079: (1.005, 0.02),
                   2080: (1.03, 0.02), 2081: (1.055, 0.02)}
    E[E_P3] = derived(p1, p3_mult)
    bcg_fac = 1.15 if idx == 0 else 0.92       # unit 01 = birthing-centre pattern
    E[E_BCG] = derived(p1, {fy: (bcg_fac, 0.04) for fy in FYS})
    E[E_PCV] = derived(p1, before_rule(0.97, 0.03, 0.99, 0.02))
    E[E_MR] = series(17 * s, 0.15)

    # family planning
    for el, m in zip(FP, FP_MEANS):
        E[el] = series(m * s, 0.3)

    # child health
    for el, m in zip(DIAR, DIAR_MEANS):
        E[el] = series(m * s, 0.25, season=SUMMER)
    E[E_ORS] = derived(addv(*[E[el] for el in DIAR]), before_rule(0.82, 0.05, 0.90, 0.04))
    pneu = series(6 * s, 0.25, season=WINTER)
    E[E_PNEU] = pneu
    E[E_AMOX] = derived(pneu, before_rule(0.93, 0.05, 0.96, 0.04))

    # TB (small counts by design)
    E[E_TBN] = series(0.55 * s, 0.6)
    E[E_TBR] = series(0.05 * s, 0.6)

    # a few extreme monthly outliers in the reference year
    if idx == 3: E[E_MR][(2081, 4)] *= 6
    if idx == 6: E[FP[3]][(2081, 2)] = E[FP[3]][(2081, 2)] * 5 + 8
    if idx == 1: E[GM[0]][(2081, 8)] *= 5
    if idx == 8: E[E_ANC_GE][(2081, 3)] *= 4

    data[p] = E

# district = sum of the sub-units
elements = list(data[PALIKAS[0]].keys())
data[DISTRICT] = {el: {k: sum(data[p][el][k] for p in PALIKAS) for k in ALL_MONTHS}
                  for el in elements}

# ── write volume exports ──────────────────────────────────────────────────────
FILES = {
    'mnh.xls':             [E_ANC_LT, E_ANC_GE] + DELIV + [E_SBA],
    'immunization.xls':    [E_BCG, E_P1, E_P3, E_PCV, E_MR],
    'imnci.xls':           DIAR + [E_ORS, E_PNEU, E_AMOX],
    'nutrition.xls':       [E_IRON, E_DEW] + GM,
    'family_planning.xls': FP,
    'tb.xls':              [E_TBN, E_TBR],
}

def write_volume(path, els):
    wb = xlwt.Workbook()
    ws = wb.add_sheet('data')
    ws.write(0, 0, 'SYNTHETIC DEMO DATA — generated by make_synthetic_data.py; every number is invented')
    ws.write(1, 0, 'organisationunitname')
    ws.write(1, 1, 'dataname')
    for j, (fy, mi) in enumerate(ALL_MONTHS):
        ws.write(1, 2 + j, month_label(fy, mi))
    r = 2
    for org in [DISTRICT] + PALIKAS:
        for el in els:
            ws.write(r, 0, org)
            ws.write(r, 1, el)
            for j, k in enumerate(ALL_MONTHS):
                ws.write(r, 2 + j, data[org][el][k])
            r += 1
    wb.save(path)

for fn, els in FILES.items():
    write_volume(os.path.join(OUTDIR, fn), els)

# ── write reporting-rates export ──────────────────────────────────────────────
DATASETS = ['02-1 Immunization Program', '02-2 CB-IMNCI Program',
            '03-1 Nutrition Program', '07 Maternal and Newborn Health',
            '08 Family Planning Program', '15-1 Tuberculosis Program',
            '18 Outpatient Morbidity (OPD)']

wb = xlwt.Workbook()
ws = wb.add_sheet('data')
ws.write(0, 0, 'SYNTHETIC DEMO DATA — reporting rates; every number is invented')
ws.write(1, 0, 'organisationunitname')
ws.write(1, 1, 'dataname')
for j, fy in enumerate(FYS):
    ws.write(1, 2 + j, str(fy))
r = 2
for org in [DISTRICT] + PALIKAS:
    for ds in DATASETS:
        comp, timel = {}, {}
        for fy in FYS:
            c = min(100.0, max(78.0, random.gauss(97, 2.5)))
            # one unit misses the completeness benchmark on MNH in the ref year
            if org == PALIKAS[4] and ds.startswith('07') and fy == 2081:
                c = 84.3
            t = min(c, max(60.0, c - abs(random.gauss(4, 3))))
            comp[fy], timel[fy] = round(c, 1), round(t, 1)
        ws.write(r, 0, org); ws.write(r, 1, f'{ds} - Reporting rate')
        for j, fy in enumerate(FYS): ws.write(r, 2 + j, comp[fy])
        r += 1
        ws.write(r, 0, org); ws.write(r, 1, f'{ds} - Reporting rate on time')
        for j, fy in enumerate(FYS): ws.write(r, 2 + j, timel[fy])
        r += 1
wb.save(os.path.join(OUTDIR, 'reporting_rates.xls'))

print(f'Wrote {len(FILES) + 1} synthetic exports to {OUTDIR}')
print('Now run:  python build_dqr_analysis.py')
