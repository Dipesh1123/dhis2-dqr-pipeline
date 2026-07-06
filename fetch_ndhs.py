"""
External plausibility check: fetch DHS survey estimates from the DHS Program
API and compare them, as denominator-free ratios, against facility (DHIS2)
totals for the matching period.

Comparison logic (all ratios, no population denominators needed):
  - Penta dropout:  (Penta1 - Penta3) / Penta1     survey vs facility
  - BCG : Penta1 ratio                              survey vs facility
  - SBA-assisted : facility-delivery ratio          survey vs facility

Using ratios rather than coverage levels sidesteps the two classic problems of
survey-vs-HMIS comparison: the survey's representativeness at a lower
administrative level, and the error in population denominators. Align the
facility year to the survey's recall window (for NDHS 2022, immunization refers
to children 12-23 months and deliveries to the 2 years preceding fieldwork).

Demo (prints the survey table only):

    python fetch_ndhs.py

Full comparison (supply your facility-year totals):

    python fetch_ndhs.py --region "Koshi Province" \
        --facility "PENTA1=2270,PENTA3=2189,BCG=2170,SBA=1911,INSTDEL=1997"

Requires internet access (api.dhsprogram.com). Standard library only.
"""
import argparse, csv, json, sys, urllib.request

sys.stdout.reconfigure(encoding='utf-8')

ap = argparse.ArgumentParser(description='DHS survey vs facility-data plausibility check')
ap.add_argument('--survey', default='NP2022DHS',
                help='DHS survey ID (default NP2022DHS = Nepal DHS 2022)')
ap.add_argument('--region', default='Koshi Province',
                help='subnational CharacteristicLabel to keep (default "Koshi Province")')
ap.add_argument('--out', default='ndhs_external_comparison.csv',
                help='output CSV path')
ap.add_argument('--facility', default=None,
                help='facility totals for the comparison, e.g. '
                     '"PENTA1=2270,PENTA3=2189,BCG=2170,SBA=1911,INSTDEL=1997". '
                     'Omit to fetch and print the survey estimates only.')
args = ap.parse_args()

API = ("https://api.dhsprogram.com/rest/dhs/data?surveyIds={survey}"
       "&indicatorIds={ids}&breakdown=subnational&f=json&perPage=500")
IDS = ",".join([
    "CH_VACC_C_BCG",   # BCG coverage 12-23m
    "CH_VACC_C_DP1",   # DPT-HepB-Hib 1 coverage 12-23m
    "CH_VACC_C_DP3",   # DPT-HepB-Hib 3 coverage 12-23m
    "RH_DELP_C_DHF",   # delivered in a health facility
    "RH_DELA_C_SKP",   # delivery assisted by skilled provider
    "RH_ANCN_W_N4P",   # 4+ ANC visits (context only)
])

with urllib.request.urlopen(API.format(survey=args.survey, ids=IDS), timeout=60) as r:
    data = json.load(r)["Data"]

rows = [d for d in data
        if d["CharacteristicLabel"].strip().lower() == args.region.strip().lower()]
if not rows:
    labels = sorted({d["CharacteristicLabel"].strip() for d in data})
    sys.exit(f'No rows for region "{args.region}". Labels available: {", ".join(labels)}')

# Keep the survey-preferred estimate per indicator (IsPreferred=1); fall back to
# the first row if the API marks none preferred for an indicator.
by_ind = {}
for d in rows:
    iid = d["IndicatorId"]
    if iid not in by_ind or d.get("IsPreferred") == 1:
        if by_ind.get(iid, {}).get("IsPreferred") == 1 and d.get("IsPreferred") != 1:
            continue
        by_ind[iid] = d

with open(args.out, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["indicator_id", "indicator", "region_value_pct", "by_variable",
                "denominator_weighted", "is_preferred", "survey"])
    for iid, d in sorted(by_ind.items()):
        w.writerow([iid, d["Indicator"], d["Value"], d.get("ByVariableLabel", ""),
                    d.get("DenominatorWeighted", ""), d.get("IsPreferred", ""),
                    d["SurveyId"]])

print(f"{args.survey}, {args.region} (survey-preferred estimates):")
for iid, d in sorted(by_ind.items()):
    print(f'  {iid:16} {d["Value"]:6.1f}%  [{d.get("ByVariableLabel","")}]  n={d.get("DenominatorWeighted","")}')
print(f"\nSaved {args.out}")

if not args.facility:
    print("\n(No --facility totals supplied; skipping the ratio comparison. "
          "See --help for the format.)")
    sys.exit(0)

# ── Denominator-free comparison vs facility totals ────────────────────────────
try:
    F = {k.strip().upper(): float(v)
         for k, v in (item.split('=') for item in args.facility.split(','))}
    needed = {"PENTA1", "PENTA3", "BCG", "SBA", "INSTDEL"}
    missing = needed - F.keys()
    if missing:
        raise ValueError(f"missing keys: {', '.join(sorted(missing))}")
except ValueError as e:
    sys.exit(f'Could not parse --facility ({e}). Expected format: '
             '"PENTA1=2270,PENTA3=2189,BCG=2170,SBA=1911,INSTDEL=1997"')

g = lambda k: by_ind[k]["Value"]
try:
    s_drop = (g("CH_VACC_C_DP1") - g("CH_VACC_C_DP3")) / g("CH_VACC_C_DP1") * 100
    s_bcg  = g("CH_VACC_C_BCG") / g("CH_VACC_C_DP1")
    s_sba  = g("RH_DELA_C_SKP") / g("RH_DELP_C_DHF")
except KeyError as e:
    sys.exit(f"Missing indicator in API response: {e}")

f_drop = (F["PENTA1"] - F["PENTA3"]) / F["PENTA1"] * 100
f_bcg  = F["BCG"] / F["PENTA1"]
f_sba  = F["SBA"] / F["INSTDEL"]

print("\nExternal plausibility check (denominator-free ratios)")
print("  Metric                        Survey       Facility")
print(f"  Penta1→Penta3 dropout     {s_drop:+10.1f}%   {f_drop:+10.1f}%")
print(f"  BCG : Penta1 ratio        {s_bcg:11.2f}   {f_bcg:11.2f}")
print(f"  SBA : facility delivery   {s_sba:11.2f}   {f_sba:11.2f}")
