# ── patterns.py ── PDF Reading Patterns per Project Type ──────────────────
#
# Documents HOW to extract Plan% / Actual% from each project type.
# Updated as new patterns are learned from PDF reports.
#
# LEGEND:
#   S-CURVE IMAGE  = values are in a chart image → cannot auto-extract
#   TEXT TABLE     = values are in text/table → can auto-extract with regex
#   MANUAL         = must be entered by hand
# ──────────────────────────────────────────────────────────────────────────

import re

# ── iWTE (PRJ-013 to PRJ-024) ─────────────────────────────────────────────
# Source: Weekly Progress Table (text, NOT the monthly S-curve page)
# Page pattern: contains "Weekly" or "Week" AND plan/actual rows
# Table format example (GCE Week 24):
#   Discipline      Plan%    Actual%
#   Engineering     100.00   100.00
#   Procurement      95.00    90.00
#   Construction     17.91     9.31
#   Commissioning     0.00     0.00
#   Overall          40.47    36.41
#
# IMPORTANT: Use WEEKLY table only, skip Monthly table (different page)
# Keyword to identify weekly page: "weekly" + "plan" + "actual" + "%"
# Keyword to SKIP: "monthly" or "cumulative monthly"

IWTE_DISC_ORDER = ['Engineering', 'Procurement', 'Construction', 'Commissioning']
IWTE_DISC_WEIGHTS = {'Engineering': 0.10, 'Procurement': 0.40,
                     'Construction': 0.40, 'Commissioning': 0.10}

IWTE_PAGE_INCLUDE = re.compile(r'weekly construction progress|weekly.*progress.*epc|week\s+\d', re.I)
IWTE_PAGE_EXCLUDE = re.compile(r'monthly progress status|cumulative\s+monthly', re.I)
# Table format: columns 0=discipline, 1=weight, 2=prev_plan, 3=prev_actual, 4=prev_diff,
#               5=curr_plan, 6=curr_actual, 7=curr_diff, 8=next_plan
IWTE_CURR_PLAN_COL   = 5
IWTE_CURR_ACTUAL_COL = 6

# Matches a % value like 40.47 or 100.00 or 0.00. Every pattern in this file
# and extract.py allows up to THREE decimals: NWT3's W42/2026 report wrote
# "81.422%", and a two-decimal pattern stops at "81.42", then fails on the "2"
# before "%". Plan and actual both came out null. _parse_pct rounds to 2.
PCT = r'(\d{1,3}(?:\.\d{1,3})?)'

# Row patterns in iWTE weekly table
IWTE_ROWS = {
    'Engineering':    re.compile(r'engineer\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Procurement':    re.compile(r'procure\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Construction':   re.compile(r'construct\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Commissioning':  re.compile(r'commission\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Overall':        re.compile(r'overall\s+' + PCT + r'\s+' + PCT, re.I),
}

# ── GMTP / LNG (PRJ-001) ──────────────────────────────────────────────────
# Source: Section 3 "Overall Progress" table — text-based discipline table
# Page pattern: contains discipline names + plan/actual headers
# Format example:
#   Discipline       Plan%    Actual%   Variance
#   Engineering      64.01    72.60     +8.59
#   Procurement      24.27    26.73     +2.46
#   Construction     15.04    18.41     +3.37
#   Commissioning     0.00     0.00      0.00
#   Overall          20.89    23.94     +3.05

GMTP_PAGE_INCLUDE = re.compile(r'overall.*progress|progress.*summary|discipline', re.I)
GMTP_ROWS = {
    'Engineering':   re.compile(r'eng\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Procurement':   re.compile(r'proc\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Construction':  re.compile(r'construct\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Commissioning': re.compile(r'commission\w*\s+' + PCT + r'\s+' + PCT, re.I),
    'Overall':       re.compile(r'overall\s+' + PCT + r'\s+' + PCT, re.I),
}

# ── Solar GSO2026 (PRJ-002, PRJ-003, PRJ-004) ─────────────────────────────
# Source: Overall S-Curve → IMAGE (cannot auto-extract plan/actual %)
# MANUAL: read from S-curve image, enter manually
# Discipline breakdown: GUE has 4 disciplines (Eng/Pro/Con/Com)
#   BUT Eng and Pro are usually 100% → only Con and Com matter
# Siemens: Civil + EE + T&C (EE often 100%)
# T/L: PEA-FEC or PEA-TEC → overall only, no sub-disciplines
# → Overall: S-CURVE IMAGE

# ── Solar SOSB2026 LNE/SSE (PRJ-005, PRJ-006) ────────────────────────────
# Source: GUE S-Curve (overall) → IMAGE
# GUE: Eng 100%, Pro 100% → only read Con and Com S-curves
# Siemens: Civil S-curve + T&C S-curve → IMAGE
# 115kV T/L: completed 100%
# → Overall: S-CURVE IMAGE

# ── Solar SDCE (PRJ-007) ──────────────────────────────────────────────────
# Source: GPD Overall S-Curve → IMAGE
# GPD: Eng/Pro/Con&Com combined
# Siemens Sub: Civil + EE + T&C → IMAGE
# T/L: PEA-TEC → overall only → IMAGE
# → Overall: S-CURVE IMAGE

# ── Wind AL1 (PRJ-009) ────────────────────────────────────────────────────
# CBOP (PCZ): S-Curve "Overall Progress S-Curve (PCZ)" → IMAGE
# TSA (Goldwind GW): Recovery Plan S-Curve → IMAGE
# Substation: 0% (not started yet as of W24)
# 115kV T/L (SCT): S-Curve → IMAGE
# → Overall: S-CURVE IMAGE (4 scopes)

# ── Wind AL2 (PRJ-010) ────────────────────────────────────────────────────
# CBOP (PCZ): S-Curve → IMAGE
# TSA (Goldwind GW): same report as AL1 TSA → IMAGE
# Substation (Siemens): S-Curve → IMAGE
# 115kV T/L (ENCOM): S-Curve → IMAGE
# → Overall: S-CURVE IMAGE (4 scopes)

# ── Wind ECE (PRJ-011) ────────────────────────────────────────────────────
# CBOP: Rev.B Acc. Schedule Revised S-Curve → IMAGE
# TSA (Goldwind GW): Recovery Plan S-Curve → IMAGE
# Substation: S-Curve → IMAGE
# 115kV T/L (RSS): bi-weekly report, S-Curve → IMAGE
# → Overall: S-CURVE IMAGE (4 scopes)

# ── TTT (PRJ-027) ───────────────────────────────────────
# The table sits on top of the chart, so pdfplumber interleaves its rows with
# the y-axis tick labels and the project name printed down the left margin:
#     "Engineering 5.53 18.56 20.54 +1.98"
#     "TTT Procurement 40.48 0.00 0.00 -"
#     "20.00% Commissoining 4.49 0.00 0.00 -"     <- report's own spelling
#     "OverallProgress 100 1.11 1.22 +0.11"
# Columns are W.F. / Plan / Actual / Variance; variance is "-" while a
# discipline has not started. Allow any leading junk before the row label.
TTT_SCURVE_PAGE = re.compile(r's-?curve\s*\(\s*overall\s*\)', re.I)
TTT_AREA_ROW = re.compile(
    r'(?:^|\s)(Engineering|Procurement|Construction|Commiss\w+)\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)'
    # Var is unsigned when it is zero ("Procurement 40.48 1.65 1.65 0.00").
    # An unsigned Var must be space-separated, or "41.15" could split into
    # actual "41.1" plus Var "5".
    r'(?:\s*[+\-−]\s*\d{1,3}(?:\.\d{1,3})?|\s*[-–—]|\s+\d{1,3}(?:\.\d{1,3})?)\s*$',
    re.I | re.M)
TTT_OVERALL_ROW = re.compile(
    r'overall\s*progress\s+(?:\d{1,3}(?:\.\d{1,3})?)\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s+(\d{1,3}(?:\.\d{1,3})?)', re.I)
# Fallback: the label above the curve, same split-line shape as Pak Beng's.
TTT_PLAN_ACTUAL = re.compile(
    r'plan/actual\s*[:：].{0,60}?'
    r'(\d{1,3}(?:\.\d{1,3})?)%\s*/\s*(\d{1,3}(?:\.\d{1,3})?)%',
    re.I | re.S)
# The report writes "Commissoining"; the dashboard wants the real word.
TTT_DISC_CANON = {'commissoining': 'Commissioning', 'commissioning': 'Commissioning',
                  'engineering': 'Engineering', 'procurement': 'Procurement',
                  'construction': 'Construction'}

# ── Hydro Pak Lay (PRJ-025) ───────────────────────────────────────────────
# Source: PLHPP Overall S-Curve → IMAGE
# Overall only, no discipline breakdown
# → Overall: S-CURVE IMAGE

# ── Hydro Pak Beng (PRJ-026) ──────────────────────────────────────────────
# Source: POWERCHINA Overall S-Curve → IMAGE
# Overall only, no discipline breakdown
# → Overall: S-CURVE IMAGE

# ── TTT (PRJ-027) ─────────────────────────────────────────────────────────
# Source: '3.2 S-Curve (Overall)' page, the 'W.F. Accumulation' table
# next to the curve. Reported from WR-011 on; earlier reports carried no
# progress at all, which is why this project was hand-filled until now.
# → Overall + EPCC disciplines, each with its weight factor.

# ── Solar (GSO2026: PRJ-002,003,004 / SOSB2026: PRJ-005,006,007) ─────────
# Source: "This week activities" pages per contractor section
# Page identification:
#   GUE scope:       page title contains "Construction Status : GUE"
#   Siemens scope:   page title contains "Siemens" (substation)
#   115kV T/L scope: page title contains "115kV" or "Transmission Line"
#   Comm/Fiber:      page title contains "Fiber" or "ITL" or "Communication"
#
# Pattern in text (on "This week activities" page, NOT "Previous week"):
#   "Overall progress stands at A.AA% against the planned progress of B.BB%"
#   "Engineering progress stands at A.AA% against the planned progress of B.BB%"
#   "Procurement progress stands at A.AA% against the planned progress of B.BB%"
#   "Construction progress stands at A.AA% against the planned progress of B.BB%"
#
# Scope mapping (same across all Solar projects):
#   GUE       → disciplines: Engineering, Procurement, Construction
#   Siemens   → single overall (Construction only usually)
#   115kV T/L → single overall
#   Comm/Fiber→ single overall (optional, may not always have report)

SOLAR_THIS_WEEK = re.compile(r'this week activities', re.I)
SOLAR_PREV_WEEK = re.compile(r'previous week activities', re.I)
# NWT3-style: "Overall progress stands at A.AA% against the planned progress of B.BB%"
# group(1)=discipline, group(2)=actual, group(3)=plan
# NOTE: use \s* (not \s+) around "at"/"of" — some pages (e.g. NWT3 Siemens
# scope) lose the space before the number during PDF text extraction
# ("stands at42.99%"), which would otherwise silently fail to match.
SOLAR_PROGRESS  = re.compile(
    r'(overall|engineering|procurement|construction)\s+(?:project\s+)?progress\s+stands\s+at\s*'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%\s+against\s+the\s+planned\s+progress\s+of\s*'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%',
    re.I)

# PTN/STN-style: "Overall project progress 58.26% compared to plan at 82.19%"
# group(1)=discipline, group(2)=actual, group(3)=plan
SOLAR_PROGRESS_ALT = re.compile(
    r'(overall|engineering|procurement|construction|civil|electrical)\s+'
    r'(?:project\s+|pre-civil\s+|construction\s+|work\s+)?progress\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%\s+compared\s+to\s+plan\s+at\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%',
    re.I)

# SSE/LNE/SDCE-style (executive summary Site Progress cell).
# Handles all 3 sub-variants:
#   "/Plan at"  (SSE):  "Construction progress 97.49% /Plan at 99.91%"
#   "vs plan"   (LNE):  "Overall progress is 93.97% vs plan 96.66%"
#   "against plan" (SDCE): "Overall progress 81.39% against plan 83.02%"
# group(1)=discipline, group(2)=actual, group(3)=plan
# NOTE: engineering/procurement added — SDCE's GUE cell breaks progress down
# into Overall/Construction/Engineering/Procurement lines; without these two
# labels the Engineering/Procurement figures were silently dropped.
SOLAR_PROGRESS_SUMMARY = re.compile(
    r'(overall|construction|commissioning|civil|electrical|engineering|procurement)\s*'
    r'progress\s*(?:is\s+)?'           # "progress" then optional "is"
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%\s*'
    r'(?:/\s*Plan\s*at|vs\s+plan|against\s+plan)\s*'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%',
    re.I)

# Scope detection from page text (title line)
SOLAR_SCOPE_GUE   = re.compile(r'construction status\s*[:\-]\s*gue|status.*\bgue\b', re.I)
SOLAR_SCOPE_SIE   = re.compile(r'siemens|substation.*siemens|siemens.*substation', re.I)
SOLAR_SCOPE_TL    = re.compile(r'115\s*kv|transmission line|t/l', re.I)
SOLAR_SCOPE_COMM  = re.compile(r'fiber|communication|itl|กบศ', re.I)

# ── Wind (PRJ-009 AL1, PRJ-010 AL2, PRJ-011 ECE) ──────────────────────────
# Source: "Overall Progress S-Curve (SCOPE)" pages — text table
# Page title format: "Overall Progress S-Curve (PCZ)" or "(GW)" or "(SCT)" etc.
# Table format (same for all scopes):
#   Description  Plan     Actual   Ahead/Delay
#   Engineering  100%     84.12%   15.88%
#   Procurement  57.20%   47.00%   10.20%
#   Construction 20.07%   13.95%   6.13%
#   Overall      23.05%   16.62%   6.43%
#
# Scope mapping:
#   AL1: CBOP=PCZ, TSA=GW, Substation=SIEMENS, T/L=SCT
#   AL2: CBOP=PCZ, TSA=GW, Substation=SIEMENS, T/L=ENCOM
#   ECE: CBOP=PCZ, TSA=GW, Substation=SIEMENS, T/L=RSS
#
# IMPORTANT: Use "Overall Progress S-Curve" page, NOT "Construction Progress S-Curve"
# The "Construction Progress" page has only the Construction row → skip it

WIND_SCURVE_PAGE = re.compile(r'overall progress s-?curve\s*\(([^)]+)\)', re.I)
WIND_DISC_ROW    = re.compile(
    r'^(engineering|procurement|construction|commissioning|overall)\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%\s+'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%',
    re.I | re.M)

# Scope name normalization for Wind
WIND_SCOPE_MAP = {
    'pcz':    'CBOP',
    'gw':     'TSA',
    'goldwind': 'TSA',
    'siemens': 'Substation',
    'sct':    '115kV T/L',
    'encom':  '115kV T/L',
    'rss':    '115kV T/L',
}

# ── Wind Executive Summary (PRJ-008 to PRJ-012) ───────────────────────────
# Source: single-page Executive Summary table, one column per scope. The
# "S-Curve" page-scan above misses scopes entirely for some projects (e.g.
# AL2/Wayu returned nothing at all) — the Executive Summary's "Site
# Progress" row is the authoritative source going forward. Phrasing varies
# significantly by project, so _parse_wind_exec_cell tries each pattern below
# in turn:
#   Alpha 2 (clean):    "Overall Project Progress\n- Plan = X%\n- Actual = Y%"
#                       "Construction Progress\n- Plan = X%\n- Actual = Y%"
#   AL1 (delta-only):   "Construction Progress =X% Delayed Y%"
#                       "Overall Progress =X% Ahead Y%"   (plan = actual ± delta)
#   ECE (actual-first): "Overall Progress actual = X%,\n- Overall Progress Plan = Y%"
#   Wayu (inline, partial — only CBOP/Substation cells use this cleanly):
#                       "Progress X%(Plan Y%, ...)"

WIND_EXEC_PLAN_THEN_ACTUAL = re.compile(
    r'(overall\s+project|construction)\s+progress\s*[\r\n]+\s*-\s*plan\s*=\s*'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%\s*[\r\n]+\s*-\s*actual\s*=\s*'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%', re.I)  # groups: label, plan, actual

WIND_EXEC_ACTUAL_THEN_PLAN = re.compile(
    r'overall\s+progress\s+actual\s*=\s*(\d{1,3}(?:\.\d{1,3})?)\s*%,?\s*'
    r'[\r\n]+\s*-?\s*overall\s+progress\s+plan\s*=\s*(\d{1,3}(?:\.\d{1,3})?)\s*%',
    re.I)  # groups: actual, plan

WIND_EXEC_DELTA = re.compile(
    r'(construction|overall)\s+progress\s*=\s*(\d{1,3}(?:\.\d{1,3})?)\s*%\s*'
    r'(delayed|ahead)\s*(\d{1,3}(?:\.\d{1,3})?)\s*%', re.I)  # label, actual, direction, delta

WIND_EXEC_INLINE = re.compile(
    r'progress\s*(\d{1,3}(?:\.\d{1,3})?)\s*%\s*\(\s*plan\s*(\d{1,3}(?:\.\d{1,3})?)\s*%',
    re.I)  # groups: actual, plan

# AC8: "Overall progress\nActual 33.51 %\nPlan 66.02%\n(Delay 32.51%)" — Actual
# line is sometimes omitted when the value sits right after "progress"
# ("Construction progress 74.99%\nPlan 11.00%\n(Ahead 63.99%)").
WIND_EXEC_ACTUAL_NEWLINE_PLAN = re.compile(
    r'(overall|construction)\s+progress\s*\n?\s*(?:actual\s*)?'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%\s*\n\s*plan\s*'
    r'(\d{1,3}(?:\.\d{1,3})?)\s*%', re.I)  # groups: label, actual, plan

# Wayu CBOP: "Progress54.65%(Plan 54.83.69%, -0.18%)" — the explicit Plan
# figure is sometimes corrupted in the source report itself (a stray extra
# ".69" here — looks like a leftover edit artifact upstream), which breaks
# every percentage regex since none of them expect two decimal points in one
# number. Skip over whatever sits between the parens and the comma entirely
# and derive Plan from Actual and the trailing signed delta instead
# (delta = actual - plan, confirmed against Substation's clean equivalent
# cell where both the explicit Plan and the derived one already agree).
WIND_EXEC_PROGRESS_DELTA = re.compile(
    r'progress\s*(\d{1,3}(?:\.\d{1,3})?)\s*%\s*\([^,]*,\s*'
    r'(-?\d{1,3}(?:\.\d{1,3})?)\s*%\)', re.I)  # groups: actual, delta (actual - plan)

# Scope-column header keywords for the Wind Executive Summary table. 'pcz'
# and 'siemens' are used (not the ambiguous 'bop'/'substation') since they
# appear consistently across every project's header naming and don't collide
# with the 5th, project-specific "Terminal Substation" column some reports add.
# AC8 names its main package column "BOP(STECON)" instead of "PCZ" — 'bop' is
# checked after 'pcz' so it never overrides that match for other projects.
WIND_EXEC_SCOPE_COL_NAMES = {
    'pcz': 'CBOP',
    'bop': 'CBOP',
    'tsa': 'TSA',
    'siemens': 'Substation',
    'terminal substation': 'Terminal Substation',
    'pre-ntp': 'Pre-NTP',
    'encom': '115kV T/L', 'sct': '115kV T/L', 'rss': '115kV T/L',
    'transmission line': '115kV T/L',
}

# ── Hydro Pak Beng (PRJ-026) ───────────────────────────────────────────────
# Source: Monthly progress report, page with S-Curve summary
# Pattern 1 (text line): "Plan/Actual：5.65%/5.24%（0.41%）"
# Pattern 2 (table row): "Cum. Progress -Planned ... 5.65%"
#                         "Cum. Progress -Actual  ... 5.24%"
# → Use the LAST value in each row (current month's cumulative)

# Report 067 broke pattern 1: pdfplumber now emits the label on its own line
# and the values on the next one, interleaved with the chart's y-axis ticks
# ("Plan/Actual：" / newline / "40.00% 6.63%/6.46%（-0.17%）"). Let the label
# and the pair sit on different lines, skipping any axis ticks in between. The
# "X%/Y%" slash pair is distinctive enough that the lazy gap can't latch onto a
# lone tick label, which never has a slash after it.
PAKBENG_PLAN_ACTUAL = re.compile(
    r'plan/actual\s*[：:].{0,60}?'
    r'(\d{1,3}(?:\.\d{1,3})?)%\s*/\s*(\d{1,3}(?:\.\d{1,3})?)%',
    re.I | re.S)
PAKBENG_CUM_PLANNED = re.compile(
    r'cum\.?\s*progress\s*[-–]\s*planned[^\n]*?(\d{1,3}\.\d{2})%\s*$', re.I | re.M)
PAKBENG_CUM_ACTUAL  = re.compile(
    r'cum\.?\s*progress\s*[-–]\s*actual[^\n]*?(\d{1,3}\.\d{2})%\s*$', re.I | re.M)

# ── Hydro Pak Lay (PRJ-025) ────────────────────────────────────────────────
# Source: EPC Weekly Report
# Note: Report focuses on issue tracking / design submissions, NOT a clear
# overall progress % page in text form. S-curve may be image-based.
# If a "Physical Progress" or "Overall Progress" text line appears, capture it.
# Pattern: "Physical Progress: Plan X.XX% / Actual Y.YY%"
#          or "overall progress ... X.XX% ... Y.YY%"

PAKLAY_PROGRESS = re.compile(
    r'physical\s+progress.*?(\d{1,3}(?:\.\d{1,3})?)%.*?(\d{1,3}(?:\.\d{1,3})?)%',
    re.I)

# ── Solar projects whose Executive Summary "Site Progress" row is the
# authoritative source (per-scope "This week activities" pages are either
# missing a scope entirely — e.g. NWT3's Comm/Fiber page — or absent from
# the report layout altogether, e.g. SDCE). For these, extract_progress_solar
# merges: Exec Summary's plan/actual wins per scope (fills gaps like the
# missing Comm/Fiber scope), but a scope's discipline sub-breakdown from the
# "This week activities" scan (e.g. GUE's Engineering/Procurement) is kept
# since the Exec Summary table only ever shows Overall + Construction.
SOLAR_EXEC_SUMMARY_PROJECTS = {'PRJ-002', 'PRJ-003', 'PRJ-004', 'PRJ-007'}

# ── Summary: which projects CAN be auto-extracted ──────────────────────────
AUTO_EXTRACT_PROJECTS = {
    # project_id: extraction_type
    'PRJ-001': 'gmtp',    # GMTP/LNG — text discipline table
    'PRJ-002': 'solar',   # GOE2-NWT3
    'PRJ-003': 'solar',   # GSPG-PTN
    'PRJ-004': 'solar',   # GSPG-STN
    'PRJ-005': 'solar',   # LNE
    'PRJ-006': 'solar',   # SSE
    'PRJ-007': 'solar',   # SDCE
    'PRJ-008': 'wind',    # GULF AC8
    'PRJ-009': 'wind',    # AL1
    'PRJ-010': 'wind',    # AL2
    'PRJ-011': 'wind',    # ECE
    'PRJ-012': 'wind',    # GULF_Wayu
    'PRJ-013': 'iwte',    # GCE
    'PRJ-014': 'iwte',    # GSE
    'PRJ-015': 'iwte',    # KKE
    'PRJ-016': 'iwte',    # MKP
    'PRJ-017': 'iwte',    # MPE
    'PRJ-018': 'iwte',    # PFP
    'PRJ-019': 'iwte',    # PKP
    'PRJ-020': 'iwte',    # PSD
    'PRJ-021': 'iwte',    # PWW1
    'PRJ-022': 'iwte',    # PWW2
    'PRJ-023': 'iwte',    # TPP
    'PRJ-024': 'iwte',    # TSE
    'PRJ-025': 'hydro_paklay',   # Pak Lay
    'PRJ-026': 'hydro_pakbeng',  # Pak Beng
    'PRJ-027': 'ttt',            # TTT (Chang)
}
