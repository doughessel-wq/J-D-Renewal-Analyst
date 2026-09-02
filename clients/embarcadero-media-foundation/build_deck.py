#!/usr/bin/env python3
"""Build the Embarcadero Media Foundation 12/1/2026 renewal deck from the
J&D master template using the small-group-renewal-presentation skill.

Slide plan (final, 1-based):
 1 Title                       11 DENTAL, LIFE & DISABILITY (divider)
 2 Agenda                      12 Dental renewal (Delta ASO)
 3 Plans up for renewal        13 Life, AD&D & LTD renewal (Lincoln)
 4 Annual cost summary         14 CONTRIBUTIONS (divider)
 5 Enrollment                  15 Current contribution strategy
 6 MEDICAL (divider)           16 Composite rate card
 7 Medical renewal (BSC)       17 Contribution scenario impact — BSC renewal
 8 Plan design — BSC Gold      18 Employee contributions — renewal composites
 9 Plan design — Silver + KP   19 Renewal timeline & next steps
10 Renewal options — BSC
Benchmark section omitted: no UBA / Mployer report in the client folder.
"""
import os, sys
SK = ('/root/.claude/skills/synced/25d12912-17f4-4d54-90e0-4a7089317ffd_'
      'b6effab4-e5c5-4e89-aee3-750aa1743681/small-group-renewal-presentation')
sys.path.insert(0, os.path.join(SK, 'scripts'))
from pptx.util import Inches, Pt
from jd_pptx import (open_deck, save, copy_slide, delete_slides, find_shape,
                     set_text as _set_text, tables, set_cell, add_table_row,
                     delete_table_row, delete_table_col, fit_table_height,
                     charts, set_chart, GREEN)

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'out', 'embarcadero_media_foundation_renewal_2026-12-01.pptx')

def set_text(shape, text, pt=None):
    """jd_pptx.set_text, then normalize: template frames often alternate text
    paragraphs with empty spacer paragraphs whose runs carry no size, so a
    multi-line replacement would leave every other line at the default size.
    Copy the first sized run's size (or `pt`) onto every unsized run and add
    a little paragraph spacing when that happened."""
    _set_text(shape, text)
    tf = shape.text_frame if hasattr(shape, 'text_frame') else shape
    runs = [r for para in tf.paragraphs for r in para.runs]
    ref = Pt(pt) if pt else next((r.font.size for r in runs if r.font.size), None)
    ref_name = next((r.font.name for r in runs if r.font.name), 'Arial')
    fixed = False
    for r in runs:
        if pt or r.font.size is None:
            r.font.size = ref; fixed = True
        if r.font.name is None:
            r.font.name = ref_name
    if fixed and len(tf.paragraphs) > 1:
        for para in tf.paragraphs:
            para.space_after = Pt(6)

def shp(slide, name):
    return next(s for s in slide.shapes if s.name == name)

def remove_shape(sh):
    el = sh._element; el.getparent().remove(el)

def money(x, cents=False):
    return f'${x:,.2f}' if cents else f'${x:,.0f}'

# ---------------------------------------------------------------- facts ----
BSC_CUR, BSC_REN = 29247.26, 33720.58
PPO_CUR, PPO_REN, PPO_N = 23282.58, 26968.02, 11
HMO_CUR, HMO_REN, HMO_N = 5371.06, 6066.26, 6
SIL_CUR, SIL_REN = 593.62, 686.30
OPT_A, OPT_B = 29662.62, 34236.69            # BSC packet: lower premium / richer
KP_CUR = 9294.00 + 10654.00
LIN_CUR, LIN_REN = 728.83, 764.72
# 12/1/2025 payroll (Consolidated Billing, per pay period x 24) — BSC enrollees
BSC_EE_PP = [126.84,109.08,631.20,251.20,171.86,309.36,687.92,148.40,301.07,617.18,
             167.26,493.77,152.70,167.93,117.04,304.41,262.75]
BSC_ER_PP = [295.96,254.55,1472.81,586.14,171.88,721.85,1605.14,148.41,702.49,1440.08,
             167.26,493.78,152.72,167.93,273.10,710.30,613.09]
ALL_EE_M, ALL_ER_M = 15924.14, 32856.78       # medical, all carriers, monthly
DEN_EE_M, DEN_ER_M = 1018.00, 2097.40
bsc_er_share = sum(BSC_ER_PP) / (sum(BSC_ER_PP) + sum(BSC_EE_PP))
all_er_share = ALL_ER_M / (ALL_EE_M + ALL_ER_M)
den_er_share = DEN_ER_M / (DEN_EE_M + DEN_ER_M)
tot_er_share = (ALL_ER_M + DEN_ER_M) / (ALL_EE_M + ALL_ER_M + DEN_EE_M + DEN_ER_M)

def composite(prem, n, ee_factor):
    ee = prem / n * ee_factor
    return {'EE': ee, 'ES': ee * 2.20, 'EC': ee * 2.00, 'EF': ee * 3.00}
PPO_C = composite(PPO_REN, PPO_N, 0.6044); PPO_C0 = composite(PPO_CUR, PPO_N, 0.6044)
HMO_C = composite(HMO_REN, HMO_N, 1.0000)

# ------------------------------------------------------------- structure ----
prs = open_deck(os.path.join(SK, 'assets', 'jd-renewal-template.potx'))
anc = open_deck(os.path.join(SK, 'assets', 'ancillary-archetypes.pptx'))
copy_slide(prs, 7, prs, insert_at=8)         # second plan-design slide
copy_slide(anc, 0, prs, insert_at=10)        # divider
copy_slide(anc, 1, prs, insert_at=11)        # dental
copy_slide(anc, 3, prs, insert_at=12)        # life
S = list(prs.slides)
(s_title, s_agenda, s_plans, s_cost, s_enroll, s_meddiv, s_medren, s_design1,
 s_design2, s_options, s_ancdiv, s_dental, s_life, s_ppoopt, s_condiv, s_strat,
 s_comp, s_scen, s_eecon, s_eeopt, s_scenopt, s_bdiv, s_b1, s_b2, s_b3, s_b4,
 s_timeline) = S
TO_DELETE = [13, 19, 20, 21, 22, 23, 24, 25]

# ------------------------------------------------------------------ 1 title
set_text(shp(s_title, 'Text 0'), 'EMBARCADERO MEDIA FOUNDATION')
set_text(shp(s_title, 'Text 1'), 'Benefits Renewal\nDecember 1, 2026')

# ----------------------------------------------------------------- 2 agenda
A = s_agenda
set_text(shp(A, 'Text 5'), 'Blue Shield, Kaiser, Delta Dental and Lincoln Financial — effective 12/1/2026 (Delta 1/1/2027)')
set_text(shp(A, 'Text 13'), 'Blue Shield rate action, plan design changes and renewal options; Kaiser (PIBT) renewal pending')
set_text(shp(A, 'Text 16'), 'Dental, Life & Disability Renewals')
set_text(shp(A, 'Text 17'), 'Delta Dental ASO administrative fee • Lincoln Life/AD&D and Long-Term Disability')
set_text(shp(A, 'Text 20'), 'Contributions')
set_text(shp(A, 'Text 24'), 'Renewal Timeline & Next Steps')
set_text(shp(A, 'Text 25'), 'Decisions needed and the path to a 12/1/2026 open enrollment')
for n in ('Shape 26', 'Text 27', 'Text 28'):
    remove_shape(shp(A, n))
# item 5 has no description in the template; reuse item 2's pattern (none)

# ------------------------------------------------------ 3 plans up for renewal
P = s_plans
t = tables(P)[0]
rows = [
 ('Blue Shield of California', 'Medical — PPO', 'Gold Full PPO 1000/30 OffEx', '12/1/2026', '12/1/2027'),
 ('Blue Shield of California', 'Medical — HMO', 'Gold Access+ HMO 0/35 OffEx', '12/1/2026', '12/1/2027'),
 ('Blue Shield of California', 'Medical — HMO', 'Silver Access+ HMO 2300/70 OffEx (renamed 2100/70)', '12/1/2026', '12/1/2027'),
 ('Kaiser Permanente (PIBT)', 'Medical — HMO', 'Deductible HMO 500/20 and 1000/20', '12/1/2026', '12/1/2027'),
 ('Delta Dental of CA', 'Dental — PPO (ASO)', 'Delta Dental PPO — JDH Pool #00673-01122', '1/1/2027', '1/1/2029'),
 ('Lincoln Financial', 'Basic Life / AD&D', '$20,000 flat life + matching AD&D (Class 1)', '12/1/2026', '12/1/2028'),
 ('Lincoln Financial', 'Long-Term Disability', '66.67% of earnings to $8,000/mo (Classes 1 & 2)', '12/1/2026', '12/1/2028'),
]
while len(t.rows) < 1 + len(rows):
    add_table_row(t, -1)
for r, vals in enumerate(rows, start=1):
    for c, v in enumerate(vals):
        set_cell(t, r, c, v)
fit_table_height(t, 2.6)
narr = shp(P, 'Text 3'); narr.top = Inches(4.45); narr.height = Inches(3.0)
set_text(narr,
 'Four carriers renew for the 12/1/2026 plan year. Twenty-seven employees are enrolled in medical — 18 on Blue Shield and 9 on Kaiser — covering 41 members; 31 are enrolled in the Delta Dental PPO and 41 are covered for Lincoln Life/AD&D and LTD.\n'
 'Blue Shield is the pressure point at +15.3% ($4,473 a month) with modest plan changes. Lincoln renews at +4.9% after eight years without an increase, and Delta Dental’s administrative fee moves from 27.80% to 29.61% of claims for a new two-year term from 1/1/2027.\n'
 'Kaiser (PIBT) rates for 12/1/2026 have not yet been released and medical and dental marketing is in progress — those figures show as TBD and will be added when received.', pt=12.5)
set_text(shp(P, 'Text 4'),
 'Sources: Blue Shield of California renewal, group W0114813, anniversary 12/1/2026 (rates on the 6/23/2026 census); Lincoln Financial Renewal Package 278270, 12/1/2026; Delta Dental of California renewal letter, JDH Pool #00673, dated 8/13/2026; Kaiser (PIBT) 12/1/2025 rate card.')

# ------------------------------------------------------- 4 annual cost summary
C = s_cost
t = tables(C)[0]
lin_cur_a, lin_ren_a = LIN_CUR * 12, LIN_REN * 12
tot_cur = BSC_CUR * 12 + lin_cur_a; tot_ren = BSC_REN * 12 + lin_ren_a
rows = [
 ('Blue Shield of California — medical (3 plans, 18 subscribers)', money(BSC_CUR*12), money(BSC_REN*12), f'+{money((BSC_REN-BSC_CUR)*12)} / +{(BSC_REN/BSC_CUR-1)*100:.1f}%'),
 ('Kaiser Permanente (PIBT) — medical (2 plans, 9 subscribers)', money(KP_CUR*12), 'TBD', 'TBD'),
 ('Delta Dental PPO — ASO administrative fee (% of paid claims)', '27.80% of claims', '29.61% of claims', '+1.81 pts / +6.5%'),
 ('Lincoln Financial — Basic Life/AD&D & LTD (41 lives)', money(lin_cur_a), money(lin_ren_a), f'+{money(lin_ren_a-lin_cur_a)} / +{(LIN_REN/LIN_CUR-1)*100:.1f}%'),
 ('TOTAL — LINES WITH RENEWAL RATES (Blue Shield + Lincoln)', money(tot_cur), money(tot_ren), f'+{money(tot_ren-tot_cur)} / +{(tot_ren/tot_cur-1)*100:.1f}%'),
]
set_cell(t, 0, 0, 'Line of Coverage')
while len(t.rows) < 1 + len(rows):
    add_table_row(t, -2)          # clone a body row, keep TOTAL row last
for r, vals in enumerate(rows, start=1):
    for c, v in enumerate(vals):
        set_cell(t, r, c, v, bold=(r == len(rows)) or None)
fit_table_height(t, 3.05)
set_text(shp(C, 'Text 3'), '+15.3%'); set_text(shp(C, 'Text 4'), 'Blue Shield renewal'); set_text(shp(C, 'Text 5'), 'as quoted, 18 subscribers')
set_text(shp(C, 'Text 7'), f'+{money((BSC_REN-BSC_CUR)*12)}'); set_text(shp(C, 'Text 8'), 'added annual cost'); set_text(shp(C, 'Text 9'), 'Blue Shield, if renewed as-is')
set_text(shp(C, 'Text 11'), '+4.9%'); set_text(shp(C, 'Text 12'), 'Lincoln Life & LTD'); set_text(shp(C, 'Text 13'), 'first increase since 2018')

# ------------------------------------------------------------- 5 enrollment
E = s_enroll
set_chart(charts(E)[0], ['Employee Only — 19', 'Employee + Spouse — 2', 'Employee + Child(ren) — 1', 'Family — 5'],
          [('Subscribers', [19, 2, 1, 5])])
t = tables(E)[0]
rows = [('BSC Gold PPO 1000/30', '11', '19'),
        ('BSC Gold HMO 0/35', '6', '6'),
        ('BSC Silver HMO 2300/70', '1', '1'),
        ('Kaiser HMO 500/20', '3', '7'),
        ('Kaiser HMO 1000/20', '6', '8'),
        ('TOTAL ENROLLED', '27', '41')]
while len(t.rows) < 1 + len(rows):
    add_table_row(t, -2)
for r, vals in enumerate(rows, start=1):
    for c, v in enumerate(vals):
        set_cell(t, r, c, v, bold=(r == len(rows)) or None)
for col, w in zip(t.columns, (2.0, 1.3, 1.0)):
    col.width = Inches(w)
fit_table_height(t, 2.4)
narr = shp(E, 'Text 3'); narr.top = Inches(4.85); narr.height = Inches(2.7)
set_text(narr,
 'Twenty-seven subscribers cover 41 members — 1.5 lives per employee; eight cover at least one dependent.\n'
 'Two-thirds of subscribers (18) are on Blue Shield; the Gold Full PPO alone carries 11 subscribers and 19 members — 80% of Blue Shield premium.\n'
 'The tier mix drives the composite rates in the Contributions section: 19 employee-only, 2 employee + spouse, 1 employee + child(ren), 5 family.\n'
 'Enrollment is assumed to hold at 18 Blue Shield / 9 Kaiser; one PPO hire effective 9/1/2026 is not yet in the carrier’s renewal census.', pt=11)
set_text(shp(E, 'Text 4'),
 'Source: Blue Shield of California renewal W0114813, census as of 6/23/2026 (18 subscribers / 26 members); Kaiser enrollment per the Johnson & Dugan medical census workbook (Aug-2026) and the 12/1/2026 marketing census. Dental: 31 enrolled per the 12/1/2026 dental census.')

# ------------------------------------------------------------ 6 MEDICAL divider
set_text(shp(s_meddiv, 'Text 1'), 'BLUE SHIELD RENEWAL • PLAN DESIGN • OPTIONS')

# ----------------------------------------------------------- 7 medical renewal
M = s_medren
set_text(shp(M, 'Text 2'),
 'Three Blue Shield of California plans renew 12/1/2026. Eighteen employees are enrolled, covering 26 members; nine more employees are on Kaiser (PIBT), whose 12/1/2026 renewal is pending.\n'
 f'+15.3% Blue Shield renewal — monthly premium moves from {money(BSC_CUR, True)} to {money(BSC_REN, True)}, an increase of {money(BSC_REN-BSC_CUR, True)} a month or {money((BSC_REN-BSC_CUR)*12)} a year.\n'
 f'Gold Full PPO 1000/30 is the largest block and renews at +15.8% ({money(PPO_CUR, True)} → {money(PPO_REN, True)}). Gold Access+ HMO 0/35 renews at +12.9% ({money(HMO_CUR, True)} → {money(HMO_REN, True)}).\n'
 f'The Silver Access+ HMO 2300/70 is renamed 2100/70 and renews at +15.6% ({money(SIL_CUR, True)} → {money(SIL_REN, True)}) with a lower deductible and a higher out-of-pocket maximum.')
t = tables(M)[0]
set_cell(t, 1, 0, money(BSC_CUR)); set_cell(t, 1, 1, money(BSC_REN)); set_cell(t, 1, 2, f'+{money(BSC_REN-BSC_CUR)}')
set_text(shp(M, 'Text 5'), '+15.3%'); set_text(shp(M, 'Text 6'), 'Blue Shield renewal as quoted')
set_text(shp(M, 'Text 10'),
 'Blue Shield’s 2026 small-group rate action for Rating Region 7, applied to every age band — the same plans cost 12.9% to 15.8% more at unchanged enrollment.\n'
 'Age-banded rating — every covered member is priced on their own age, so premium rises as members cross into higher bands even with no enrollment change. Seven of 18 Blue Shield subscribers are 57 or older.\n'
 'A dependent-heavy PPO census: 8 of the 26 Blue Shield members are dependents, concentrated in three family units on the Gold PPO, which carries 80% of Blue Shield premium.')
set_text(shp(M, 'Text 11'),
 'Source: Blue Shield of California renewal, group W0114813, anniversary 12/1/2026 — "Current plans and rates and new plan offers/rates"; rates based on enrollment as of 6/23/2026 and subject to final census. Kaiser (PIBT) 12/1/2026 renewal not yet received.')

# ----------------------------------------------------- 8 plan design — Gold
def fill_design(slide, title, headers, cols, source):
    set_text(shp(slide, 'Text 0'), title)
    t = tables(slide)[0]
    for c, h in enumerate(headers, start=1):
        set_cell(t, 0, c, h)
    for c, col in enumerate(cols, start=1):
        for r, v in enumerate(col, start=1):
            if isinstance(v, tuple):
                set_cell(t, r, c, v[0], color=v[1])
            else:
                set_cell(t, r, c, v)
    src = shp(slide, 'Text 4'); src.top = Inches(7.45); src.height = Inches(0.6)
    set_text(src, source)

fill_design(s_design1, 'PLAN DESIGN — BLUE SHIELD GOLD PLANS',
 ['Gold Full PPO 1000/30\nCurrent', 'Gold Full PPO 1000/30\nRenewal', 'Gold Access+ HMO 0/35\nCurrent', 'Gold Access+ HMO 0/35\nRenewal'],
 [['$1,000 / $2,000', '$7,900 / $15,800', '20% after ded.', '$30 / $50 ded. waived', '20% after ded.', '$250 + 20% after ded.', '$30 ded. waived', '$15 • $50 • $80\n$250 / $500 Rx ded.', f'{money(PPO_CUR, True)}\n—'],
  ['$1,000 / $2,000', '$7,900 / $15,800', '20% after ded.', '$30 / $55 ded. waived', '20% after ded.', '$250 + 20% after ded.', '$30 ded. waived', '$25–$30 • $50–$70 • $80–$110\n$300 / $600 Rx ded.', f'{money(PPO_REN, True)}\n+15.8%'],
  ['None', '$7,500 / $15,000', 'Copays (no coinsurance)', '$35 / $70', '$600/day up to 5 days', '$325 (waived if admitted)', '$35', '$20 • $50 • $70\nno Rx deductible', f'{money(HMO_CUR, True)}\n—'],
  ['None', '$7,500 / $15,000', 'Copays (no coinsurance)', '$35 / $70', '$600/day up to 5 days', '$325 (waived if admitted)', '$35', '$20–$25 • $50–$70 • $70–$100\nno Rx deductible', f'{money(HMO_REN, True)}\n+12.9%']],
 'Source: Blue Shield renewal W0114813 — "Changes to your plan benefits" notices A47514-OFF (PPO) and A47513-OFF (HMO), 1/26; current design per the 2025 Blue Shield benefit summaries and the Foundation’s 2025 OE memo. In-network benefits. 2026 adds Level A / Level B Rx pricing (ranges shown). Gold PPO: specialist $50→$55, Rx deductible $250→$300, ASC surgery $150→$250 + 20%. Gold HMO: ASC surgery $150→$300, hospital outpatient surgery $300→$400.')

fill_design(s_design2, 'PLAN DESIGN — SILVER HMO & KAISER',
 ['Silver Access+ HMO 2300/70\nCurrent', 'Silver Access+ HMO 2100/70\nRenewal (renamed)', 'Kaiser Ded HMO 500/20 (PIBT)\nCurrent', 'Kaiser Ded HMO 1000/20 (PIBT)\nCurrent'],
 [['$2,300 / $4,600', '$8,750 / $17,500', '40–50% after ded.', '$70 / $80 ded. waived', '40% after ded.', '50% after ded.', '$70 ded. waived', '$25 • $85 • $115\n$450 / $900 Rx ded.', f'{money(SIL_CUR, True)}\n—'],
  [('$2,100 / $4,200', GREEN), '$9,300 / $18,600', '40–50% after ded.', '$70 / $90 ded. waived', '40% after ded.', '50% after ded.', '$70 ded. waived', '$25–$30 • $85–$110 • $115\n$450 / $900 Rx ded.', f'{money(SIL_REN, True)}\n+15.6%'],
  ['$500 / $1,000', '$3,000 / $6,000', '20% (surgery, admission, ER)', '$20 / $20 ded. waived', '20% per admission', '20% per visit', '$20 ded. waived', '$10 • $30 • $30\n$100 brand/specialty Rx ded.', '$9,294.00\n12/1/26 rates TBD'],
  ['$1,000 / $2,000', '$3,000 / $6,000', '20% (surgery, admission, ER)', '$20 / $20', '20% per admission', '20% per visit', '$20', '$10 • $30 • $30\n$250 brand/specialty Rx ded.', '$10,654.00\n12/1/26 rates TBD']],
 'Source: Blue Shield renewal W0114813 — notice A47513-OFF (HMO), 1/26: Silver Access+ HMO 2300/70 renamed 2100/70; deductible to $2,100 / $4,200, out-of-pocket max to $9,300 / $18,600, specialist $80→$90, advanced imaging $100→$200, hospital outpatient surgery $1,000→50%. Kaiser (PIBT) design and 12/1/2025 premium per "EMF 2025 Renewal of Kaiser Plans — Benefits and Rates"; Kaiser 12/1/2026 renewal not yet received (TBD). Johnson & Dugan is not the broker on the Kaiser plans.')

# -------------------------------------------------------------- 10 options
O = s_options
set_text(shp(O, 'Text 0'), 'RENEWAL OPTIONS — BLUE SHIELD')
t = tables(O)[0]
set_cell(t, 0, 0, 'Scenario — Blue Shield Plans Offered')
def pct(x): return f'{(x/BSC_CUR-1)*100:+.1f}%'
set_cell(t, 1, 0, 'Renewal as quoted\nGold PPO 1000/30 • Gold HMO 0/35 • Silver HMO 2100/70')
set_cell(t, 1, 1, money(BSC_REN)); set_cell(t, 1, 2, money(BSC_REN*12)); set_cell(t, 1, 3, f'+{money((BSC_REN-BSC_CUR)*12)} / {pct(BSC_REN)}')
set_cell(t, 2, 0, 'Option A — lower premium\nSilver PPO 2100/75 • Gold HMO 1500/35 • Silver HMO 2850/70')
set_cell(t, 2, 1, money(OPT_A)); set_cell(t, 2, 2, money(OPT_A*12)); set_cell(t, 2, 3, f'+{money((OPT_A-BSC_CUR)*12)} / {pct(OPT_A)}')
set_cell(t, 3, 0, 'Option B — richer benefits\nGold PPO 750/35 • Platinum HMO 0/30 • Gold HMO 1500/35')
fit_table_height(t, 2.64)
set_cell(t, 3, 1, money(OPT_B)); set_cell(t, 3, 2, money(OPT_B*12)); set_cell(t, 3, 3, f'+{money((OPT_B-BSC_CUR)*12)} / {pct(OPT_B)}')
set_text(shp(O, 'Text 2'), 'Annual Blue Shield Premium — Renewal vs. Options')
set_chart(charts(O)[0], ['Current', 'Renewal\nas quoted', 'Option A\nlower premium', 'Option B\nricher benefits'],
          [('Annual Premium', [round(BSC_CUR*12), round(BSC_REN*12), round(OPT_A*12), round(OPT_B*12)])], number_format='"$"#,##0')
set_text(shp(O, 'Text 3'), 'What the options show')
set_text(shp(O, 'Text 4'),
 f'Option A holds the increase to +1.4% by moving each plan down one metal step — saving {money((BSC_REN-OPT_A)*12)} a year against the renewal as quoted — but raises deductibles and copays for the 18 Blue Shield employees.\n'
 f'Option B buys richer benefits for {money((OPT_B-BSC_REN)*12)} a year more than the renewal; it is shown for completeness rather than as a recommendation.\n'
 'Marketing to other carriers (medical) and dental quotes from Lincoln and Blue Shield are in progress; those proposals will be added here when received. Kaiser (PIBT) is unchanged in every option.')
set_text(shp(O, 'Text 5'),
 'Source: Blue Shield of California renewal W0114813 — "Plan rate comparison for your renewal" grid, effective 12/1/2026, priced on the 6/23/2026 census (18 subscribers / 26 members). Each option maps every current plan to the Blue Shield alternative shown. Option plan designs are summarized in the renewal packet; a side-by-side benefit comparison will follow with the marketing results.')

# ------------------------------------------------ 11 DENTAL & LIFE divider
set_text(shp(s_ancdiv, 'Text 0'), 'DENTAL, LIFE & DISABILITY')
set_text(shp(s_ancdiv, 'Text 1'), 'DELTA DENTAL • LINCOLN FINANCIAL')

# --------------------------------------------------------------- 12 dental
D = s_dental
set_text(shp(D, 'Text 2'), 'Delta Dental of California PPO — administrative services only (ASO) through the JDH Pool, group #00673-01122 • renews 1/1/2027 for a two-year term through 12/31/2028')
t = tables(D)[0]
set_cell(t, 0, 2, 'Current Equivalent Rate'); set_cell(t, 0, 3, 'Renewal Equivalent Rate')
for r, vals in enumerate([('Employee Only', '20', '$64.89', 'TBD', 'TBD'),
                          ('Employee + Spouse', '5', '$128.55', 'TBD', 'TBD'),
                          ('Employee + Child(ren)', '1', '$128.55', 'TBD', 'TBD'),
                          ('Employee + Family', '5', '$196.91', 'TBD', 'TBD'),
                          ('TOTAL', '31', '$3,053.65', 'TBD', 'TBD')], start=1):
    for c, v in enumerate(vals):
        set_cell(t, r, c, v)
t2 = tables(D)[1]
set_cell(t2, 4, 0, 'Major & Prosthodontics'); set_cell(t2, 5, 0, 'Deductible (Ind / Family; waived D&P)')
set_text(shp(D, 'Text 5'), '29.61%'); set_text(shp(D, 'Text 6'), 'admin fee, % of paid claims'); set_text(shp(D, 'Text 7'), 'up from 27.80% (+6.5%)')
set_text(shp(D, 'Text 9'), 'ASO: the Foundation pays actual dental claims plus Delta’s administrative fee; the equivalent rates above fund payroll contributions and COBRA. No signature is required — confirmation to Delta at least 60 days before 1/1/2027.')
set_text(shp(D, 'Text 10'), 'Source: Delta Dental of California renewal letter, JDH Pool group #00673 (Plan I — Embarcadero Media 01122 & 01124), dated 8/13/2026; enrollment per the 12/1/2026 dental census (31 enrolled, 10 waived); current equivalent rates per the Johnson & Dugan 12/1/2025 rate card. Renewal equivalent rates will be set once the ASO renewal is accepted (TBD).')
h = tables(D)[2]
set_cell(h, 0, 1, '2023'); set_cell(h, 0, 2, '2025'); set_cell(h, 0, 3, '2027')
set_cell(h, 1, 1, 'TBD'); set_cell(h, 1, 2, '0%'); set_cell(h, 1, 3, '+6.5%')
delete_table_col(h, 4)
set_text(shp(D, 'History Note'), 'Administrative-fee action at each Delta contract renewal (two-year terms). 1/1/2025: fee held at 27.80%. 1/1/2027: fee moves to 29.61% of claims (+6.5%). The 1/1/2023 renewal letter is not in the client file.')

# ------------------------------------------------------------- 13 life & LTD
L = s_life
set_text(shp(L, 'Text 0'), 'LIFE, AD&D & LTD RENEWAL')
set_text(shp(L, 'Text 2'), 'Lincoln Financial Basic Life/AD&D (policy 10219867) and Long-Term Disability (policy 10219868) • 100% employer paid • renews 12/1/2026, rates guaranteed to 12/1/2028')
t = tables(L)[0]
add_table_row(t, 2)     # LTD row after AD&D
hdr = ('Coverage', 'Lives', 'Benefit', 'Volume', 'Rate: current → renewal', 'Monthly Premium: current → renewal')
body = [('Basic Life — Class 1', '41', '$20,000 flat', '$740,000', '$0.189 → $0.198 /$1,000', '$139.86 → $146.52'),
        ('AD&D — Class 1', '41', 'Matches life', '$740,000', '$0.020 → $0.020 /$1,000', '$14.80 → $14.80'),
        ('LTD — Classes 1 & 2', '41', '66.67% to $8,000', '$208,789 payroll', '$0.275 → $0.289 /$100', '$574.17 → $603.40'),
        ('TOTAL', '41', '—', '—', '—', '$728.83 → $764.72')]
for c, v in enumerate(hdr): set_cell(t, 0, c, v)
for r, vals in enumerate(body, start=1):
    for c, v in enumerate(vals): set_cell(t, r, c, v)
fit_table_height(t, 2.15)
t2 = tables(L)[1]
prov = [('Benefit Amount', '$20,000 flat life + matching AD&D, all full-time employees'),
        ('Contribution', '100% employer paid (non-contributory)'),
        ('Age Reduction', '35% at 65; +25% at 70; +15% at 75 (of original)'),
        ('LTD Benefit', '66.67% of earnings to $8,000/mo; 90-day elimination; to SSNRA'),
        ('Rate Guarantee', '24 months, through 12/1/2028')]
for r, vals in enumerate(prov, start=1):
    for c, v in enumerate(vals): set_cell(t2, r, c, v)
set_text(shp(L, 'Text 5'), '+4.9%'); set_text(shp(L, 'Text 6'), 'first increase since 2018'); set_text(shp(L, 'Text 7'), 'no plan design changes')
set_text(shp(L, 'Text 9'), 'Lincoln moved the anniversary from 8/1 to 12/1 to align with medical. The ~$36/month increase could be offset if the Foundation adds Lincoln voluntary life or dental (carrier offer, 8/31/2026).')
set_text(shp(L, 'Text 10'), 'Sources: Lincoln Financial Renewal Package 278270, renewal date 12/1/2026 (41 billed lives; life volume $740,000; LTD covered payroll $208,789); Lincoln Basic Life/AD&D and LTD benefit summaries (2024); Lincoln renewal email 8/31/2026.')
h = tables(L)[2]
set_cell(h, 0, 1, '2024'); set_cell(h, 0, 2, '2026'); set_cell(h, 1, 1, '0%'); set_cell(h, 1, 2, '+4.9%')
set_text(shp(L, 'History Note'), 'Rate action at each Lincoln renewal. Rates have been unchanged since 2018; the 8/1/2024 renewal was a two-year 0% renewal, and 12/1/2026 is a +4.9% renewal for another two-year term.')

# ------------------------------------------------- 14 CONTRIBUTIONS divider
set_text(shp(s_condiv, 'Text 1'), 'STRATEGY • COMPOSITE RATES • RENEWAL IMPACT')

# ------------------------------------------------------------ 15 strategy
T = s_strat
bsc_inc = BSC_REN - BSC_CUR
set_text(shp(T, 'Text 2'),
 'Embarcadero Media Foundation funds a percentage of premium for both employee and dependent coverage, medical and dental, based on years of service: 50% under two years, 60% from two to three years, and 70% at three or more years.\n'
 f'On the 12/1/2025 payroll, employees contribute {money(ALL_EE_M)} a month toward medical — {money(ALL_EE_M*12)} a year — and the Foundation funds {money(ALL_ER_M)} a month, or {money(ALL_ER_M*12)} a year: a {all_er_share*100:.1f}% employer share.\n'
 'Twenty of 27 medical enrollees are in the 70% band and seven in the 50% band; no one currently sits in the 60% band.\n'
 f'Because contributions are a percentage of premium, the strategy passes the same share of any increase to employees: at {all_er_share*100:.1f}% blended, the Foundation would absorb about {money(bsc_inc*all_er_share)} of the {money(bsc_inc)} monthly Blue Shield increase and employees about {money(bsc_inc*(1-all_er_share))}.')
t = tables(T)[0]
for r, vals in enumerate([('Medical (Blue Shield + Kaiser)', f'{all_er_share*100:.1f}%', f'{(1-all_er_share)*100:.1f}%'),
                          ('Dental (Delta PPO)', f'{den_er_share*100:.1f}%', f'{(1-den_er_share)*100:.1f}%'),
                          ('Total medical & dental', f'{tot_er_share*100:.1f}%', f'{(1-tot_er_share)*100:.1f}%')], start=1):
    for c, v in enumerate(vals): set_cell(t, r, c, v)
set_text(shp(T, 'Text 4'), f'{all_er_share*100:.1f}%'); set_text(shp(T, 'Text 5'), 'employer share'); set_text(shp(T, 'Text 6'), 'of medical premium today')
set_text(shp(T, 'Text 7'), f'Employee and employer contributions per the 2025 Consolidated Billing export from Ease (semi-monthly deductions × 24, 12/1/2025 plan year); strategy per the Embarcadero Media Foundation 2025 Open Enrollment Memo. Shares computed against {money(ALL_EE_M+ALL_ER_M)} monthly medical premium on the 12/1/2025 roster (27 medical enrollees).')

# ------------------------------------------------------------ 16 composite
K = s_comp
t = tables(K)[0]
for c, hname in enumerate(['Gold Full PPO 1000/30\nRenewal composite', 'Gold Access+ HMO 0/35\nRenewal composite', 'Kaiser Ded HMO 500/20\nCurrent (PIBT tier rates)', 'Kaiser Ded HMO 1000/20\nCurrent (PIBT tier rates)'], start=2):
    set_cell(t, 0, c, hname)
kp = {'EE': (1394.00, 1242.00), 'ES': (2787.00, 2485.00), 'EC': (3950.00, 3201.00), 'EF': (3950.00, 3201.00)}
enrolled = {'EE': '19', 'ES': '2', 'EC': '1', 'EF': '5'}
for r, tier in enumerate(['EE', 'ES', 'EC', 'EF'], start=1):
    set_cell(t, r, 1, enrolled[tier])
    set_cell(t, r, 2, money(PPO_C[tier], True)); set_cell(t, r, 3, money(HMO_C[tier], True))
    set_cell(t, r, 4, money(kp[tier][0], True)); set_cell(t, r, 5, money(kp[tier][1], True))
set_text(shp(K, 'Takeaway'),
 'How to read the composite rate card\n'
 'Blue Shield bills age-banded rates by member; the composite converts each plan’s renewal premium into one set of four tier rates for payroll purposes, using the Johnson & Dugan calculator: premium ÷ subscribers, an employee-only factor (0.6044 PPO, 1.0000 HMO), then 2.2 / 2.0 / 3.0 tier weights.\n'
 f'The PPO composite is priced on its 11 enrolled subscribers ({money(PPO_REN, True)} a month) and the HMO on its 6 ({money(HMO_REN, True)}); the Silver Access+ HMO (one subscriber) is billed at its age rate of {money(SIL_REN, True)}.\n'
 'Kaiser (PIBT) already bills flat tier rates; the 12/1/2025 rates are shown until the 12/1/2026 Kaiser renewal is received (TBD). These rates set employee contributions — they are not what Blue Shield bills.')
set_text(shp(K, 'Text 4'),
 'Source: Blue Shield renewal W0114813 plan totals (Gold Full PPO $26,968.02 / 11 subscribers; Gold Access+ HMO $6,066.26 / 6 subscribers) run through the Johnson & Dugan BSC Composite Rate Calculation Worksheets (Gold Full PPO 1000 and Gold HMO Access, 12/1/2025 method). Kaiser tier rates per the 12/1/2025 rate card. The Enrolled column shows the full 27-subscriber medical tier mix.')

# --------------------------------------------------- 17 scenario impact (BSC)
Z = s_scen
set_text(shp(Z, 'Text 0'), 'CONTRIBUTION IMPACT – BLUE SHIELD RENEWAL')
cur_a, ren_a = BSC_CUR * 12, BSC_REN * 12
er0, ee0 = cur_a * bsc_er_share, cur_a * (1 - bsc_er_share)
A_er, A_ee = ren_a * bsc_er_share, ren_a * (1 - bsc_er_share)
B_ee = ee0; B_er = ren_a - B_ee
t = tables(Z)[0]
delete_table_col(t, 3)
for col, w in zip(t.columns, (3.4, 3.4, 3.4)):
    col.width = Inches(w)
set_cell(t, 0, 0, 'Annual Cost — Blue Shield Renewal as Quoted')
set_cell(t, 0, 1, 'A. Hold 50 / 60 / 70%\ncurrent tenure schedule'); set_cell(t, 0, 2, 'B. Hold Flat\nemployee dollars unchanged')
vals = [('Employer cost', money(A_er), money(B_er)),
        ('Employee cost', money(A_ee), money(B_ee)),
        ('Employer change vs. today', f'+{money(A_er-er0)}', f'+{money(B_er-er0)}'),
        ('Employee change vs. today', f'+{money(A_ee-ee0)}', '$0'),
        ('Employee share of premium', f'{A_ee/ren_a*100:.1f}%', f'{B_ee/ren_a*100:.1f}%')]
for r, row in enumerate(vals, start=1):
    for c, v in enumerate(row): set_cell(t, r, c, v)
set_text(shp(Z, 'Text 2'), 'Annual Cost Split by Scenario — Blue Shield Renewal')
set_chart(charts(Z)[0], ['A. Hold\n50/60/70%', 'B. Hold Flat\nemployee $'],
          [('Employer', [round(A_er), round(B_er)]), ('Employee', [round(A_ee), round(B_ee)])], number_format='"$"#,##0')
set_text(shp(Z, 'Text 3'), 'What this means for the Foundation')
set_text(shp(Z, 'Text 4'),
 f'The Blue Shield renewal costs {money(ren_a)} a year, {money(ren_a-cur_a)} more than today; where that lands depends on the approach.\n'
 f'A keeps the 50 / 60 / 70% schedule: the Foundation absorbs about {money(A_er-er0)} and employees about {money(A_ee-ee0)} — roughly {money((A_ee-ee0)/18/12)} per Blue Shield employee per month.\n'
 f'B holds employee dollars flat: the Foundation absorbs the full {money(ren_a-cur_a)} and the employee share falls from {(1-bsc_er_share)*100:.1f}% to {B_ee/ren_a*100:.1f}%.\n'
 'Kaiser (PIBT) is excluded until its 12/1/2026 renewal arrives.', pt=11)
set_text(shp(Z, 'Text 5'),
 f'Scenario A applies the {bsc_er_share*100:.1f}% employer share observed for Blue Shield enrollees on the 12/1/2025 payroll (Consolidated Billing export) to the renewal; B holds employee dollars at today’s {money(ee0)}. Blue Shield renewal as quoted, {money(ren_a)} annual (today {money(cur_a)}). Kaiser and dental excluded pending renewals; other strategies not modeled.')

# ---------------------------------------------- 18 employee contributions
Y = s_eecon
set_text(shp(Y, 'Text 0'), 'EMPLOYEE CONTRIBUTIONS — RENEWAL COMPOSITES')
t = tables(Y)[0]
set_cell(t, 0, 2, '< 2 years\n50% employer'); set_cell(t, 0, 3, '2–3 years\n60% employer'); set_cell(t, 0, 4, '3+ years\n70% employer')
tiers = [('Employee Only', 'EE'), ('Employee + Spouse', 'ES'), ('Employee + Child(ren)', 'EC'), ('Family', 'EF')]
r = 1
for plan, comp in (('Blue Shield Gold Full PPO', PPO_C), ('Blue Shield Gold Access+ HMO', HMO_C)):
    for label, key in tiers:
        set_cell(t, r, 0, plan); set_cell(t, r, 1, label)
        for c, share in enumerate((0.50, 0.40, 0.30), start=2):
            set_cell(t, r, c, money(comp[key] * share))
        r += 1
    r += 1    # blank spacer row
delete_table_row(t, 5)
set_text(shp(Y, 'Takeaway'),
 'Monthly employee contribution by tier at the current 50 / 60 / 70% tenure schedule, priced on the 12/1/2026 Blue Shield renewal composites\n'
 f'Employee-only contributions on the Gold PPO move to {money(PPO_C["EE"]*0.30)} a month at the 70% band (from {money(PPO_C0["EE"]*0.30)} on the current composite of {money(PPO_C0["EE"], True)}) and to {money(PPO_C["EE"]*0.50)} at the 50% band.\n'
 f'The Gold HMO stays the lower-cost choice for employees at every tier — {money(HMO_C["EE"]*0.30)} employee-only at 70% versus {money(PPO_C["EE"]*0.30)} on the PPO.')
set_text(shp(Y, 'Text 4'),
 'Contribution amounts are monthly and rounded to the dollar. Composite tier rates from the COMPOSITE RATE CARD; employee share = 100% less the employer percentage for the employee’s tenure band. Kaiser tiers to follow once the 12/1/2026 Kaiser renewal is received; dental contributions follow the same schedule on the ASO equivalent rates (TBD).')

# ------------------------------------------------------------- 19 timeline
W = s_timeline
t = tables(W)[0]
add_table_row(t, 1)
rows = [('Receive Kaiser (PIBT) 12/1/2026 renewal and medical marketing results', 'Johnson & Dugan', '9/18/26'),
        ('Receive Lincoln and Blue Shield dental quotes; decide dental carrier / ASO renewal', 'Johnson & Dugan / Foundation', '9/25/26'),
        ('Finalize medical plan decision — Blue Shield renewal as quoted, Option A or Option B', 'Foundation leadership', '10/9/26'),
        ('Confirm contribution approach and set 2026 payroll deductions in Ease', 'Foundation / Johnson & Dugan', '10/16/26'),
        ('Open enrollment memo and Ease enrollment window', 'Foundation / Johnson & Dugan', '10/26 – 11/6/26'),
        ('Carrier submissions; Delta renewal confirmation (60 days before 1/1/27); Lincoln acceptance', 'Johnson & Dugan', '11/13/26'),
        ('Effective date', '—', '12/1/26 (Delta 1/1/27)')]
for r, vals in enumerate(rows, start=1):
    for c, v in enumerate(vals): set_cell(t, r, c, v)
set_text(shp(W, 'Text 4'),
 'Choose the medical path for Blue Shield: the renewal at +15.3%, Option A (lower-premium plans) at +1.4%, or Option B (richer plans) at +17.1% — and confirm Kaiser once its renewal arrives.\n'
 'Choose the dental path: accept the Delta ASO two-year renewal at a 29.61% fee, or move to a fully insured Lincoln or Blue Shield plan. Confirm the 50 / 60 / 70% contribution schedule for 2026.')
set_text(shp(W, 'Text 5'), 'Target dates are proposed and work back from the 12/1/2026 effective date (Delta Dental 1/1/2027); confirm or adjust at the renewal meeting.')

# ----------------------------------------------------------------- finish
delete_slides(prs, TO_DELETE)
save(prs, OUT)
print('saved', OUT, 'slides:', len(prs.slides))
print(f'bsc_er_share={bsc_er_share:.4f} all={all_er_share:.4f} den={den_er_share:.4f} tot={tot_er_share:.4f}')
print('A:', round(A_er), round(A_ee), 'B:', round(B_er), round(B_ee), 'today:', round(er0), round(ee0))
