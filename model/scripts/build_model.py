"""Builds ai_data_center_debt.xlsx. Every number the model computes is an Excel formula.
A fill says what a cell holds: green a figure typed in from a source, yellow one set by judgement, orange a formula that
takes figures from other sheets; a formula on figures of its own sheet has none. A typed figure is typed on every sheet that
uses it; a formula refers to another sheet only for what is calculated there."""
import datetime as dt, math, os, re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.hyperlink import Hyperlink
from facts import *

OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'ai_data_center_debt.xlsx')
FONT = 'Arial'
BLACK, GREY, WHITE, LINK = '000000', '808080', 'FFFFFF', '0563C1'
fill = lambda c: PatternFill('solid', fgColor=c)
F_HDR, F_SUB, F_SRC, F_KEY, F_LINK = map(fill, ('1F3864', 'D9E1F2', 'E2EFDA', 'FFFF00', 'FCE4D6'))
TOTAL = Border(top=Side(style='thin', color='808080'))
NUM, NUM0, NUM2 = '#,##0.0;(#,##0.0);"-"', '#,##0;(#,##0);"-"', '#,##0.00;(#,##0.00);"-"'
PCT, PCT2, MULT, DATE, FAC = '0.0%;(0.0%);"-"', '0.00%;(0.00%);"-"', '0.00"x"', 'd mmm yyyy', '0.0000'
wb = Workbook(); wb.remove(wb.active)

def font(color=BLACK, bold=False, italic=False, size=10): return Font(name=FONT, color=color, bold=bold, italic=italic, size=size)
def put(ws, ref, v, fmt=None, bold=False, color=None, fill=None, italic=False, size=10, wrap=False, align=None):
    c = ws[ref]; c.value = v
    if fill is None and color is None and isinstance(v, (int, float, dt.date)): fill = F_SRC
    c.font = font(color or BLACK, bold, italic, size)
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=wrap, horizontal=align, vertical='center')
    return c
LEGEND = {'src': ('Green fill: figure typed in from a source named beside it', F_SRC), 'key': ('Yellow fill: figure set by judgement', F_KEY),
          'link': ('Orange fill: formula that takes figures from other sheets', F_LINK), None: ('No fill: formula on figures of this sheet only', None)}
WIDE = {}
def sheet(name, title, sub, fills, widths, tab):
    ws = wb.create_sheet(name); ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = tab
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w; assert w <= 80
    WIDE[name] = len(widths)
    for k in range(1, len(widths) + 1): ws.cell(1, k).fill = F_HDR
    put(ws, 'A1', title, bold=True, size=14, color=WHITE, fill=F_HDR); ws.row_dimensions[1].height = 24
    across(ws, 2, 1, sub, italic=True, color=GREY)
    for i, k in enumerate([*fills, None] if fills else []): across(ws, 3 + i, 1, LEGEND[k][0], fill=LEGEND[k][1])
    ws.oddFooter.left.text = 'AI data center debt, 21 December 2026'; ws.oddFooter.center.text = '&A'; ws.oddFooter.right.text = 'Page &P of &N'
    ws.page_setup.orientation = 'landscape'; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    return ws, 3 + (len(fills) + 1 if fills else 0) + 1
def band(ws, r, text, f=F_SUB, color=BLACK):
    for k in range(1, WIDE[ws.title] + 1): ws.cell(r, k).fill = f
    put(ws, f'A{r}', text, bold=True, fill=f, color=color)
def heads(ws, r, names, text=()):
    """Column headers, right-aligned over figures; the first column and those listed in `text` hold words."""
    for i, n in enumerate(names): put(ws, f'{L(1 + i)}{r}', n, bold=True, wrap=True, align=None if i == 0 or L(1 + i) in text else 'right')
def across(ws, r, c0, text, **k):
    """A text on row r from column c0, merged over as many columns as keep it within 80 units, wrapped, in a row as tall as it needs."""
    c1 = c0; w = lambda a, z: sum(ws.column_dimensions[L(i)].width for i in range(a, z + 1))
    while c1 < WIDE[ws.title] and w(c0, c1 + 1) <= 80: c1 += 1
    put(ws, f'{L(c0)}{r}', text, wrap=True, **k)
    if c1 > c0: ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
    lines = math.ceil(len(text) * (1.0 if k.get('bold') else .86) / w(c0, c1)); ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 13.5 * lines + 1)
def note(ws, r, t): across(ws, r, 1, t, italic=True, color=GREY)
def total(ws, r):
    for k in range(1, WIDE[ws.title] + 1): ws.cell(r, k).border = TOTAL
def go(ws, ref, name, text=None):
    ws[ref].hyperlink = Hyperlink(ref=ref, location=f"'{name}'!A1", display=str(ws[ref].value)); ws[ref].font = font(LINK, True); ws[ref].font = Font(name=FONT, size=10, bold=True, underline='single', color=LINK)
NAVY, BLUE, MID, PALE = '1F3864', '2F5597', '7F7F7F', 'BFBFBF'
xl = lambda d: f'DATE({d.year},{d.month},{d.day})'

# ------------------------------------------------------------------ Credit: rates, and what the companies behind the rent pay
cr, r = sheet('Credit', 'What the companies behind the rent pay to borrow', 'Treasury yields, the bonds of the companies that pay or back the rent, and the yearly chance of failure that their prices imply',
              ['src', 'key'], [50, 10, 12, 10, 8, 10, 10, 11, 11, 60], MID)
band(cr, r, 'Treasury yields and discount factors'); r += 1
note(cr, r, PAR_SRC + '. Yields between the published maturities are read off a straight line; discount factors follow by bootstrapping, one half-year at a time'); r += 1
P0 = r + 1
heads(cr, r, ['Published maturity (years)', 'Yield']); r += 1
for t, y in PAR: put(cr, f'A{r}', t, '0.0', align='left', color=BLACK); put(cr, f'B{r}', y / 100, PCT2); r += 1
P1 = r - 1; r += 1
heads(cr, r, ['Half-year', 'Years', 'Par yield', 'Discount factor', 'Sum of factors']); r += 1
Z0 = r
put(cr, f'A{r}', 'Today'); put(cr, f'B{r}', 0, '0.0', color=BLACK); put(cr, f'D{r}', 1, FAC, color=BLACK); put(cr, f'E{r}', 0, FAC, color=BLACK); r += 1
for i in range(1, 36):
    put(cr, f'A{r}', f'{i}'); put(cr, f'B{r}', f'=B{r - 1}+0.5', '0.0')
    m = f'MATCH(B{r},$A${P0}:$A${P1},1)'; rng = lambda c, k: f'INDEX(${c}${P0}:${c}${P1},{k})'
    put(cr, f'C{r}', f'={rng("B", m)}+(INDEX($B${P0}:$B${P1},{m}+1)-{rng("B", m)})*(B{r}-{rng("A", m)})/(INDEX($A${P0}:$A${P1},{m}+1)-{rng("A", m)})', PCT2)
    put(cr, f'D{r}', f'=(1-C{r}/2*E{r - 1})/(1+C{r}/2)', FAC); put(cr, f'E{r}', f'=E{r - 1}+D{r}', FAC); r += 1
Z1 = r - 1; r += 1
def par_at(x):
    m = f'MATCH({x},$A${P0}:$A${P1},1)'; I = lambda c, k: f'INDEX(${c}${P0}:${c}${P1},{k})'
    return f'({I("B", m)}+({I("B", m + "+1")}-{I("B", m)})*({x}-{I("A", m)})/({I("A", m + "+1")}-{I("A", m)}))'
def df(x, pre='Credit!'):
    """Treasury discount factor x years ahead, between the half-years of the table."""
    m_ = f'(INT(({x})*2)+1)'; I = lambda q: f'INDEX({pre}$D${Z0}:$D${Z1},{q})'
    return f'{I(m_)}^(1-(({x})*2-INT(({x})*2)))*{I(m_ + "+1")}^(({x})*2-INT(({x})*2))'
band(cr, r, 'Bonds of the companies behind the rent'); r += 1
note(cr, r, f'{FUND}. Prices exclude accrued interest. The yield solves price plus accrued interest = value of the remaining payments, by Newton\'s method in the grey cells to the right; the spread is over the Treasury yield of the same maturity'); r += 1
note(cr, r, 'Yearly chance of failing: the constant yearly chance at which a bond that pays its coupon until the company fails, and then the recovery below on its face value, is worth its price at Treasury discount rates (Hull, Options, Futures, and Other Derivatives, "Estimating default probabilities from bond prices"; coupons taken as paid continuously). Spread / (1 - recovery), the credit triangle, is shown beside it: the two agree for a bond near par and part for one far below it. These chances are the ones bond prices imply, so they include what investors charge for bearing the risk and are higher than past failure rates'); r += 1
put(cr, f'A{r}', 'Valuation date'); put(cr, f'B{r}', VAL, DATE); VD = f'$B${r}'; r += 1
put(cr, f'A{r}', 'Share of face value that holders of a failed company\'s ordinary bonds get back'); put(cr, f'B{r}', 0.4, PCT, fill=F_KEY); put(cr, f'J{r}', 'The convention of the credit default swap market. CoreWeave has about $20bn of secured loans ranking ahead of these bonds, so less is plausible there: Results shows the effect', wrap=True, color=GREY, italic=True); RU = f'$B${r}'; r += 2
SPR, OWN, INT, YLD, HZ = {}, {}, {}, {}, []
def bondrows(bonds, name, hazard=True):
    """One row for each bond: years, yield, spread and, for a company's own bonds, the yearly chance of failing. Returns the first and last row."""
    global r
    a0 = r
    for c, m, p in bonds:
        put(cr, f'A{r}', name(c, m)); put(cr, f'B{r}', c / 100, '0.000%'); put(cr, f'C{r}', m, DATE); put(cr, f'D{r}', p, '0.000')
        put(cr, f'E{r}', f'=(C{r}-{VD})/365.25', NUM2); r += 1
    for q in range(a0, r):
        n = f'(INT(E{q}*2)+1)'; w = f'(E{q}*2-INT(E{q}*2))'; prev = f'B{q}+(100-D{q})/100/E{q}'
        val = lambda y: f'((1+({y})/2)^(-{w}))*(B{q}/2*(1-(1+({y})/2)^(-{n}))/(1-(1+({y})/2)^(-1))+(1+({y})/2)^(-({n}-1)))'
        for k in range(6):
            y = prev if k == 0 else f'{L(12 + k - 1)}{q}'
            put(cr, f'{L(12 + k)}{q}', f'=({y})+0.0001*((D{q}/100+B{q}/2*(1-{w}))-{val(y)})/({val(f"({y})+0.0001")}-{val(y)})', '0.00000%', color=GREY)
        put(cr, f'F{q}', f'=Q{q}', PCT2); put(cr, f'G{q}', f'=F{q}-{par_at(f"E{q}")}', PCT2)
        if hazard:
            put(cr, f'S{q}', f'=-LN({df(f"E{q}", "")})/E{q}', '0.00000%', color=GREY)       # Treasury zero rate, continuous
            hz = lambda x: f'((B{q}+{RU}*({x}))*(1-EXP(-(S{q}+({x}))*E{q}))/(S{q}+({x}))+EXP(-(S{q}+({x}))*E{q}))'
            for k in range(6):
                x = f'MAX(0.0001,G{q}/(1-{RU}))' if k == 0 else f'{L(20 + k - 1)}{q}'
                put(cr, f'{L(20 + k)}{q}', f'=MAX(0.00001,({x})+0.0001*(D{q}/100-{hz(x)})/({hz(f"({x})+0.0001")}-{hz(x)}))', '0.00000%', color=GREY)
            put(cr, f'H{q}', f'=Y{q}', PCT2); put(cr, f'I{q}', f'=G{q}/(1-{RU})', PCT2); HZ.append((q, cr[f'A{q}'].value))
    return a0, r - 1
for co, bonds in CREDIT.items():
    heads(cr, r, [co, 'Coupon', 'Matures', 'Price', 'Years', 'Yield', 'Spread', 'Yearly chance of failing', 'Spread / (1 - recovery)']); r += 1
    a0, a1 = bondrows(bonds, lambda c, m: f'{co} {c:g}% due {m.year}')
    put(cr, f'A{r}', f'{co}: mean', bold=True); total(cr, r)
    for c in 'FGHI': put(cr, f'{c}{r}', f'=AVERAGE({c}{a0}:{c}{a1})', PCT2, bold=True)
    OWN[co] = f'F{r}'; SPR[co] = f'G{r}'; INT[co] = f'Credit!$H${r}'; YLD[co] = f'$F${r}'; r += 2
band(cr, r, 'Bonds of the same companies due in about ten years'); r += 1
note(cr, r, f'{FUND}. For comparison with the investment-grade bonds on single campuses, which are repaid over 10 to 23 years'); r += 1
OWN10, YLD10 = {}, {}
for co, bonds in CREDIT10.items():
    heads(cr, r, [co, 'Coupon', 'Matures', 'Price', 'Years', 'Yield', 'Spread']); r += 1
    a0, a1 = bondrows(bonds, lambda c, m: f'{co} {c:g}% due {m.year}', hazard=False)
    put(cr, f'A{r}', f'{co}: mean', bold=True); total(cr, r)
    for c in 'FG': put(cr, f'{c}{r}', f'=AVERAGE({c}{a0}:{c}{a1})', PCT2, bold=True)
    OWN10[co] = f'F{r}'; YLD10[co] = f'$F${r}'; r += 2
band(cr, r, 'Junk bonds by rating'); r += 1
note(cr, r, INDEX_SRC + '. An index trades near par, so its yearly chance of failing is its spread / (1 - recovery)'); r += 1
heads(cr, r, ['Rating', '', '', '', '', '', 'Spread', 'Yearly chance of failing']); r += 1
for k in ('BB', 'B'):
    put(cr, f'A{r}', f'{k}-rated bonds'); put(cr, f'G{r}', INDEX[k] / 100, PCT2); put(cr, f'H{r}', f'=G{r}/(1-{RU})', PCT2); SPR[k] = f'G{r}'; INT[k] = f'Credit!$H${r}'; r += 1
r += 1
band(cr, r, 'Loans of the same kind that are priced here but not valued'); r += 1
note(cr, r, f'{FUND}. Their issuers are private, so no contract or forecast of rent is public. The yield treats each as repaid in full at maturity'); r += 1
heads(cr, r, ['Notes', 'Coupon', 'Matures', 'Price', 'Years', 'Yield', 'Spread', "Yield of the backer's own bonds", 'Loan less backer']); r += 1
a0, a1 = bondrows([(a['coupon'], a['mat'], a['price']) for a in ALSO], lambda c, m: next(a['name'] for a in ALSO if a['coupon'] == c and a['mat'] == m), hazard=False)
ALSOROW = {}
for q, a in zip(range(a0, a1 + 1), ALSO):
    ALSOROW[a['name']] = q
    if a['behind']: put(cr, f'H{q}', f"={YLD[a['behind']]}", PCT2); put(cr, f'I{q}', f'=F{q}-H{q}', PCT2)
    put(cr, f'J{q}', f"{a['tenant']}{'' if a['behind'] in (None, a['tenant']) else '; ' + a['behind']}. {a['note']}", italic=True, color=GREY, wrap=True)

r = a1 + 2
band(cr, r, 'Investment-grade bonds on single campuses that are priced here but not valued'); r += 1
note(cr, r, IGP_SRC + '. Their repayment schedules are not public: the yield takes interest only until level half-yearly payments begin, then the number of level payments in column J that repay the bond in full. QTS Fayetteville is taken as repaid at maturity'); r += 1
heads(cr, r, ['Notes', 'Coupon', 'Final maturity', 'Price', 'Years', 'Yield', 'Spread', "Yield of the tenant's bonds due in about ten years", 'Bond less tenant', 'Level payments assumed']); r += 1
IGROW = {}
for x in IGP:
    q = r; put(cr, f'A{r}', x['name']); put(cr, f'B{r}', x['coupon'] / 100, '0.000%'); put(cr, f'C{r}', x['mat'], DATE); put(cr, f'D{r}', x['price'], '0.000'); put(cr, f'E{r}', f'=(C{r}-{VD})/365.25', NUM2)
    n = f'(INT(E{q}*2)+1)'; w = f'(E{q}*2-INT(E{q}*2))'; v_ = lambda y: f'(1/(1+({y})/2))'
    if x['level']:
        put(cr, f'J{r}', x['level'], '0', fill=F_KEY); m = f'J{q}'; d_ = f'({n}-{m})'
        pay = f'(B{q}/2/(1-(1+B{q}/2)^(-{m})))'      # the level payment that repays 1 over m half-years at the coupon
        val = lambda y: f'({v_(y)}^{w}*(B{q}/2*(1-{v_(y)}^{d_})/(1-{v_(y)})+{pay}*{v_(y)}^{d_}*(1-{v_(y)}^{m})/(1-{v_(y)})))'
    else: val = lambda y: f'({v_(y)}^{w}*(B{q}/2*(1-{v_(y)}^{n})/(1-{v_(y)})+{v_(y)}^({n}-1)))'
    prev = f'B{q}+(100-D{q})/100/8'
    for k in range(7):
        y = prev if k == 0 else f'{L(12 + k - 1)}{q}'
        put(cr, f'{L(12 + k)}{q}', f'=({y})+0.0001*((D{q}/100+B{q}/2*(1-{w}))-{val(y)})/({val(f"({y})+0.0001")}-{val(y)})', '0.00000%', color=GREY)
    put(cr, f'F{q}', f'=R{q}', PCT2); put(cr, f'G{q}', f'=F{q}-{par_at(f"MIN(E{q},10)")}', PCT2); put(cr, f'H{q}', f"={YLD10[x['credit']]}", PCT2); put(cr, f'I{q}', f'=F{q}-H{q}', PCT2)
    IGROW[x['name']] = q; r += 1
    across(cr, r, 1, f"{x['tenant']}. {x['note']}", italic=True, color=GREY); r += 1
note(cr, r, 'Spread: over the 10-year Treasury yield, or that of the maturity if shorter'); r += 1

# ------------------------------------------------------------------ Rents
rn, r = sheet('Rents', 'What each site earns, and what an empty one could earn', 'Cash after running costs per kW of computing load a month, in 2029 or the first year of full rent',
              ['src', 'key'], [34, 24, 14, 12, 14, 14, 16, 70], MID)
heads(rn, r, ['Notes', 'Tenant', 'Lease signed', 'Load (MW)', 'Cash a year ($m)', 'Year', 'Cash per kW a month ($)']); r += 1
RENT = {}
for b in sorted(B, key=lambda b: -b['noi'] / b['mw']):
    put(rn, f'A{r}', b['name']); put(rn, f'B{r}', b['tenant'], align='right'); put(rn, f'C{r}', b['signed'], align='right', wrap=True); put(rn, f'D{r}', b['mw'], '#,##0.0'); put(rn, f'E{r}', b['noi'], NUM)
    put(rn, f'F{r}', b['nyr'], '0', color=BLACK); put(rn, f'G{r}', f'=E{r}*1000/D{r}/12', '0'); put(rn, f'H{r}', b['cashnote'], italic=True, color=GREY, wrap=True); RENT[b['key']] = f'Rents!$G${r}'; r += 1
r += 1; ig = [b['key'] for b in B if b['behind'] in ('Amazon', 'Meta', 'Oracle')]
loc = lambda k: RENT[k].split('!')[1]
put(rn, f'A{r}', 'Market rent used', bold=True); put(rn, f'G{r}', '=AVERAGE(' + ','.join(loc(k) for k in ig) + ')', '0', bold=True); total(rn, r)
put(rn, f'H{r}', 'Mean of the five leases signed by Amazon, Meta and Oracle, who had a choice of sites and needed nobody\'s backing', italic=True, color=GREY, wrap=True); MKT = f'Rents!$G${r}'; r += 2
band(rn, r, 'Other evidence on rent, for comparison; none of it is used'); r += 1
for lab, x, why in (('Asking rent in the eight main US markets', 165.31, 'CBRE, first half of 2026, blocks of 10 MW and more, as reported by the trade press. Before running costs and in the most sought-after places'),
                    ('Nvidia at Peru Ridge and South Valley, Nevada', 181, 'Measured AI, 21 December 2026: an estimate from a rent set at 9.5% of what the campuses cost to build, about $24m per MW with their own power plants. The tenant pays the running costs'),
                    ('Rent that returns 9.5% a year on $12m per MW', 95, 'The same rule applied to the middle of the $11m to $13m per MW that Applied Digital gives for its campuses')):
    put(rn, f'A{r}', lab, wrap=True); put(rn, f'G{r}', x, '0'); put(rn, f'H{r}', why, italic=True, color=GREY, wrap=True); r += 1
r += 1; band(rn, r, 'The two investment-grade bonds valued for comparison'); r += 1
for b in SAFE:
    put(rn, f'A{r}', b['name']); put(rn, f'B{r}', b['tenant'], align='right'); put(rn, f'C{r}', b['signed'], align='right', wrap=True); put(rn, f'D{r}', b['mw'], '#,##0.0'); put(rn, f'E{r}', b['noi'], NUM)
    put(rn, f'F{r}', b['nyr'], '0', color=BLACK); put(rn, f'G{r}', f'=E{r}*1000/D{r}/12', '0'); put(rn, f'H{r}', b['cashnote'], italic=True, color=GREY, wrap=True); RENT[b['key']] = f'Rents!$G${r}'; r += 1

# ------------------------------------------------------------------ Valuation
Y0, Y1 = 2026, 2052; NY = Y1 - Y0 + 1
va, r = sheet('Valuation', 'Valuation of the thirteen notes, and of two investment-grade bonds', 'Money in $m unless a label says otherwise. Each block runs from the terms of the notes to their value, with years and payment dates across. The two investment-grade bonds come last',
              ['src', 'key', 'link'], [58, *[11.5] * max(NY, 34)], BLUE)
band(va, r, 'Assumptions used in every block', F_HDR, WHITE); r += 1
A = {}
def assume(k, label, v, fmt, why, f=F_KEY):
    global r
    put(va, f'A{r}', label, wrap=True); put(va, f'B{r}', v, fmt, fill=f); (why and across(va, r, 3, why, italic=True, color=GREY)); A[k] = f'$B${r}'; r += 1
def sub(t):
    global r
    r += 1; put(va, f'A{r}', t, bold=True); r += 1
assume('val', 'Valuation date', VAL, DATE, FUND, F_SRC)
sub('If a tenant and its backer fail')
assume('wA', 'Chance the tenant, or whoever takes over its business, keeps the site', .5, PCT, 'Cyxtera leased about 40 of its 60 or so data centers and went into Chapter 11 in 2023; press reports name at least five leases that it gave up, and the buyer of its business kept most of the rest')
assume('pg', 'Chance the failure comes in a glut of data centers', .5, PCT, 'A tenant of this kind is most likely to fail when demand for AI computing has fallen short, which is also when empty sites are hardest to let')
assume('dA', 'Months without rent if the site is kept', 6, '0', 'Time in court before the tenant decides')
assume('dB', 'Months without rent if re-let in an ordinary market', 18, '0', 'The notes themselves allow six to twelve months to find a replacement tenant (Raylan Finance)')
assume('dC', 'Months without rent if re-let in a glut', 30, '0', '')
assume('cut', 'Rent in a glut, as a share of the market rent', .6, PCT, '')
assume('fit', 'Cost of refitting for a new tenant ($m per MW)', 1, '0.0', 'About a twelfth of what these sites cost to build ($9m to $13m per MW in the filings)')
assume('new', 'Length of a new lease (years)', 15, '0', 'The usual first term in this group')
assume('g', 'Yearly growth of rent', .03, PCT, 'The usual growth in these leases (2.5% to 3.5%)', F_SRC)
assume('k', 'Yield at which a buyer would value an empty or re-let site', B_YIELD / 100, PCT2, 'Yield of the ICE BofA single-B US High Yield index, 18 December 2026 (FRED)', F_SRC)
assume('cost', 'Legal and selling costs after a failure, share of the site\'s value', .05, PCT, '')
assume('capS', 'Claim for a rejected lease: share of the rent still to come', .15, PCT, 'US Bankruptcy Code, section 502(b)(6): the greater of one year of rent and 15% of the rent still to come, up to three years. It counts only where the old rent was above the new one', F_SRC)
assume('RUc', 'Share of that claim paid', .4, PCT, 'As for the failed company\'s ordinary bonds (Credit)')
sub('While a site is unfinished')
assume('ib', 'Yearly chance the site is not delivered and the tenant walks away', f'={INT["B"]}', PCT2, 'As for a single-B company: until delivery, lenders rely on the developer\'s promise to finish, and most leases let the tenant leave if delivery is some months late', fill('FFFFFF'))
assume('Rb', 'Share of the notes recovered then', .6, PCT, "Middle of the 51-70% range of Fitch's RR3 recovery rating, which it gave APLD ComputeCo; unspent money stays in accounts pledged to the notes. Project loans that defaulted while being built have recovered less than the 80% average of all project loans (Moody's, Default and Recovery Rates for Project Finance Bank Loans, 1983-2015)")
sub('Refinancing at maturity')
assume('t10', '10-year Treasury yield', .0502, PCT2, PAR_SRC, F_SRC)
assume('cov', 'Remaining rent a new lender wants for each $1 of interest and repayment', 1.15, MULT, "KBRA's rating case for the investment-grade notes on Oracle's Michigan campus, which are repaid in full from rent, has rent covering debt payments 1.14 times on average (KBRA, 1 May 2026)")
assume('vol', 'Yearly volatility of the yield lenders ask', MARKET['vol'][0], PCT, MARKET['vol'][2], F_SRC)
sub('One bad year (Stress)')
assume('sd', 'Date on which the tenants stop paying', D(2027, 12, 31), DATE, "After TeraWulf's schedule has Google covering $1.8bn of Raylan Finance, so a later date would overstate the loss; before most of the building at Hawesville and Dickens County is delivered")
r += 1
V = {}
HL = [L(2 + i) for i in range(NY)]
def newton(ws, r, label, target, K, T, guess, fmt=PCT2):
    """Yield at which payments K at times T are worth `target`, by seven Newton steps across the row; the last is the answer (column B shows it)."""
    put(ws, f'A{r}', label); prev = guess
    for j in range(7):
        c = L(3 + j)
        f0 = f'SUMPRODUCT({K}*(1+{prev}/2)^(-2*{T}))'; f1 = f'SUMPRODUCT({K}*{T}*(1+{prev}/2)^(-2*{T}-1))'
        put(ws, f'{c}{r}', f'={prev}+({f0}-{target})/{f1}', fmt, color=GREY); prev = f'{c}{r}'
    put(ws, f'B{r}', f'={prev}', fmt, bold=True)
def paydates(mat):
    """Half-yearly payment dates after the valuation date, as Excel's DATE counts them."""
    out = []; i = 0
    while True:
        n = mat.month - 1 - 6 * i; d = D(mat.year + n // 12, n % 12 + 1, 1) + dt.timedelta(days=mat.day - 1)
        if d <= VAL or len(out) == 40: return out[::-1]
        out.append(d); i += 1
for b in [*B, *SAFE]:
    k = b['key']; v = V[k] = {}; amort = b.get('amort', False); ck0, ck1 = b.get('credit', b['early']), b.get('credit', b['behind'])
    band(va, r, f"{b['name']} {b['coupon']:g}% due {b['mat'].year}" + (': investment grade, repaid in full from rent' if amort else ''), F_HDR, WHITE); r += 1
    note(va, r, f"{b['site']}; built by {b['dev']}, leased to {b['tenant']}" + (f", backed by {b['behind']}" if b['behind'] != b['tenant'] else '')); r += 1
    def row(key, label, x, fmt=None, f=None, why='', bold=False):
        global r
        put(va, f'A{r}', label, bold=bold); put(va, f'B{r}', x, fmt, fill=f, bold=bold)
        if why: across(va, r, 3, why, italic=True, color=GREY)
        v[key] = f'$B${r}'; r += 1
    row('size', 'Principal', b['size'], NUM0, why=b['src'][0][1] if b['src'][0][1].startswith('http') else f"{SEC}{b['src'][0][1]}")
    row('c', 'Coupon', b['coupon'] / 100, '0.000%')
    row('mat', 'Maturity', b['mat'], DATE)
    row('acc', 'Interest runs from', b['accr'], DATE)
    row('px', 'Price, % of principal', b['price'], '0.000', why=b.get('pricenote', FUND))
    if b['call']: row('call', 'May be repaid early from', b['call'], DATE, why='at par plus half the coupon, a year later at par plus a quarter, then at par (indenture)' if not b.get('callnote') else f"indenture {b['callnote']}: at par plus half the coupon, a year later at par plus a quarter, then at par")
    row('mw', 'Computing load (MW)', b['mw'], '#,##0.0')
    row('done', 'Fully delivered by', b['done'], DATE, why=b['status'])
    row('end', 'Lease ends', b['lease'], DATE, why=b['leasenote'])
    if b.get('fitx'): row('fitx', 'Cost of the equipment a new tenant must buy ($m per MW)', b['fitx'], '0.0', f=F_KEY, why=b['fitnote'])
    fit = f"({A['fit']}+{v['fitx']})" if b.get('fitx') else A['fit']
    row('dsra', 'Reserve account for debt payments', b['dsra'], NUM0, why='indenture or financial summary; an estimate from the schedule where the contract gives a rule')
    row('i0', f"Yearly chance of failing before delivery: {b['early'] if b['early'] in CREDIT or amort else b['early'] + '-rated bonds'}", f"={INT[ck0]}", PCT2, why=b['behindnote'])
    row('i1', f"Yearly chance of failing after delivery: {b['behind']}", f"={INT[ck1]}", PCT2)
    if amort: row('own', f"Yield of {ck1}'s bonds due in about ten years", f"=Credit!{OWN10[ck1]}", PCT2)
    else: row('own', f"Yield of {b['behind']}'s own bonds", f"=Credit!{OWN[b['behind']]}", PCT2)
    r += 1
    put(va, f'A{r}', 'By calendar year', bold=True)
    for i, c in enumerate(HL): put(va, f'{c}{r}', Y0 + i, '0', bold=True, color=BLACK, align='right')
    Yh = f'$B${r}:${HL[-1]}${r}'; r += 1
    put(va, f'A{r}', 'Cash available for debt payments')
    for i, c in enumerate(HL): put(va, f'{c}{r}', b['cash'].get(Y0 + i, 0), NUM0, fill=F_SRC if Y0 + i in b['cash'] else fill('FFFFFF'))
    CF = f'$B${r}:${HL[-1]}${r}'; CFr = r; r += 1; note(va, r, b['cashnote']); r += 1
    put(va, f'A{r}', 'Scheduled repayments'); NR = b['mat'].year - Y0 + 1          # years in which something is repaid
    if amort: b['repay'] = {y: round(sum(x for d_, x in b['inst'].items() if d_.year == y), 6) for y in range(Y0, b['mat'].year + 1) if any(d_.year == y for d_ in b['inst'])}
    for i, c in enumerate(HL[:NR]):
        x = b['repay'].get(Y0 + i, 0)
        if x == 'rule': put(va, f'{c}{r}', f"=MAX(0,{c}{CFr}/{b['cover']}-{v['c']}*{HL[i - 1]}{r + 2})", NUM)
        else: put(va, f'{c}{r}', x, NUM, fill=F_SRC if Y0 + i in b['repay'] else fill('FFFFFF'))
    RP = f'$B${r}:${HL[NR - 1]}${r}'; RPr = r; r += 1; note(va, r, b['repaynote']); r += 1
    put(va, f'A{r}', 'Owed at the end of the year')
    for i, c in enumerate(HL[:NR]): put(va, f'{c}{r}', (f"={v['size']}" if i == 0 else f'={HL[i - 1]}{r}') + f'-{c}{RPr}', NUM0)
    BL = r; r += 1
    put(va, f'A{r}', 'Cash / interest and repayments')
    for i, c in enumerate(HL[1:5], 1): put(va, f'{c}{r}', f"={c}{CFr}/({v['c']}*({HL[i - 1]}{BL}+{c}{BL})/2+{c}{RPr})", MULT)
    v['dscr28'], v['dscr29'] = f'$D${r}', f'$E${r}'; v['bal27'] = f'$C${BL}'; r += 1
    nyc = HL[b['nyr'] - Y0]
    row('dy', f"Cash in {b['nyr']} / principal", f"={nyc}{CFr}/{v['size']}", PCT, why='What the site earns a year for each dollar lent, in its first full year')
    row('permw', 'Principal per MW ($m)', f"={v['size']}/{v['mw']}", NUM)
    r += 1
    # ---- payment dates
    dates = paydates(b['mat']); n = len(dates)
    C = [L(2 + j) for j in range(n)]; last = C[-1]
    def line(label, f, fmt, first=None, bold=False, cols=None):
        global r
        put(va, f'A{r}', label, bold=bold)
        for j, c in enumerate(cols or C):
            p = C[j - 1] if j else None
            put(va, f'{c}{r}', first if (j == 0 and first is not None) else f(c, p, j), fmt, bold=bold)
        r += 1; return r - 1
    R = {}
    R['d'] = line('By payment date', lambda c, p, j: f"=DATE(YEAR({v['mat']}),MONTH({v['mat']})-{6 * (n - 1 - j)},DAY({v['mat']}))", DATE, bold=True)
    d = R['d']
    R['t'] = line('Years from the valuation date', lambda c, p, j: f"=({c}{d}-{A['val']})/365.25", NUM2); t = R['t']
    R['df'] = line('Treasury discount factor', lambda c, p, j: f'={df(f"{c}{t}")}', FAC)
    mid = lambda c, p: f'(({p}{t}+{c}{t})/2)' if p else f'({c}{t}/2)'
    R['dm'] = line('Treasury discount factor, middle of the period', lambda c, p, j: f'={df(mid(c, p))}', FAC)
    bal, rep = r, r + 1
    line('Owed at the start', lambda c, p, j: f'={p}{bal}-{p}{rep}', NUM, first=f"={v['size']}")
    prevd = lambda p: f'{p}{d}' if p else A['val']
    ix = lambda y_: f'INDEX({RP},{y_}-{Y0 - 1})'
    if amort:
        R['rep'] = r; put(va, f'A{r}', 'Repaid on schedule')
        for c, dd in zip(C, dates): put(va, f'{c}{r}', b['inst'].get(dd, 0), NUM, fill=F_SRC if dd in b['inst'] else fill('FFFFFF'))
        r += 1
    else: R['rep'] = line('Repaid on schedule', lambda c, p, j: f"={ix(f'YEAR({prevd(p)})')}*(MIN({c}{d},DATE(YEAR({prevd(p)})+1,1,1))-{prevd(p)})/365.25+IF(YEAR({c}{d})>YEAR({prevd(p)}),{ix(f'YEAR({c}{d})')}*({c}{d}-DATE(YEAR({c}{d}),1,1))/365.25,0)", NUM)
    R['int'] = line('Interest', lambda c, p, j: f"={c}{bal}*{v['c']}/2", NUM, first=f"=B{bal}*{v['c']}*(B{d}-{v['acc']})/365.25")
    R['end'] = line('Repaid at maturity', lambda c, p, j: f'={c}{bal}-{c}{rep}' if c == last else '=0', NUM)
    R['pay'] = line('Promised payments', lambda c, p, j: f"={c}{rep}+{c}{R['int']}+{c}{R['end']}", NUM, bold=True); total(va, r - 1)
    rg = lambda q: f'$B${R[q]}:${last}${R[q]}'
    K, T = rg('pay'), rg('t'); v['K'], v['T'], v['RP'] = K, T, RP; due = f"{last}{R['end']}"; M = f'{last}{d}'
    # ---- price and yield
    sub('Price and yield')
    row('ai', 'Interest already accrued', f"={v['size']}*{v['c']}*MAX(0,{A['val']}-{v['acc']})/365.25", NUM)
    newton(va, r, 'Yield to maturity at the market price', f"({v['px']}/100*{v['size']}+{v['ai']})", K, T, v['c']); v['ym'] = f'$B${r}'; r += 1
    worst = [v['ym']]
    for i, (when, prem) in enumerate((('the first date', '/2'), ('a year later', '/4'), ('two years later, at par', '*0')) if b['call'] else ()):
        cd = D(b['call'].year + i, b['call'].month, b['call'].day)
        if cd not in dates or cd >= dates[-1]: continue
        j = dates.index(cd); cj = C[j]
        fl = line(f'Payments if repaid early on {when}', lambda c, p, jj: f"={c}{R['pay']}" if jj < j else (f"={c}{R['rep']}+{c}{R['int']}+({c}{bal}-{c}{R['rep']})*(1+{v['c']}{prem})" if jj == j else '=0'), NUM, cols=C[:j + 1])
        newton(va, r, f'Yield if repaid early on {when}', f"({v['px']}/100*{v['size']}+{v['ai']})", f'$B${fl}:${cj}${fl}', f'$B${t}:${cj}${t}', v['c']); worst.append(f'$B${r}'); r += 1
    row('yw', 'Yield to worst', f"=MIN({','.join(worst)})", PCT2, bold=True, why='The lowest of the yields above: what a holder earns if the issuer repays when it suits it best' if b['call'] else 'The same: these notes can be repaid early only at a price that makes holders whole')
    # ---- chances
    sub('Chance that something goes wrong')
    R['pre'] = line('Share of the period before delivery', lambda c, p, j: f"=MAX(0,MIN(1,({v['done']}-{prevd(p)})/({c}{d}-{prevd(p)})))", PCT)
    R['ht'] = line('Yearly chance: tenant and its backer fail', lambda c, p, j: f"={c}{R['pre']}*{v['i0']}+(1-{c}{R['pre']})*{v['i1']}", PCT2)
    R['hb'] = line('Yearly chance: site not delivered', lambda c, p, j: f"={c}{R['pre']}*{A['ib']}", PCT2)
    R['s'] = line('Chance the notes are still paying', lambda c, p, j: f"={(p + str(r) + '*') if p else ''}EXP(-({c}{R['ht']}+{c}{R['hb']})*({c}{t}{'-' + p + str(t) if p else ''}))", PCT, bold=True); s = R['s']
    lost = lambda c, p: f"({p + str(s) if p else '1'}-{c}{s})"
    R['qt'] = line('Chance the tenant fails in the period', lambda c, p, j: f"={lost(c, p)}*{c}{R['ht']}/({c}{R['ht']}+{c}{R['hb']})", PCT2)
    R['qb'] = line('Chance the site is abandoned in the period', lambda c, p, j: f"={lost(c, p)}-{c}{R['qt']}", PCT2)
    # ---- what is left after a tenant failure
    sub('What lenders get back if the tenant fails')
    put(va, f'A{r}', 'Market rent of the site in 2029, a year, after running costs'); put(va, f'B{r}', f"={MKT}*{v['mw']}*12/1000", NUM); mk = f'$B${r}'; r += 1
    yf = lambda x: f"(YEAR({x})+({x}-DATE(YEAR({x}),1,1))/365.25)"       # the date as a year with decimals
    ann = lambda y_, nn: f"((1-((1+{A['g']})/(1+{y_}))^{nn})/({y_}-{A['g']}))"
    pv = lambda x, y_: f"(SUMPRODUCT(({Yh}>YEAR({x}))*{CF}*(1+{y_})^(-({Yh}+0.5-{yf(x)})))+INDEX({CF},YEAR({x})-{Y0 - 1})*(DATE(YEAR({x})+1,1,1)-{x})/365.25)"
    def pvmin(x, scale):
        """Value at date x, at the buyer's yield, of each later year's contract cash or the market rent of that year, whichever is lower."""
        m_ = f"({mk}*{scale}*(1+{A['g']})^({Yh}-2029))"; m0 = f"({mk}*{scale}*(1+{A['g']})^(YEAR({x})-2029))"
        return f"(SUMPRODUCT(({Yh}>YEAR({x}))*(({CF}<{m_})*{CF}+({CF}>={m_})*{m_})*(1+{A['k']})^(-({Yh}+0.5-{yf(x)})))+MIN(INDEX({CF},YEAR({x})-{Y0 - 1}),{m0})*(DATE(YEAR({x})+1,1,1)-{x})/365.25)"
    def after(title, cols, x, owed):
        """The rows from a tenant failure on date x(c) to the share of the debt owed(c) that is recovered."""
        global r
        if title: sub(title)
        W = {}
        def ln(key, label, f, fmt):
            global r
            put(va, f'A{r}', label)
            for c in cols: put(va, f'{c}{r}', '=' + f(c), fmt)
            W[key] = r; r += 1
        ln('wait', 'Years until the site is finished', lambda c: f"MAX(0,({v['done']}-{x(c)})/365.25)", NUM2)
        ln('yl', 'Years of lease left', lambda c: f"MAX(0,({v['end']}-{x(c)})/365.25)", NUM2)
        ln('cy', f"Contract cash a year, in {b['nyr']} if the failure comes sooner", lambda c: f"INDEX({CF},MAX(YEAR({x(c)}),{b['nyr']})-{Y0 - 1})", NUM0)
        ln('mk', 'Market rent of the site a year', lambda c: f"{mk}*(1+{A['g']})^({yf(x(c))}-2029.5)", NUM0)
        late = lambda c, mo: f"(1+{A['k']})^(-{A[mo]}/12-{c}{W['wait']})"
        ln('vKN', 'Site value: kept, ordinary market', lambda c: f"{pvmin(x(c), '1')}*{late(c, 'dA')}", NUM0)
        ln('vKG', 'Site value: kept, glut', lambda c: f"{pvmin(x(c), A['cut'])}*{late(c, 'dA')}", NUM0)
        ln('vRN', 'Site value: re-let, ordinary market', lambda c: f"{c}{W['mk']}*{ann(A['k'], A['new'])}*{late(c, 'dB')}-{fit}*{v['mw']}", NUM0)
        ln('vRG', 'Site value: re-let, glut', lambda c: f"{c}{W['mk']}*{A['cut']}*{ann(A['k'], A['new'])}*{late(c, 'dC')}-{fit}*{v['mw']}", NUM0)
        claim = lambda c, sc: f"{A['RUc']}*MIN(3,MAX(1,{A['capS']}*{c}{W['yl']}))*MAX(0,{c}{W['cy']}-{c}{W['mk']}*{sc})*({c}{W['yl']}>0)"
        ln('cN', 'Claim paid for a rejected lease: ordinary market', lambda c: claim(c, '1'), NUM0)
        ln('cG', 'Claim paid for a rejected lease: glut', lambda c: claim(c, A['cut']), NUM0)
        part = lambda c, q, cl: f"MAX(0,MIN(1,({c}{W[q]}*(1-{A['cost']})+{(c + str(W[cl])) if cl else '0'}+{v['dsra']})/{owed(c)}))"
        ln('harsh', 'Recovered if re-let in a glut, share of what is owed', lambda c: part(c, 'vRG', 'cG'), PCT)
        put(va, f'A{r}', 'Recovered, share of what is owed', bold=True)
        for c in cols: put(va, f'{c}{r}', f"={A['wA']}*(1-{A['pg']})*{part(c, 'vKN', None)}+{A['wA']}*{A['pg']}*{part(c, 'vKG', None)}+(1-{A['wA']})*(1-{A['pg']})*{part(c, 'vRN', 'cN')}+(1-{A['wA']})*{A['pg']}*{part(c, 'vRG', 'cG')}", PCT, bold=True)
        total(va, r); W['rec'] = r; r += 1
        return W
    W = after(None, C, lambda c: f'{c}{d}', lambda c: f'{c}{bal}')
    R['rec'] = W['rec']
    # ---- refinancing
    if not amort:
        sub('Refinancing at maturity')
        row('due', 'Owed at maturity', f'={due}', NUM0)
        row('tm', 'Years to maturity', f'={last}{t}', NUM2)
        row('left', 'Years of lease left at maturity', f"=({v['end']}-{M})/365.25", NUM, why='Rent after the lease ends is not counted')
        row('cover', 'Value of the remaining rent at the yield of the notes today / what is owed', f"={pv(M, v['ym'])}/{v['due']}", MULT)
        put(va, f'A{r}', 'Yield above which a new lender would not repay the notes in full'); prev = v['ym']
        cap = lambda y_: f"({pv(M, y_)}/{A['cov']}-{v['due']})"
        for j in range(8):
            c = L(3 + j)
            put(va, f'{c}{r}', f'=MAX(0.01,MIN(1,{prev}-0.0001*{cap(prev)}/({cap(f"({prev}+0.0001)")}-{cap(prev)})))', PCT2, color=GREY); prev = f'{c}{r}'
        put(va, f'B{r}', f'={prev}', PCT2, bold=True); v['be'] = f'$B${r}'; r += 1
        note(va, r, f"The yield at which the remaining rent, discounted and divided by the cover a new lender wants, is worth just what is owed; found by Newton's method across the row"); r += 1
        row('pf', 'Chance that lenders then ask more than that', f"=1-NORMSDIST(LN({v['be']}/{v['ym']})/({A['vol']}*SQRT({v['tm']})))", PCT, bold=True, why='The yield lenders ask at maturity is taken as lognormal around the yield of the notes today (Black, Journal of Financial Economics, 1976, for the lognormal form)')
        row('ext', 'Years to repay from rent instead, at the coupon', f"=-LN(1-MIN(0.99,{v['due']}*{v['c']}/INDEX({CF},YEAR({M})-{Y0 - 2})))/LN(1+{v['c']})", NUM, why='If no new lender is found, holders are repaid from the rent as it comes in, as long as the tenant pays')
    # ---- value
    sub('Value')
    DF, DM, SV, QT, QB, RC = (rg(q) for q in ('df', 'dm', 's', 'qt', 'qb', 'rec')); BA = f'$B${bal}:${last}${bal}'
    row('safe', 'Promised payments at Treasury yields', f'=SUMPRODUCT({K}*{DF})', NUM)
    row('exp', 'Promised payments, each times the chance it is made', f'=SUMPRODUCT({K}*{DF}*{SV})', NUM)
    row('rt', 'Recovered after a tenant failure', f'=SUMPRODUCT({QT}*{DM}*{RC}*{BA})', NUM)
    row('rb', 'Recovered after an undelivered site', f"=SUMPRODUCT({QB}*{DM}*{BA})*{A['Rb']}", NUM)
    if amort: row('rf', 'Less: cost of waiting if the notes cannot be refinanced', 0, NUM, f=fill('FFFFFF'), why='Nothing is left to refinance: the installments repay the notes in full by maturity')
    else:
        row('rf', 'Less: cost of waiting if the notes cannot be refinanced', f"={v['pf']}*{last}{s}*{last}{R['df']}*{v['due']}*{v['ext']}/2*MAX(0,{v['i1']}*(1-{last}{R['rec']})-({v['c']}-{A['t10']}))", NUM,
            why='Chance of no refinancing x half the debt for the years of waiting x the yearly loss expected from the tenant beyond what the coupon pays over Treasuries. Nil where the coupon already covers that loss')
    row('value', 'Value, % of principal', f"=({v['exp']}+{v['rt']}+{v['rb']}-{v['rf']}-{v['ai']})/{v['size']}*100", '0.0', bold=True); total(va, r - 1)
    row('lt', 'Expected loss: tenant', f'=SUMPRODUCT({QT}*{DM}*(1-{RC})*{BA})', NUM)
    row('lb', 'Expected loss: undelivered site', f"=SUMPRODUCT({QB}*{DM}*{BA})*(1-{A['Rb']})", NUM)
    sub('What the yield pays for')
    newton(va, r, 'Yield at the value above', f"({v['value']}/100*{v['size']}+{v['ai']})", K, T, v['c']); v['yv'] = f'$B${r}'; r += 1
    newton(va, r, 'Yield if every payment were certain', v['safe'], K, T, v['c']); v['ys'] = f'$B${r}'; r += 1
    tot = f"({v['lt']}+{v['lb']}+{v['rf']})"
    row('pt', 'Pay for tenant risk', f"=({v['yv']}-{v['ys']})*{v['lt']}/{tot}", PCT2, why='The gap between the last two yields, split in proportion to the expected losses')
    row('pb', 'Pay for building risk', f"=({v['yv']}-{v['ys']})*{v['lb']}/{tot}", PCT2)
    row('pr', 'Pay for refinancing risk', f"=({v['yv']}-{v['ys']})*{v['rf']}/{tot}", PCT2)
    row('px_', 'Pay these risks do not explain', f"={v['ym']}-{v['yv']}", PCT2, bold=True); total(va, r - 1)
    row('Rstar', 'Recovery after a tenant failure at which value equals price', f"=({v['px']}/100*{v['size']}+{v['ai']}-{v['exp']}-{v['rb']}+{v['rf']})/SUMPRODUCT({QT}*{DM}*{BA})", PCT, why='Negative or tiny where the backer is so strong that no recovery explains the price')
    row('pstar', 'Extra chance of losing 40% at once at which value equals price', f"=({v['value']}-{v['px']})/({v['value']}-100*{A['Rb']})", PCT)
    row('fail', 'Chance the tenant fails or the site is not delivered before maturity', f'=1-{last}{s}', PCT)
    row('Rmean', 'Recovery after a tenant failure in the model, first period', f"=B{R['rec']}", PCT)
    # ---- the bad year
    S = after('If the tenant stopped paying on the stress date', ['B'], lambda c: A['sd'], lambda c: v['bal27'])
    v['sHarsh'], v['sMix'] = f"$B${S['harsh']}", f"$B${S['rec']}"
    v['ew'], v['eg'], v['ek'] = (f"$B${S[q]}" for q in ('vRN', 'vRG', 'vKN')); v['ekg'] = f"$B${S['vKG']}"; v['cN'], v['cG'] = f"$B${S['cN']}", f"$B${S['cG']}"
    r += 1
vr = lambda k, q: 'Valuation!' + V[k][q]

# ------------------------------------------------------------------ Stress
AI_NATIVE = ('CoreWeave', 'Fluidstack', 'Anthropic'); SD = D(2027, 12, 31)
st, r = sheet('Stress', 'If the tenants stopped paying', 'What each set of notes would lose if its tenant failed on the stress date set on Valuation', ['src', 'key', 'link'], [34, 20, 13, 14, 14, 11, 13, 12, 13, 60], BLUE)
band(st, r, 'One bad year: CoreWeave, Fluidstack and Anthropic all stop paying on 31 December 2027'); r += 1
note(st, r, "Amazon, Meta, Oracle and Google keep their promises. Google pays where its backing has begun: at the three sites let to Fluidstack, all due early in 2027. At Raylan Finance its backing starts building by building and the first is due at the end of 2027, so none is counted. Two outcomes are shown: every site re-let in a glut, and the mix of outcomes the valuation uses"); r += 1
heads(st, r, ['Notes', 'Company behind the rent', 'Owed ($m)', 'Recovered if its tenant failed: re-let in a glut', 'Recovered if its tenant failed: mix of outcomes', 'In the bad year', 'Loss: re-let in a glut ($m)', 'Loss, % of principal', 'Loss: mix of outcomes ($m)'], text='B'); r += 1; s0 = r
S_ = {}
for b in B:
    k = b['key']; hit = b['tenant'] in AI_NATIVE and not (b['behind'] == 'Google' and b['done'] <= SD)
    put(st, f'A{r}', b['name']); put(st, f'B{r}', b['behind'])
    put(st, f'C{r}', f"={vr(k, 'bal27')}", NUM0); put(st, f'D{r}', f"={vr(k, 'sHarsh')}", PCT); put(st, f'E{r}', f"={vr(k, 'sMix')}", PCT)
    put(st, f'F{r}', 1 if hit else 0, '0', fill=F_KEY); put(st, f'G{r}', f'=F{r}*C{r}*(1-D{r})', NUM0); put(st, f'H{r}', f"=G{r}/{b['size']}", PCT); put(st, f'I{r}', f'=F{r}*C{r}*(1-E{r})', NUM0)
    if b['tenant'] != b['behind'] and not hit: put(st, f'J{r}', f"{b['behind']} pays in place of {b['tenant']}", italic=True, color=GREY)
    S_[k] = r; r += 1
s1 = r - 1
put(st, f'A{r}', 'All thirteen', bold=True)
for c in 'CGI': put(st, f'{c}{r}', f'=SUM({c}{s0}:{c}{s1})', NUM0, bold=True)
put(st, f'H{r}', f'=G{r}/C{r}', PCT, bold=True); total(st, r); ST = r; r += 2
band(st, r, 'One company at a time: what its failure would cost on the same date'); r += 1
note(st, r, 'Each line fails one company together with any tenant it backs, and leaves the others paying'); r += 1
heads(st, r, ['Company behind the rent', 'Sets of notes', 'Principal ($m)', 'Share of the thirteen', 'Loss: re-let in a glut ($m)', 'Loss: mix of outcomes ($m)']); r += 1; b0 = r
BEH = {}
for co in ('Google', 'CoreWeave', 'Meta', 'Amazon', 'Oracle'):
    ks = [b for b in B if b['behind'] == co]; pick = f'($B${s0}:$B${s1}="{co}")'
    put(st, f'A{r}', co); put(st, f'B{r}', len(ks), '0', color=BLACK); put(st, f'C{r}', '=' + '+'.join(str(b['size']) for b in ks), NUM0, fill=F_SRC); put(st, f'D{r}', f'=C{r}/SUM(C${b0}:C${b0 + 4})', PCT)
    put(st, f'E{r}', f'=SUMPRODUCT({pick}*$C${s0}:$C${s1}*(1-$D${s0}:$D${s1}))', NUM0); put(st, f'F{r}', f'=SUMPRODUCT({pick}*$C${s0}:$C${s1}*(1-$E${s0}:$E${s1}))', NUM0); BEH[co] = r; r += 1
r += 1
band(st, r, 'When the money falls due'); r += 1
heads(st, r, ['Half-year', 'Sets of notes', 'Due at maturity ($m)']); r += 1; w0 = r
for lab, a_, z_ in (('Second half of 2030', D(2030, 7, 1), D(2030, 12, 31)), ('First half of 2031', D(2031, 1, 1), D(2031, 6, 30)), ('Second half of 2031', D(2031, 7, 1), D(2031, 12, 31))):
    ks = [b['key'] for b in B if a_ <= b['mat'] <= z_]
    put(st, f'A{r}', lab); put(st, f'B{r}', len(ks), '0', color=BLACK); put(st, f'C{r}', '=' + '+'.join(vr(k, 'due') for k in ks), NUM0); r += 1
put(st, f'A{r}', 'Total', bold=True); put(st, f'C{r}', f'=SUM(C{w0}:C{r - 1})', NUM0, bold=True); total(st, r)

# ------------------------------------------------------------------ Market: the wider picture
mk_, r = sheet('Market', 'The market around the thirteen notes', 'Who else has borrowed to build AI data centers, what the companies behind the rent owe, and how prices have moved. Money in $m', ['src', 'link'], [50, 14, 14, 14, 14, 14, 14, 62], MID)
band(mk_, r, 'Debt raised for AI data centers'); r += 1
heads(mk_, r, ['', 'Amount ($m)', '', '', '', '', '', 'Source'], text='H'); r += 1
MK = {}
for key in ('fed', 'dcbonds', 'dcjunk'):
    x, lab, src = MARKET[key]; put(mk_, f'A{r}', lab, wrap=True); put(mk_, f'B{r}', x, NUM0); put(mk_, f'H{r}', src, italic=True, color=GREY, wrap=True); MK[key] = f'Market!$B${r}'; r += 1
put(mk_, f'A{r}', 'The thirteen notes valued here'); put(mk_, f'B{r}', '=' + '+'.join(vr(b['key'], 'size') for b in B), NUM0); MK['valued'] = f'Market!$B${r}'; r += 1
put(mk_, f'A{r}', 'Six more notes of the same kind, priced but not valued'); put(mk_, f'B{r}', '=' + '+'.join(str(a['size']) for a in ALSO), NUM0, fill=F_SRC); put(mk_, f'H{r}', 'Credit; press releases of the issuers and their lawyers', italic=True, color=GREY, wrap=True); MK['also'] = f'Market!$B${r}'; r += 2
band(mk_, r, 'Investment-grade bonds on single leased campuses: the same promise, repaid in full from rent'); r += 1
heads(mk_, r, ['Issuer', 'Principal ($m)', 'Coupon', 'Final maturity', 'Priced', 'Spread at issue (basis points)', 'Price in mid-December 2026', 'Tenant; rating'], text='EH'); r += 1; g0 = r
for x in IG:
    put(mk_, f'A{r}', x['name']); put(mk_, f'B{r}', x['size'], NUM0); put(mk_, f'C{r}', x['coupon'] / 100, '0.000%'); put(mk_, f'D{r}', x['due'], '0', color=BLACK); put(mk_, f'E{r}', x['priced'], align='right')
    if x['spread']: put(mk_, f'F{r}', x['spread'], '0')
    put(mk_, f'G{r}', x['price'], '0.0')
    put(mk_, f'H{r}', f"{x['tenant']}; {x['rating']}", italic=True, color=GREY, wrap=True); r += 1
put(mk_, f'A{r}', 'Total', bold=True); put(mk_, f'B{r}', f'=SUM(B{g0}:B{r - 1})', NUM0, bold=True); total(mk_, r); MK['ig'] = f'Market!$B${r}'; r += 1
note(mk_, r, IG_SRC + '. Prices: ' + CHART); r += 2
band(mk_, r, 'What the companies behind the rent owe'); r += 1
heads(mk_, r, ['Company', 'Debt', 'Leases on the balance sheet', 'Leases signed but not yet started', 'Cash from operations', 'Capital expenditure', 'Months of cash flow shown', 'Source and notes'], text='H'); r += 1; o0 = r
for co, x in BACKERS.items():
    put(mk_, f'A{r}', f"{co}, {x['at']}"); put(mk_, f'B{r}', x['debt'], NUM0)
    for c, q in zip('CDEF', ('leases', 'leases_signed', 'cfo', 'capex')):
        if x[q] is not None: put(mk_, f'{c}{r}', x[q], NUM0)
    if x.get('months'): put(mk_, f'G{r}', x['months'], '0', color=BLACK)
    put(mk_, f'H{r}', f"{x['src']}. {x['note']}", italic=True, color=GREY, wrap=True); r += 1
put(mk_, f'A{r}', 'Total', bold=True); put(mk_, f'B{r}', f'=SUM(B{o0}:B{r - 1})', NUM0, bold=True); put(mk_, f'D{r}', f'=SUM(D{o0}:D{r - 1})', NUM0, bold=True); total(mk_, r); MK['signed'] = f'Market!$D${r}'; r += 1
x, lab, src = MARKET['anthropic']; put(mk_, f'A{r}', lab, wrap=True); put(mk_, f'D{r}', x, NUM0); put(mk_, f'H{r}', src, italic=True, color=GREY, wrap=True); r += 2
band(mk_, r, 'The developers'); r += 1
heads(mk_, r, ['Company', 'Debt of the group', 'Cash', 'Equity', '', '', '', 'Notes'], text='H'); r += 1
for co, x in DEVELOPERS.items():
    put(mk_, f'A{r}', f"{co}, {x['at']}"); put(mk_, f'B{r}', x['debt'], NUM0); put(mk_, f'C{r}', x['cash'], NUM0)
    if x['equity'] is not None: put(mk_, f'D{r}', x['equity'], NUM0)
    put(mk_, f'H{r}', ('Balance sheet in its latest quarterly or annual report. ' + x['note']).strip(), italic=True, color=GREY, wrap=True); r += 1
r += 1
band(mk_, r, 'How the market has moved'); r += 1
heads(mk_, r, ['', 'Earlier', 'When', 'Later', 'When', 'Latest', 'When', 'Source'], text='CEGH'); r += 1
for key in ('basket', 'hy', 'cds'):
    *pts_, lab, src = MARKET[key]; put(mk_, f'A{r}', lab, wrap=True)
    for (x, when), (c1, c2) in zip(pts_, (('B', 'C'), ('D', 'E'), ('F', 'G'))): put(mk_, f'{c1}{r}', x, '0'); put(mk_, f'{c2}{r}', when, align='right', wrap=True)
    put(mk_, f'H{r}', src, italic=True, color=GREY, wrap=True); r += 1

# ------------------------------------------------------------------ Bonds
bo, r = sheet('Bonds', 'The thirteen notes: terms and sources', "Senior secured notes sold to institutions, each repaid only from one developer's site or sites and their rent", ['src'], [28, 24, 16, 20, 10, 10, 10, 9, 12, 11, 9, 12, 22, 55, 55], MID)
heads(bo, r, ['Notes', 'Site', 'Developer', 'Tenant; backer', 'Load (MW)', 'Principal ($m)', 'Coupon', 'Issue price', 'Matures', 'Priced', 'Spread at issue (basis points)', 'May be repaid early from', 'Rating', 'Where the site stands', 'Who stands behind the rent'], text='BCDJMNO'); r += 1
for b in B:
    put(bo, f'A{r}', b['name'], bold=True, wrap=True); put(bo, f'B{r}', b['site'], wrap=True); put(bo, f'C{r}', b['dev'], wrap=True)
    put(bo, f'D{r}', b['tenant'] + (f"; {b['behind']}" if b['behind'] != b['tenant'] else ''), wrap=True); put(bo, f'E{r}', b['mw'], '#,##0.0'); put(bo, f'F{r}', b['size'], NUM0); put(bo, f'G{r}', b['coupon'] / 100, '0.000%')
    put(bo, f'H{r}', b['issue'], '0.000'); put(bo, f'I{r}', b['mat'], DATE); put(bo, f'J{r}', b['priced'])
    if b['ispread']: put(bo, f'K{r}', b['ispread'], '0')
    put(bo, f'L{r}', b['call'], DATE); put(bo, f'M{r}', b['rating'] or 'not found', wrap=True); put(bo, f'N{r}', b['status'], wrap=True); put(bo, f'O{r}', b['behindnote'], wrap=True); r += 1
note(bo, r, f"Spread at issue: yield at the issue price less the 5-year Treasury yield on the pricing date ({AMC}; APLD ComputeCo 4 by the same arithmetic). Ratings are those found in press reports and are not used in the valuation"); r += 2
band(bo, r, 'Priced but not valued'); r += 1
heads(bo, r, ['Notes', 'Developer', '', 'Tenant; backer', 'Load (MW)', 'Principal ($m)', 'Coupon', 'Price', 'Matures', '', '', '', '', 'What is known', 'Source'], text='BCDNO'); r += 1
for a in ALSO:
    put(bo, f'A{r}', a['name'], bold=True, wrap=True); put(bo, f'B{r}', a['dev'], wrap=True); put(bo, f'D{r}', a['tenant'] + (f"; {a['behind']}" if a['behind'] not in (None, a['tenant']) else ''), wrap=True)
    if a['mw']: put(bo, f'E{r}', a['mw'], '#,##0.0')
    put(bo, f'F{r}', a['size'], NUM0); put(bo, f'G{r}', a['coupon'] / 100, '0.000%'); put(bo, f'H{r}', a['price'], '0.000'); put(bo, f'I{r}', a['mat'], DATE); put(bo, f'N{r}', a['note'], wrap=True); put(bo, f'O{r}', a['src'] + '; price: ' + FUND, wrap=True); r += 1
r += 1; band(bo, r, 'Two investment-grade bonds valued for comparison'); r += 1
heads(bo, r, ['Notes', 'Site', 'Developer', 'Tenant; backer', 'Load (MW)', 'Principal ($m)', 'Coupon', 'Issue price', 'Matures', 'Priced', 'Spread at issue (basis points)', '', 'Rating', 'Where the site stands', 'Who stands behind the rent'], text='BCDJMNO'); r += 1
for b in SAFE:
    put(bo, f'A{r}', b['name'], bold=True, wrap=True); put(bo, f'B{r}', b['site'], wrap=True); put(bo, f'C{r}', b['dev'], wrap=True)
    put(bo, f'D{r}', b['tenant'] + (f"; {b['behind']}" if b['behind'] != b['tenant'] else ''), wrap=True); put(bo, f'E{r}', b['mw'], '#,##0.0'); put(bo, f'F{r}', b['size'], NUM0); put(bo, f'G{r}', b['coupon'] / 100, '0.000%')
    put(bo, f'H{r}', b['issue'], '0.000'); put(bo, f'I{r}', b['mat'], DATE); put(bo, f'J{r}', b['priced']); put(bo, f'K{r}', b['ispread'], '0'); put(bo, f'M{r}', b['rating'], wrap=True); put(bo, f'N{r}', b['status'], wrap=True); put(bo, f'O{r}', b['behindnote'], wrap=True); r += 1
note(bo, r, 'Spread at issue: coupon less the 10-year Treasury yield on the pricing date. These notes can be repaid early only at a price that makes holders whole'); r += 1
r += 1; band(bo, r, 'Documents, on the website of the US Securities and Exchange Commission'); r += 1
for b in [*B, *SAFE]:
    for i, (n, p) in enumerate(b['src']):
        u = p if p.startswith('http') else SEC + p
        put(bo, f'A{r}', b['name'] if i == 0 else None); put(bo, f'B{r}', n); across(bo, r, 3, u, color=LINK); bo[f'C{r}'].hyperlink = u; bo[f'C{r}'].font = font(LINK); r += 1

# ------------------------------------------------------------------ Results
re_, r = sheet('Results', 'Results', 'What each set of notes pays, and what that pay is for. Yields are a year, to maturity, with scheduled repayments', ['src', 'link'], [38, 10, 9, 9, 9, 10, 9, 9, 11, 10, 11, 9, 11, 11, 12, 11, 10, 10, 10], NAVY)
heads(re_, r, ['Notes (company behind the rent)', 'Principal ($m)', 'Price', 'Yield', 'Yield to worst', 'Treasury yield', 'Tenant risk', 'Building risk', 'Refinancing risk', 'Not explained', "Yield of the backer's own bonds", 'Notes less backer',
               'Chance of a failure before maturity', 'Recovered if the tenant fails', 'Chance of no full refinancing', 'Loss in the bad year', 'Principal per MW ($m)', 'Cash / principal', 'Spread at issue (basis points)']); r += 1; e0 = r
RS = {}
order = sorted(B, key=lambda b: ('CoreWeave Google Oracle Meta Amazon'.split().index(b['behind']), b['name']))
COLS = dict(D='ym', E='yw', F='ys', G='pt', H='pb', I='pr', J='px_')
for b in order:
    k = b['key']; put(re_, f'A{r}', f"{b['name']} ({b['behind']})")
    put(re_, f'B{r}', f"={vr(k, 'size')}", NUM0); put(re_, f'C{r}', b['price'], '0.0')
    for c, q in COLS.items(): put(re_, f'{c}{r}', f'={vr(k, q)}', PCT2, bold=c in 'DJ')
    put(re_, f'K{r}', f"={vr(k, 'own')}", PCT2); put(re_, f'L{r}', f'=D{r}-K{r}', '+0.00%;-0.00%;0.00%'); put(re_, f'M{r}', f"={vr(k, 'fail')}", PCT); put(re_, f'N{r}', f"={vr(k, 'Rmean')}", PCT); put(re_, f'O{r}', f"={vr(k, 'pf')}", PCT)
    put(re_, f'P{r}', f'=Stress!H{S_[k]}', PCT); put(re_, f'Q{r}', f"={vr(k, 'permw')}", NUM); put(re_, f'R{r}', f"={vr(k, 'dy')}", PCT)
    if b['ispread']: put(re_, f'S{r}', b['ispread'], '0')
    RS[k] = r; r += 1
e1 = r - 1
put(re_, f'A{r}', 'Mean, weighted by principal', bold=True); total(re_, r); put(re_, f'B{r}', f'=SUM(B{e0}:B{e1})', NUM0, bold=True)
for c in 'DEFGHIJ': put(re_, f'{c}{r}', f'=SUMPRODUCT({c}{e0}:{c}{e1},$B${e0}:$B${e1})/$B${r}', PCT2, bold=True)
RW = r; r += 1
put(re_, f'A{r}', 'Mean of the thirteen', bold=True)
for c in 'DEFGHIJ': put(re_, f'{c}{r}', f'=AVERAGE({c}{e0}:{c}{e1})', PCT2, bold=True)
RM = r; r += 2
put(re_, f'A{r}', 'Years of building left', bold=True); r += 1
note(re_, r, 'A cross-check on building risk: the part of each yield that is not explained, set against the years until the site is fully delivered'); r += 1
heads(re_, r, ['Notes', 'Years left', 'Not explained']); r += 1; x0 = r
for b in order:
    put(re_, f'A{r}', b['name']); put(re_, f'B{r}', f"=MAX(0,({vr(b['key'], 'done')}-Valuation!{A['val']})/365.25)", NUM2); put(re_, f'C{r}', f"=J{RS[b['key']]}", PCT2); r += 1
x1 = r - 1
put(re_, f'A{r}', 'Not explained for a finished site (intercept)'); put(re_, f'C{r}', f'=INTERCEPT(C{x0}:C{x1},B{x0}:B{x1})', PCT2); XI = r; r += 1
put(re_, f'A{r}', 'More for each year of building left (slope)'); put(re_, f'C{r}', f'=SLOPE(C{x0}:C{x1},B{x0}:B{x1})', PCT2); XS = r; r += 1
put(re_, f'A{r}', 'Share of the differences this explains (R squared)'); put(re_, f'C{r}', f'=RSQ(C{x0}:C{x1},B{x0}:B{x1})', PCT); XR = r; r += 2
for q in (('Yield', 'the return a year to maturity at the price of 21 December 2026, which leaves accrued interest out; yield to worst is the lowest return if the issuer repays early when it suits it'),
          ('Treasury yield', 'what the same payments would yield if they were certain: the part of the yield that pays for time and not for risk'),
          ('Tenant, building and refinancing risk', 'the extra yield that pays fairly for each risk, given what the bonds of the companies behind the rent already charge for their failure. They add up, with the Treasury yield and the part not explained, to the yield'),
          ('Not explained', 'the rest of the yield: pay for what the model leaves out, or for risks lenders judge larger than it does'),
          ('Chance of a failure before maturity', 'that the tenant and its backer fail, or the site is not delivered, as bond prices imply it (higher than past failure rates)'),
          ('Chance of no full refinancing', 'that lenders at maturity ask a yield at which the remaining rent could not repay a new loan in full. Holders then wait to be repaid from rent; they lose only if the tenant also fails'),
          ('Loss in the bad year', 'CoreWeave, Fluidstack and Anthropic all stop paying on 31 December 2027 and every site is re-let in a glut (Stress)')):
    put(re_, f'A{r}', q[0], wrap=True); across(re_, r, 2, q[1], italic=True, color=GREY); r += 1
r += 1
band(re_, r, 'Two investment-grade bonds repaid in full from rent, valued the same way'); r += 1
heads(re_, r, ['Notes (company behind the rent)', 'Principal ($m)', 'Price', 'Yield', '', 'Treasury yield', 'Tenant risk', 'Building risk', '', 'Not explained', "Yield of the backer's bonds due in about ten years", 'Notes less backer', 'Chance of a failure before maturity', 'Recovered if the tenant fails', '', '', 'Principal per MW ($m)', 'Cash / principal', 'Spread at issue (basis points)']); r += 1
SR = {}
for b in SAFE:
    k = b['key']; put(re_, f'A{r}', f"{b['name']} ({b['behind']})", wrap=True); put(re_, f'B{r}', f"={vr(k, 'size')}", NUM0); put(re_, f'C{r}', b['price'], '0.0')
    for c, q in dict(D='ym', F='ys', G='pt', H='pb', J='px_').items(): put(re_, f'{c}{r}', f'={vr(k, q)}', PCT2, bold=c in 'DJ')
    put(re_, f'K{r}', f"={vr(k, 'own')}", PCT2); put(re_, f'L{r}', f'=D{r}-K{r}', '+0.00%;-0.00%;0.00%'); put(re_, f'M{r}', f"={vr(k, 'fail')}", PCT); put(re_, f'N{r}', f"={vr(k, 'Rmean')}", PCT)
    put(re_, f'Q{r}', f"={vr(k, 'permw')}", NUM); put(re_, f'R{r}', f"={vr(k, 'dy')}", PCT); put(re_, f'S{r}', b['ispread'], '0'); SR[k] = r; r += 1
note(re_, r, 'Prices are ' + CHART + ". Their chance of a failure runs over 16 years, not five. The tenant of Beacon Point is not named and is given Meta's chance of failing"); r += 2
band(re_, r, 'Four more investment-grade bonds on single campuses, priced but not valued'); r += 1
heads(re_, r, ['Notes (tenant)', 'Principal ($m)', 'Price', 'Yield', '', 'Spread over Treasuries', '', '', '', '', "Yield of the tenant's bonds due in about ten years", 'Notes less tenant']); r += 1
GR = {}
for x in IGP:
    q = IGROW[x['name']]; put(re_, f'A{r}', f"{x['name']} ({x['tenant']})", wrap=True); put(re_, f'B{r}', x['size'], NUM0); put(re_, f'C{r}', x['price'], '0.0')
    put(re_, f'D{r}', f'=Credit!F{q}', PCT2, bold=True); put(re_, f'F{r}', f'=Credit!G{q}', PCT2); put(re_, f'K{r}', f'=Credit!H{q}', PCT2); put(re_, f'L{r}', f'=Credit!I{q}', '+0.00%;-0.00%;0.00%'); GR[x['name']] = r; r += 1
note(re_, r, 'Their repayment schedules are not public, so these yields rest on the level payments assumed on Credit'); r += 2
band(re_, r, 'Six more notes of the same kind, priced but not valued'); r += 1
heads(re_, r, ['Notes (tenant)', 'Principal ($m)', 'Price', 'Yield', '', 'Spread over Treasuries', '', '', '', '', "Yield of the backer's own bonds", 'Notes less backer', '', '', '', '', 'Principal per MW ($m)']); r += 1
AR = {}
for a in ALSO:
    q = ALSOROW[a['name']]; put(re_, f'A{r}', f"{a['name']} ({a['tenant']})"); put(re_, f'B{r}', a['size'], NUM0); put(re_, f'C{r}', a['price'], '0.0')
    put(re_, f'D{r}', f'=Credit!F{q}', PCT2, bold=True); put(re_, f'F{r}', f'=Credit!G{q}', PCT2)
    if a['behind']: put(re_, f'K{r}', f'=Credit!H{q}', PCT2); put(re_, f'L{r}', f'=Credit!I{q}', '+0.00%;-0.00%;0.00%')
    if a['mw']: put(re_, f'Q{r}', f"={a['size']}/{a['mw']}", NUM, fill=F_SRC)
    AR[a['name']] = r; r += 1

# ------------------------------------------------------------------ Checks
ck, r = sheet('Checks', 'Checks', 'Each line tests one thing; OK means it holds', ['src', 'link'], [80, 14, 14, 12, 12], PALE)
heads(ck, r, ['Test', 'Figure', 'Should be', 'Allowed gap', 'Result']); r += 1; c0 = r
def chk(label, a, z, tol, fmt=NUM2):
    global r
    put(ck, f'A{r}', label, wrap=True); put(ck, f'B{r}', a, fmt); put(ck, f'C{r}', z, fmt); put(ck, f'D{r}', tol, '0.000000', color=BLACK); put(ck, f'E{r}', f'=IF(ABS(B{r}-C{r})<=D{r},"OK","CHECK")', align='right'); r += 1
for b in B:
    k = b['key']; chk(f"{b['name']}: the parts of the yield add up to the yield", f"={vr(k, 'ys')}+{vr(k, 'pt')}+{vr(k, 'pb')}+{vr(k, 'pr')}+{vr(k, 'px_')}", f"={vr(k, 'ym')}", 1e-6, '0.0000%')
for b in B:
    k = b['key']; chk(f"{b['name']}: losses and value add up to the certain value", f"=({vr(k, 'value')}*{b['size']}/100+{vr(k, 'ai')})/{vr(k, 'safe')}+0", f"=({vr(k, 'exp')}+{vr(k, 'rt')}+{vr(k, 'rb')}-{vr(k, 'rf')})/{vr(k, 'safe')}", 1e-9, '0.0000')
for b in B:
    k = b['key']; chk(f"{b['name']}: the price is recovered from the yield to maturity", f"=SUMPRODUCT({'Valuation!' + V[k]['K']}*(1+{vr(k, 'ym')}/2)^(-2*{'Valuation!' + V[k]['T']}))/{b['size']}*100-{vr(k, 'ai')}/{b['size']}*100", b['price'], 1e-4, '0.000')
for b in SAFE:
    k = b['key']
    chk(f"{b['name']}: the parts of the yield add up to the yield", f"={vr(k, 'ys')}+{vr(k, 'pt')}+{vr(k, 'pb')}+{vr(k, 'pr')}+{vr(k, 'px_')}", f"={vr(k, 'ym')}", 1e-6, '0.0000%')
    chk(f"{b['name']}: the price is recovered from the yield to maturity", f"=SUMPRODUCT({'Valuation!' + V[k]['K']}*(1+{vr(k, 'ym')}/2)^(-2*{'Valuation!' + V[k]['T']}))/{b['size']}*100-{vr(k, 'ai')}/{b['size']}*100", b['price'], 1e-4, '0.000')
    chk(f"{b['name']}: the installments repay the notes in full", f"=SUM({'Valuation!' + V[k]['RP']})", b['size'], 1e-3)
for q, nm in HZ:
    c = lambda x: f'Credit!{x}{q}'
    chk(f'{nm}: the price is recovered from the yearly chance of failing', f"=(({c('B')}+Credit!{RU}*{c('H')})*(1-EXP(-({c('S')}+{c('H')})*{c('E')}))/({c('S')}+{c('H')})+EXP(-({c('S')}+{c('H')})*{c('E')}))*100", f"={c('D')}", 1e-3, '0.000')
chk('Results: the weighted parts of the yield add up to the weighted yield', f'=Results!F{RW}+Results!G{RW}+Results!H{RW}+Results!I{RW}+Results!J{RW}', f'=Results!D{RW}', 1e-6, '0.0000%')
chk('APLD ComputeCo 4: coverage in 2028, against 1.15x in its financial summary (at an 8.25% coupon)', f"={vr('cc4', 'dscr28')}", 1.15, .05)
chk('APLD ComputeCo 3: coverage in 2028, against 1.19x in its financial summary (at a 7.5% coupon)', f"={vr('cc3', 'dscr28')}", 1.19, .07)
chk("CSDC Finance I: coverage in 2029, against the 1.275x its indenture targets", f"={vr('clsk', 'dscr29')}", 1.275, .05)
chk('Stingray Compute: coverage in 2029, against the 1.25x its indenture targets', f"={vr('sting', 'dscr29')}", 1.25, .05)
chk("APLD ComputeCo: coverage in 2029, against Fitch's average of 1.26x for 2026-2036, on a slower repayment after 2030", f"={vr('cc1', 'dscr29')}", 1.26, .25)
chk("Cipher Compute: coverage in 2029, against Fitch's average of 1.20x for 2026-2035", f"={vr('barber', 'dscr29')}", 1.20, .10)
JNK = {'helios': (19592269.74, 22086000), 'corz': (18729314.04, 20044000), 'cc1': (15348211.64, 15014000), 'wulf': (20394732.84, 20087000), 'cc2': (11583294.84, 12636000), 'raylan': (20762173.14, 20814000)}
for k in JNK:
    b = next(b for b in B if b['key'] == k); chk(f"{b['name']}: price used, against market value / par value in State Street's high-yield fund JNK", b['price'], f'={JNK[k][0]}/{JNK[k][1]}*100', .001, '0.000')
put(ck, f'A{r + 1}', 'Tests that fail', bold=True); put(ck, f'B{r + 1}', f'=COUNTIF(E{c0}:E{r - 1},"CHECK")', '0', bold=True); CK = f'B{r + 1}'

# ------------------------------------------------------------------ Background
bg, r = sheet('Background', 'AI data center debt', 'Thirteen sets of notes that pay for AI data centers in the United States, valued at 21 December 2026', [], [30, 80], NAVY)
r = 4
put(bg, f'A{r}', 'Go to the results'); go(bg, f'A{r}', 'Results'); r += 2
def group(t, rows, link=False):
    global r
    band(bg, r, t); r += 1
    for a_, b_ in rows:
        put(bg, f'A{r}', a_, bold=False, wrap=True); put(bg, f'B{r}', b_, wrap=True)
        if link: go(bg, f'A{r}', a_)
        r += 1
    r += 1
group('Background', [
    ('The notes', 'A developer signs a long lease for an AI data center, then borrows against it through a company that owns nothing but the site and the lease. Lenders are repaid from the rent and, at maturity in 2030 or 2031, from a new loan. They have no claim on the developer beyond its promise to finish the building, and none on the tenant beyond the rent'),
    ('The group', f'Thirteen sets of notes with ${sum(b["size"] for b in B) / 1000:.1f}bn of principal, sold in dollars between October 2025 and December 2026: those of their kind whose contract, tenant and price are all public. Six more, with ${sum(a["size"] for a in ALSO) / 1000:.1f}bn of principal, come from private issuers; they are priced on Credit and Results but not valued'),
    ('The safer form', 'Six investment-grade bonds, each on one campus, are repaid in full from rent over 10 to 23 years. Two of them, sold by Hut 8, have public contracts and are valued in the same way as the thirteen, at the end of Valuation; the other four are priced on Credit'),
    ('The market', 'These notes are the high-yield corner of a much larger market. Investment-grade bonds on single campuses, the technology companies\' own bonds and the leases they have signed but not yet started are set out on Market'),
    ('CoreWeave', 'Rents computing power to AI companies. It pays the rent behind four of the thirteen sets; its own bonds yield about 15%'),
    ('Fluidstack; Anthropic', 'An AI computing company and an AI developer, neither with a public credit rating. Google backs their rent once the buildings are delivered')])
group('How the valuation works', [
    ('1. What could go wrong', 'The tenant and its backer stop paying, the site is not delivered, or the balance cannot be refinanced at maturity'),
    ('2. How likely', "The yearly chance that a tenant fails is the one at which its own bonds are worth their price on the same day. An unfinished site is treated as a single-B company, since lenders then rely on the developer"),
    ('3. What is left', 'After a failure the tenant or its successor keeps the site, or it is re-let; either happens in an ordinary market or in a glut. A site that is kept pays the lower of its contract rent and the market rent. The market rent is the mean of the leases in the group signed by Amazon, Meta and Oracle'),
    ('4. Value and pay', 'Expected payments are discounted at Treasury yields, since the chances taken from bond prices already include what investors charge for risk (Jarrow and Turnbull, Journal of Finance, 1995). The yield above Treasuries is then split among the three risks and a remainder')])
group('Terms', [
    ('Notes', 'bonds; senior secured notes have first claim on the site, the lease and the accounts of the issuer'),
    ('Indenture', 'the contract between the issuer and the holders of its notes'),
    ('Backer', 'the company whose promise finally stands behind the rent: the tenant itself, its parent or Google'),
    ('Computing load (MW)', 'the electrical power reserved for the computers themselves, the measure by which data centers are leased'),
    ('Cash available for debt payments', 'rent less running costs, land rent and upkeep'),
    ('Glut', 'more data centers than tenants want, so that an empty site waits longer and earns less'),
    ('Basis point', 'a hundredth of a percentage point')])
group('Sheets', [('Results', 'yield, its parts and the main tests for each set of notes'), ('Valuation', 'assumptions, then one block for each set of notes'), ('Stress', 'one bad year, one company at a time, and the money due in 2030 and 2031'), ('Credit', "Treasury yields, the bonds of the companies behind the rent, and the notes and bonds that are only priced"), ('Rents', 'cash per kW at each site and the market rent'),
                 ('Market', 'the wider market, what the companies behind the rent owe, and how prices have moved'), ('Bonds', 'terms, status and documents'), ('Checks', 'tests of the model')], link=True)
band(bg, r, 'Colour code'); r += 1
for k_ in ('src', 'key', 'link', None): put(bg, f'A{r}', LEGEND[k_][0].split(':')[0], fill=LEGEND[k_][1]); put(bg, f'B{r}', LEGEND[k_][0].split(': ')[1]); r += 1
r += 1
group('Notation', [('$m; $bn', 'millions and billions of US dollars'), ('MW; kW', 'megawatts and kilowatts; 1 MW is 1,000 kW'), ('BB; B; single-B', 'credit ratings below investment grade, B being the weaker'), ('CBRE; Fitch; ICE BofA; FRED', "a property adviser; a credit rating agency; a family of bond indices; the Federal Reserve Bank of St. Louis's data service")])
put(bg, f'A{r}', 'Tests that fail'); put(bg, f'B{r}', f'=Checks!{CK}', '0', align='left')

# ------------------------------------------------------------------ finish: orange links, centred cells, no text past its cell
other = re.compile(r"(?<![A-Za-z0-9_.])(" + '|'.join(wb.sheetnames) + r')!')
white = 'FFFFFF'
for ws in wb:
    for row_ in ws.iter_rows():
        for c in row_:
            x = c.value
            if c.fill.fill_type and c.fill.fgColor.rgb.endswith(white): c.fill = PatternFill()
            if isinstance(x, str) and x.startswith('=') and other.search(x) and not c.fill.fill_type: c.fill = F_LINK
            if isinstance(x, str) and not x.startswith('=') and not c.alignment.wrap_text and c.coordinate not in ws.merged_cells and len(x) * (1.0 if c.font.bold else .9) > (ws.column_dimensions[L(c.column)].width or 8.43):
                c.alignment = Alignment(wrap_text=True, horizontal=c.alignment.horizontal, vertical='center')      # no text runs past its cell
                ws.row_dimensions[c.row].height = max(ws.row_dimensions[c.row].height or 0, 13.5 * math.ceil(len(x) * (1.0 if c.font.bold else .9) / (ws.column_dimensions[L(c.column)].width or 8.43)) + 1)
            if c.alignment.vertical != 'center': c.alignment = Alignment(wrap_text=c.alignment.wrap_text, horizontal=c.alignment.horizontal, vertical='center')
wb._sheets = [wb[n] for n in ('Background', 'Results', 'Valuation', 'Stress', 'Credit', 'Rents', 'Market', 'Bonds', 'Checks')]
wb.save(OUT)
import json
json.dump(dict(V=V, RS=RS, RM=RM, RW=RW, S=S_, ST=ST, BEH=BEH, w0=w0, RENT=RENT, MKT=MKT, OWN=OWN, SPR=SPR, A=A, INT=INT, CK=CK, RU='Credit!' + RU, ALSOROW=ALSOROW, MK=MK, AR=AR, X=[XI, XS, XR], x0=x0, IGROW=IGROW, OWN10=OWN10), open(os.path.join(os.path.dirname(OUT), 'refs.json'), 'w'))
print('saved', OUT)
