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
cr, r = sheet('Credit', 'What the companies behind the rent pay to borrow', 'Yields of Treasury bonds, of the companies that pay or back the rent, and of junk bonds by rating',
              ['src', 'key', 'link'][:2], [52, 13, 13, 13, 13, 13, 13, 70], MID)
band(cr, r, 'Treasury yields and discount factors'); r += 1
note(cr, r, PAR_SRC + '. Yields between the published maturities are read off a straight line; discount factors follow by bootstrapping, one half-year at a time'); r += 1
P0 = r + 1
heads(cr, r, ['Published maturity (years)', 'Yield']); r += 1
for t, y in PAR: put(cr, f'A{r}', t, '0.0', align='left', color=BLACK); put(cr, f'B{r}', y / 100, PCT2); r += 1
P1 = r - 1; r += 1
heads(cr, r, ['Half-year', 'Years', 'Par yield', 'Discount factor', 'Sum of factors']); r += 1
Z0 = r
put(cr, f'A{r}', 'Today'); put(cr, f'B{r}', 0, '0.0', color=BLACK); put(cr, f'D{r}', 1, FAC, color=BLACK); put(cr, f'E{r}', 0, FAC, color=BLACK); r += 1
for i in range(1, 13):
    put(cr, f'A{r}', f'{i}'); put(cr, f'B{r}', f'=B{r - 1}+0.5', '0.0')
    m = f'MATCH(B{r},$A${P0}:$A${P1},1)'; rng = lambda c, k: f'INDEX(${c}${P0}:${c}${P1},{k})'
    put(cr, f'C{r}', f'={rng("B", m)}+(INDEX($B${P0}:$B${P1},{m}+1)-{rng("B", m)})*(B{r}-{rng("A", m)})/(INDEX($A${P0}:$A${P1},{m}+1)-{rng("A", m)})', PCT2)
    put(cr, f'D{r}', f'=(1-C{r}/2*E{r - 1})/(1+C{r}/2)', FAC); put(cr, f'E{r}', f'=E{r - 1}+D{r}', FAC); r += 1
Z1 = r - 1; r += 1
def par_at(x): 
    m = f'MATCH({x},$A${P0}:$A${P1},1)'; I = lambda c, k: f'INDEX(${c}${P0}:${c}${P1},{k})'
    return f'({I("B", m)}+({I("B", m + "+1")}-{I("B", m)})*({x}-{I("A", m)})/({I("A", m + "+1")}-{I("A", m)}))'
band(cr, r, 'Bonds of the companies behind the rent'); r += 1
note(cr, r, f'{FUND}. The yield solves price plus accrued interest = value of the remaining payments, by Newton\'s method on Valuation\'s conventions; the spread is over the Treasury yield of the same maturity'); r += 1
put(cr, f'A{r}', 'Valuation date'); put(cr, f'B{r}', VAL, DATE); VD = f'$B${r}'; r += 1
put(cr, f'A{r}', 'Share of a failed company\'s ordinary bonds that holders usually get back'); put(cr, f'B{r}', 0.4, PCT, fill=F_KEY); put(cr, f'H{r}', 'The convention of the credit default swap market', wrap=True, color=GREY, italic=True); RU = f'$B${r}'; r += 2
SPR, OWN, INT = {}, {}, {}
for co, bonds in CREDIT.items():
    heads(cr, r, [co, 'Coupon', 'Matures', 'Price', 'Years', 'Yield', 'Spread']); r += 1; a0 = r
    for c, m, p in bonds:
        put(cr, f'A{r}', f'{co} {c:g}% due {m.year}'); put(cr, f'B{r}', c / 100, '0.000%'); put(cr, f'C{r}', m, DATE); put(cr, f'D{r}', p, '0.000')
        put(cr, f'E{r}', f'=(C{r}-{VD})/365.25', NUM2)
        # n remaining coupons, first after w half-years; closed form of a level-coupon bond, six Newton steps folded into helper cells to the right
        r += 1
    rows = range(a0, r)
    for q in rows:
        n = f'(INT(E{q}*2)+1)'; w = f'(E{q}*2-INT(E{q}*2))'
        prev = f'B{q}+(100-D{q})/100/E{q}'
        for k in range(6):
            y = prev if k == 0 else f'{L(10 + 1 * (k - 1))}{q}'
            v = f'((1+({y})/2)^(-{w}))*(B{q}/2*(1-(1+({y})/2)^(-{n}))/(1-(1+({y})/2)^(-1))+(1+({y})/2)^(-({n}-1)))'
            y2 = f'({y})+0.0001'
            v2 = f'((1+({y2})/2)^(-{w}))*(B{q}/2*(1-(1+({y2})/2)^(-{n}))/(1-(1+({y2})/2)^(-1))+(1+({y2})/2)^(-({n}-1)))'
            tgt = f'(D{q}/100+B{q}/2*(1-{w}))'
            put(cr, f'{L(10 + k)}{q}', f'=({y})+0.0001*({tgt}-{v})/({v2}-{v})', '0.00000%', color=GREY)
        put(cr, f'F{q}', f'=O{q}', PCT2); put(cr, f'G{q}', f'=F{q}-{par_at(f"E{q}")}', PCT2)
    put(cr, f'A{r}', f'{co}: mean', bold=True); put(cr, f'F{r}', f'=AVERAGE(F{a0}:F{r - 1})', PCT2, bold=True); put(cr, f'G{r}', f'=AVERAGE(G{a0}:G{r - 1})', PCT2, bold=True); total(cr, r)
    SPR[co] = f'G{r}'; OWN[co] = f'F{r}'; r += 2
band(cr, r, 'Junk bonds by rating'); r += 1
note(cr, r, INDEX_SRC); r += 1
for k in ('BB', 'B'):
    put(cr, f'A{r}', f'Spread of {k}-rated bonds over Treasuries'); put(cr, f'G{r}', INDEX[k] / 100, PCT2); SPR[k] = f'G{r}'; r += 1
r += 1
band(cr, r, 'Yearly chance of failing that each spread implies'); r += 1
note(cr, r, 'Spread divided by the loss when a company fails (100% less the recovery above): the credit triangle (Hull, Options, Futures, and Other Derivatives). These are the chances that bond prices imply, which include what investors charge for bearing the risk, so they are higher than past failure rates'); r += 1
for k in [*CREDIT, 'BB', 'B']:
    put(cr, f'A{r}', k if k in CREDIT else f'{k}-rated bonds'); put(cr, f'G{r}', f'={SPR[k]}/(1-{RU})', PCT2); INT[k] = f'Credit!$G${r}'; r += 1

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
put(rn, f'H{r}', 'Mean of the five leases signed by Amazon, Meta and Oracle, who had a choice of sites and needed nobody\'s backing', italic=True, color=GREY, wrap=True); MKT = f'Rents!$G${r}'; r += 1
put(rn, f'A{r}', 'Asking rent in the eight main US markets'); put(rn, f'G{r}', 165.31, '0'); put(rn, f'H{r}', 'CBRE, first half of 2026, blocks of 10 MW and more, as reported by the trade press. Before running costs and in the most sought-after places, so it is shown for comparison and not used', italic=True, color=GREY, wrap=True); r += 1

# ------------------------------------------------------------------ Valuation
Y0, Y1 = 2026, 2052; NY = Y1 - Y0 + 1
va, r = sheet('Valuation', 'Valuation of the thirteen notes', 'Money in $m unless a label says otherwise. Each block runs from the terms of the notes to their value, with years and payment dates across',
              ['src', 'key', 'link'], [58, *[11.5] * NY], BLUE)
band(va, r, 'Assumptions used in every block', F_HDR, WHITE); r += 1
A = {}
def assume(k, label, v, fmt, why, f=F_KEY):
    global r
    put(va, f'A{r}', label, wrap=True); put(va, f'B{r}', v, fmt, fill=f); (why and across(va, r, 3, why, italic=True, color=GREY)); A[k] = f'$B${r}'; r += 1
assume('val', 'Valuation date', VAL, DATE, FUND, F_SRC)
assume('wA', 'After a tenant fails: chance the lease is kept', .5, PCT, 'Under Chapter 11 a failed tenant must keep a lease in full, arrears included, or give it up. Cyxtera, which ran about 60 data centers, was reported to have given up at least five in 2023')
assume('wB', 'After a tenant fails: chance the site is re-let at the market rent', .25, PCT, 'The rest is split evenly between an ordinary market and a glut')
assume('wC', 'After a tenant fails: chance the site is re-let in a glut', f'=1-{A["wA"]}-{A["wB"]}', PCT, '', fill('FFFFFF'))
assume('dA', 'Months without rent if the lease is kept', 6, '0', 'Time in court before the tenant decides')
assume('dB', 'Months without rent if re-let at the market rent', 18, '0', 'The notes themselves allow six to twelve months to find a replacement tenant (Raylan Finance)')
assume('dC', 'Months without rent if re-let in a glut', 30, '0', '')
assume('cut', 'Rent in a glut, as a share of the market rent', .6, PCT, '')
assume('fit', 'Cost of refitting for a new tenant ($m per MW)', 1, '0.0', 'About a twelfth of what these sites cost to build ($9.5m to $13m per MW in the filings)')
assume('new', 'Length of a new lease (years)', 15, '0', 'The usual first term in this group')
assume('g', 'Yearly growth of rent', .03, PCT, 'The usual growth in these leases (2.5% to 3.5%)', F_SRC)
assume('k', 'Yield at which a buyer would value an empty or re-let site', B_YIELD / 100, PCT2, 'Yield of the ICE BofA single-B US High Yield index, 18 December 2026 (FRED)', F_SRC)
assume('cost', 'Legal and selling costs after a failure, share of the site\'s value', .05, PCT, '')
assume('Rb', 'Share of the notes recovered if a site is never finished', .6, PCT, "Middle of the 51-70% range of Fitch's RR3 recovery rating, which it gave APLD ComputeCo; unspent money stays in accounts pledged to the notes")
assume('ib', 'Yearly chance of failure while a site is unfinished', f'={INT["B"]}', PCT2, 'As for a single-B company: until delivery, lenders rely on the developer\'s promise to finish', fill('FFFFFF'))
assume('t10', '10-year Treasury yield', .0502, PCT2, PAR_SRC, F_SRC)
assume('bb', 'Spread of BB-rated bonds: the least a new lender would ask', INDEX['BB'] / 100, PCT2, INDEX_SRC, F_SRC)
assume('b', 'Spread of B-rated bonds: the most a new lender would ask', INDEX['B'] / 100, PCT2, INDEX_SRC, F_SRC)
assume('sig', 'Uncertainty of yields by the time the notes fall due', .25, PCT, 'One standard deviation of the logarithm of the yield over about four and a half years')
assume('res', 'Share of the market rent counted for the ten years after the lease ends', .5, PCT, '')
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
for b in B:
    k = b['key']; v = V[k] = {}
    band(va, r, f"{b['name']} {b['coupon']:g}% due {b['mat'].year}", F_HDR, WHITE); r += 1
    note(va, r, f"{b['site']}; built by {b['dev']}, leased to {b['tenant']}" + (f", backed by {b['behind']}" if b['behind'] != b['tenant'] else '')); r += 1
    def row(key, label, x, fmt=None, f=None, why='', bold=False):
        global r
        put(va, f'A{r}', label, bold=bold); put(va, f'B{r}', x, fmt, fill=f, bold=bold)
        if why: across(va, r, 3, why, italic=True, color=GREY)
        v[key] = f'$B${r}'; r += 1
    row('size', 'Principal', b['size'], NUM0, why=f"{SEC}{b['src'][0][1]}")
    row('c', 'Coupon', b['coupon'] / 100, '0.000%')
    row('mat', 'Maturity', b['mat'], DATE, why='the filings give the year only; the day is assumed' if k == 'raylan' else '')
    row('acc', 'Interest runs from', b['accr'], DATE)
    row('px', 'Price, % of principal', b['price'], '0.000', why=b.get('pricenote', FUND))
    row('mw', 'Computing load (MW)', b['mw'], '#,##0.0')
    row('done', 'Fully delivered by', b['done'], DATE, why=b['status'])
    row('end', 'Lease ends', b['lease'], DATE, why=b['leasenote'])
    row('dsra', 'Reserve account for debt payments', b['dsra'], NUM0, why='indenture or financial summary; an estimate from the schedule where the contract gives a rule')
    row('i0', f"Yearly chance of failing before delivery: {b['early'] if b['early'] in CREDIT else b['early'] + '-rated bonds'}", f"={INT[b['early']]}", PCT2, why=b['behindnote'])
    row('i1', f"Yearly chance of failing after delivery: {b['behind']}", f"={INT[b['behind']]}", PCT2)
    row('own', f"Yield of {b['behind']}'s own bonds", f"=Credit!{OWN[b['behind']]}", PCT2)
    row('s', 'Spread a new lender would ask at maturity', f"=MAX({A['bb']},MIN(Credit!{SPR[b['behind']]},{A['b']}))", PCT2, why="the spread of the company behind the rent, kept between those of BB and B bonds")
    r += 1
    put(va, f'A{r}', 'By calendar year', bold=True)
    for i, c in enumerate(HL): put(va, f'{c}{r}', Y0 + i, '0', bold=True, color=BLACK, align='right')
    YR = r; Yh = f'$B${r}:${HL[-1]}${r}'; r += 1
    put(va, f'A{r}', 'Cash available for debt payments')
    for i, c in enumerate(HL): put(va, f'{c}{r}', b['cash'].get(Y0 + i, 0), NUM0, fill=F_SRC if Y0 + i in b['cash'] else fill('FFFFFF'))
    CF = f'$B${r}:${HL[-1]}${r}'; CFr = r; r += 1; note(va, r, b['cashnote']); r += 1
    put(va, f'A{r}', 'Scheduled repayments')
    for i, c in enumerate(HL[:6]):
        x = b['repay'].get(Y0 + i, 0)
        if x == 'rule': put(va, f'{c}{r}', f"=MAX(0,{c}{CFr}/{b['cover']}-{v['c']}*{HL[i - 1]}{r + 2})", NUM)
        else: put(va, f'{c}{r}', x, NUM, fill=F_SRC if Y0 + i in b['repay'] else fill('FFFFFF'))
    RP = f'$B${r}:$G${r}'; RPr = r; r += 1; note(va, r, b['repaynote']); r += 1
    put(va, f'A{r}', 'Owed at the end of the year')
    for i, c in enumerate(HL[:6]): put(va, f'{c}{r}', (f"={v['size']}" if i == 0 else f'={HL[i - 1]}{r}') + f'-{c}{RPr}', NUM0)
    BL = r; r += 1
    put(va, f'A{r}', 'Cash / interest and repayments')
    for i, c in enumerate(HL[1:5], 1): put(va, f'{c}{r}', f"={c}{CFr}/({v['c']}*({HL[i - 1]}{BL}+{c}{BL})/2+{c}{RPr})", MULT)
    v['dscr28'], v['dscr29'] = f'$D${r}', f'$E${r}'; v['bal27'] = f'$C${BL}'; r += 2
    # payment dates
    n = 0
    y, m = b['mat'].year, b['mat'].month
    while D(y, m, 1) > D(2026, 12, 1) and n < 12:
        n += 1; m -= 6
        if m < 1: m += 12; y -= 1
    if k == 'raylan': n = 10
    C = [L(2 + j) for j in range(n)]; last = C[-1]
    def line(label, f, fmt, first=None, bold=False, keep=None):
        global r
        put(va, f'A{r}', label, bold=bold)
        for j, c in enumerate(C):
            p = C[j - 1] if j else None
            put(va, f'{c}{r}', first if (j == 0 and first is not None) else f(c, p, j), fmt, bold=bold)
        r += 1; return r - 1
    R = {}
    R['d'] = line('By payment date', lambda c, p, j: f"=DATE(YEAR({v['mat']}),MONTH({v['mat']})-{6 * (n - 1 - j)},DAY({v['mat']}))", DATE, bold=True)
    d = R['d']
    R['t'] = line('Years from the valuation date', lambda c, p, j: f"=({c}{d}-{A['val']})/365.25", NUM2); t = R['t']
    def df(x): 
        m_ = f'(INT(({x})*2)+1)'; I = lambda q: f'INDEX(Credit!$D${Z0}:$D${Z1},{q})'
        return f'{I(m_)}^(1-(({x})*2-INT(({x})*2)))*{I(m_ + "+1")}^(({x})*2-INT(({x})*2))'
    R['df'] = line('Treasury discount factor', lambda c, p, j: f'={df(f"{c}{t}")}', FAC)
    mid = lambda c, p: f'(({p}{t}+{c}{t})/2)' if p else f'({c}{t}/2)'
    R['dm'] = line('Treasury discount factor, middle of the period', lambda c, p, j: f'={df(mid(c, p))}', FAC)
    bal, rep = r, r + 1
    line('Owed at the start', lambda c, p, j: f'={p}{bal}-{p}{rep}', NUM, first=f"={v['size']}")
    prevd = lambda p: f'{p}{d}' if p else A['val']
    ix = lambda y_: f'INDEX({RP},{y_}-{Y0 - 1})'
    R['rep'] = line('Repaid on schedule', lambda c, p, j: f"={ix(f'YEAR({prevd(p)})')}*(MIN({c}{d},DATE(YEAR({prevd(p)})+1,1,1))-{prevd(p)})/365.25+IF(YEAR({c}{d})>YEAR({prevd(p)}),{ix(f'YEAR({c}{d})')}*({c}{d}-DATE(YEAR({c}{d}),1,1))/365.25,0)", NUM)
    R['int'] = line('Interest', lambda c, p, j: f"={c}{bal}*{v['c']}/2", NUM, first=f"=B{bal}*{v['c']}*(B{d}-{v['acc']})/365.25")
    R['end'] = line('Repaid at maturity', lambda c, p, j: f'={c}{bal}-{c}{rep}' if c == last else '=0', NUM)
    R['pay'] = line('Promised payments', lambda c, p, j: f"={c}{rep}+{c}{R['int']}+{c}{R['end']}", NUM, bold=True); total(va, r - 1)
    r += 1; put(va, f'A{r}', 'Chance that something goes wrong', bold=True); r += 1
    R['pre'] = line('Share of the period before delivery', lambda c, p, j: f"=MAX(0,MIN(1,({v['done']}-{prevd(p)})/({c}{d}-{prevd(p)})))", PCT)
    R['ht'] = line('Yearly chance: tenant and its backer fail', lambda c, p, j: f"={c}{R['pre']}*{v['i0']}+(1-{c}{R['pre']})*{v['i1']}", PCT2)
    R['hb'] = line('Yearly chance: site never finished', lambda c, p, j: f"={c}{R['pre']}*{A['ib']}", PCT2)
    R['s'] = line('Chance the notes are still paying', lambda c, p, j: f"={(p + str(r) + '*') if p else ''}EXP(-({c}{R['ht']}+{c}{R['hb']})*({c}{t}{'-' + p + str(t) if p else ''}))", PCT, bold=True); s = R['s']
    lost = lambda c, p: f"({p + str(s) if p else '1'}-{c}{s})"
    R['qt'] = line('Chance the tenant fails in the period', lambda c, p, j: f"={lost(c, p)}*{c}{R['ht']}/({c}{R['ht']}+{c}{R['hb']})", PCT2)
    R['qb'] = line('Chance the site is abandoned in the period', lambda c, p, j: f"={lost(c, p)}-{c}{R['qt']}", PCT2)
    r += 1; put(va, f'A{r}', 'What lenders get back if the tenant fails', bold=True); r += 1
    pv = lambda x, y_: f"(SUMPRODUCT(({Yh}>YEAR({x}))*{CF}*(1+{y_})^(-({Yh}+0.5-YEAR({x})-({x}-DATE(YEAR({x}),1,1))/365.25)))+INDEX({CF},YEAR({x})-{Y0 - 1})*(DATE(YEAR({x})+1,1,1)-{x})/365.25)"
    ann = lambda y_, nn: f"((1-((1+{A['g']})/(1+{y_}))^{nn})/({y_}-{A['g']}))"
    R['mk'] = r; put(va, f'A{r}', 'Market rent of the site a year, after running costs'); put(va, f'B{r}', f"={MKT}*{v['mw']}*12/1000", NUM); mk = f'$B${r}'; r += 1
    R['vA'] = line('Site value: lease kept', lambda c, p, j: f"={pv(f'{c}{d}', A['k'])}*(1+{A['k']})^(-{A['dA']}/12)", NUM0)
    R['vB'] = line('Site value: re-let at the market rent', lambda c, p, j: f"={mk}*{ann(A['k'], A['new'])}*(1+{A['k']})^(-{A['dB']}/12)-{A['fit']}*{v['mw']}", NUM0)
    R['vC'] = line('Site value: re-let in a glut', lambda c, p, j: f"={mk}*{A['cut']}*{ann(A['k'], A['new'])}*(1+{A['k']})^(-{A['dC']}/12)-{A['fit']}*{v['mw']}", NUM0)
    part = lambda c, q: f"MAX(0,MIN(1,({c}{R[q]}*(1-{A['cost']})+{v['dsra']})/{c}{bal}))"
    R['rec'] = line('Recovered, share of what is owed', lambda c, p, j: f"={A['wA']}*{part(c, 'vA')}+{A['wB']}*{part(c, 'vB')}+{A['wC']}*{part(c, 'vC')}", PCT, bold=True); total(va, r - 1)
    r += 1; put(va, f'A{r}', 'Refinancing at maturity', bold=True); r += 1
    M = f'{last}{d}'; due = f"{last}{R['end']}"
    nd = r; put(va, f'A{r}', 'Yield a new lender asks: nine equally likely outcomes')
    NC = [L(2 + j) for j in range(9)]
    for j, c in enumerate(NC): put(va, f'{c}{r}', f"=({A['t10']}+{v['s']})*EXP({A['sig']}*NORMSINV({2 * j + 1}/18))", PCT2)
    r += 1
    ly = f"(({v['end']}-{M})/365.25)"
    lease = lambda y_: f"{pv(M, y_)}+{A['res']}*{mk}*(1+{A['g']})^{ly}*{ann(y_, 10)}*(1+{y_})^(-{ly})"
    put(va, f'A{r}', 'Value of the remaining rent at that yield')
    for c in NC: put(va, f'{c}{r}', f"={lease(f'{c}{nd}')}", NUM0)
    lv = r; r += 1
    put(va, f'A{r}', 'Shortfall against what is owed')
    for c in NC: put(va, f'{c}{r}', f'=MAX(0,{due}-{c}{lv})', NUM)
    sf = r; r += 1
    row('cover', 'Value of the remaining rent / what is owed, at the middle yield', f'=F{lv}/{due}', MULT)
    put(va, f'A{r}', 'Yield at which the remaining rent is worth just what is owed'); prev = f'(F{nd}*2)'
    for j in range(8):
        c = L(3 + j); f0 = f'({lease(prev)}-{due})'; f1 = f'({lease(f"({prev}+0.0001)")}-{due})'
        put(va, f'{c}{r}', f'=MAX(0.035,{prev}-0.0001*{f0}/({f1}-{f0}))', PCT2, color=GREY); prev = f'{c}{r}'
    put(va, f'B{r}', f'={prev}', PCT2, bold=True); v['be'] = f'$B${r}'; r += 2
    put(va, f'A{r}', 'Value', bold=True); r += 1
    rg = lambda q: f'$B${R[q]}:${last}${R[q]}'
    K, T, DF, DM, SV, QT, QB, RC = (rg(q) for q in ('pay', 't', 'df', 'dm', 's', 'qt', 'qb', 'rec')); BA = f'$B${bal}:${last}${bal}'
    row('safe', 'Promised payments at Treasury yields', f'=SUMPRODUCT({K}*{DF})', NUM)
    row('exp', 'Promised payments, each times the chance it is made', f'=SUMPRODUCT({K}*{DF}*{SV})', NUM)
    row('rt', 'Recovered after a tenant failure', f'=SUMPRODUCT({QT}*{DM}*{RC}*{BA})', NUM)
    row('rb', 'Recovered after an abandoned site', f"=SUMPRODUCT({QB}*{DM}*{BA})*{A['Rb']}", NUM)
    row('rf', 'Less: shortfalls at refinancing', f"=AVERAGE(B{sf}:J{sf})*{last}{R['df']}*{last}{s}", NUM)
    row('ai', 'Less: interest already accrued', f"={v['size']}*{v['c']}*MAX(0,{A['val']}-{v['acc']})/365.25", NUM)
    row('value', 'Value, % of principal', f"=({v['exp']}+{v['rt']}+{v['rb']}-{v['rf']}-{v['ai']})/{v['size']}*100", '0.0', bold=True); total(va, r - 1)
    row('lt', 'Expected loss: tenant', f'=SUMPRODUCT({QT}*{DM}*(1-{RC})*{BA})', NUM)
    row('lb', 'Expected loss: abandoned site', f"=SUMPRODUCT({QB}*{DM}*{BA})*(1-{A['Rb']})", NUM)
    r += 1
    newton(va, r, 'Yield at the market price', f"({v['px']}/100*{v['size']}+{v['ai']})", K, T, v['c']); v['ym'] = f'$B${r}'; r += 1
    newton(va, r, 'Yield at the value above', f"({v['value']}/100*{v['size']}+{v['ai']})", K, T, v['c']); v['yv'] = f'$B${r}'; r += 1
    newton(va, r, 'Yield if every payment were certain', v['safe'], K, T, v['c']); v['ys'] = f'$B${r}'; r += 1
    row('pt', 'Pay for tenant risk', f"=({v['yv']}-{v['ys']})*{v['lt']}/({v['lt']}+{v['lb']}+{v['rf']})", PCT2, why='The gap between the last two yields, split in proportion to the expected losses')
    row('pb', 'Pay for building risk', f"=({v['yv']}-{v['ys']})*{v['lb']}/({v['lt']}+{v['lb']}+{v['rf']})", PCT2)
    row('pr', 'Pay for refinancing risk', f"=({v['yv']}-{v['ys']})*{v['rf']}/({v['lt']}+{v['lb']}+{v['rf']})", PCT2)
    row('px_', 'Pay these risks do not explain', f"={v['ym']}-{v['yv']}", PCT2, bold=True); total(va, r - 1)
    row('Rstar', 'Recovery after a tenant failure at which value equals price', f"=({v['px']}/100*{v['size']}+{v['ai']}-{v['exp']}-{v['rb']}+{v['rf']})/SUMPRODUCT({QT}*{DM}*{BA})", PCT, why='Negative or tiny where the backer is so strong that no recovery explains the price')
    row('pstar', 'Extra chance of losing 40% at once at which value equals price', f"=({v['value']}-{v['px']})/({v['value']}-100*{A['Rb']})", PCT)
    row('fail', 'Chance the tenant fails or the site is abandoned before maturity', f'=1-{last}{s}', PCT)
    row('Rmean', 'Recovery after a tenant failure in the model, first period', f"=B{R['rec']}", PCT)
    v['ew'], v['eg'], v['ek'] = (f"C{R[q]}" for q in ('vB', 'vC', 'vA')); v['b1'] = f"D{bal}"; v['bd'] = f"D{d}"
    v['g1'] = f"D{R['vC']}"; v['due'] = f"{last}{R['end']}"
    r += 1
vr = lambda k, q: 'Valuation!' + V[k][q]

# ------------------------------------------------------------------ Stress
st, r = sheet('Stress', 'If the tenants stopped paying', 'What each set of notes would lose if its tenant failed in late 2027 and the AI boom had ended', ['src', 'key', 'link'], [34, 22, 14, 14, 14, 14, 14, 70], BLUE)
band(st, r, 'One bad year: CoreWeave, Fluidstack and Anthropic all stop paying in late 2027, into a glut'); r += 1
note(st, r, "Amazon, Meta, Oracle and Google keep their promises. Google's backing of Raylan Finance has not started by then, since its first building is due at the end of 2027. The amounts owed are those after the second payment date of 2027"); r += 1
heads(st, r, ['Notes', 'Who pays after the failure', 'Owed ($m)', 'Site value in a glut ($m)', 'Recovered', 'Loss ($m)', 'Loss, % of principal']); r += 1; s0 = r
hit = {'raylan', 'helios', 'corz', 'cc1', 'cc3'}
S_ = {}
for b in B:
    k = b['key']; put(st, f'A{r}', b['name']); put(st, f'B{r}', 'nobody' if k in hit else b['behind'], align='right')
    put(st, f'C{r}', f"={vr(k, 'b1')}", NUM0); put(st, f'D{r}', f"={vr(k, 'g1')}", NUM0)
    put(st, f'E{r}', f"=MAX(0,MIN(1,(D{r}*(1-Valuation!{A['cost']})+{b['dsra']})/C{r}))" if k in hit else '=1', PCT); put(st, f'F{r}', f'=C{r}*(1-E{r})', NUM0); put(st, f'G{r}', f"=F{r}/{b['size']}", PCT); S_[k] = r; r += 1
put(st, f'A{r}', 'All thirteen', bold=True); 
for c in 'CF': put(st, f'{c}{r}', f'=SUM({c}{s0}:{c}{r - 1})', NUM0, bold=True)
put(st, f'E{r}', f'=1-F{r}/C{r}', PCT, bold=True); total(st, r); ST = r; r += 2
band(st, r, 'Who stands behind the rent'); r += 1
heads(st, r, ['Company', 'Sets of notes', 'Principal ($m)', 'Share']); r += 1; b0 = r
BEH = {}
for co in ('Google', 'CoreWeave', 'Meta', 'Amazon', 'Oracle'):
    ks = [b for b in B if b['behind'] == co]
    put(st, f'A{r}', co); put(st, f'B{r}', len(ks), '0', color=BLACK); put(st, f'C{r}', '=' + '+'.join(str(b['size']) for b in ks), NUM0, fill=F_SRC); put(st, f'D{r}', f'=C{r}/SUM(C${b0}:C${b0 + 4})', PCT); BEH[co] = r; r += 1
r += 1
band(st, r, 'When the money falls due'); r += 1
heads(st, r, ['Half-year', 'Sets of notes', 'Due at maturity ($m)']); r += 1; w0 = r
for lab, a_, z_ in (('Second half of 2030', D(2030, 7, 1), D(2030, 12, 31)), ('First half of 2031', D(2031, 1, 1), D(2031, 6, 30)), ('Second half of 2031', D(2031, 7, 1), D(2031, 12, 31))):
    ks = [b['key'] for b in B if a_ <= b['mat'] <= z_]
    put(st, f'A{r}', lab); put(st, f'B{r}', len(ks), '0', color=BLACK); put(st, f'C{r}', '=' + '+'.join(vr(k, 'due') for k in ks), NUM0); r += 1
put(st, f'A{r}', 'Total', bold=True); put(st, f'C{r}', f'=SUM(C{w0}:C{r - 1})', NUM0, bold=True); total(st, r)

# ------------------------------------------------------------------ Bonds
bo, r = sheet('Bonds', 'The thirteen notes: terms and sources', "Senior secured notes sold to institutions, each repaid only from one developer's site or sites and their rent", ['src'], [30, 26, 16, 22, 11, 11, 11, 11, 13, 60, 60], MID)
heads(bo, r, ['Notes', 'Site', 'Developer', 'Tenant; backer', 'Load (MW)', 'Principal ($m)', 'Coupon', 'Issue price', 'Matures', 'Where the site stands', 'Who stands behind the rent'], text='BCDJK'); r += 1
for b in B:
    put(bo, f'A{r}', b['name'], bold=True, wrap=True); put(bo, f'B{r}', b['site'], wrap=True); put(bo, f'C{r}', b['dev'], wrap=True)
    put(bo, f'D{r}', b['tenant'] + (f"; {b['behind']}" if b['behind'] != b['tenant'] else ''), wrap=True); put(bo, f'E{r}', b['mw'], '#,##0.0'); put(bo, f'F{r}', b['size'], NUM0); put(bo, f'G{r}', b['coupon'] / 100, '0.000%')
    put(bo, f'H{r}', b['issue'], '0.000'); put(bo, f'I{r}', b['mat'], DATE); put(bo, f'J{r}', b['status'], wrap=True); put(bo, f'K{r}', b['behindnote'], wrap=True); r += 1
r += 1; band(bo, r, 'Priced but not valued'); r += 1
for a in ALSO:
    put(bo, f'A{r}', a['name'], bold=True); put(bo, f'F{r}', a['size'], NUM0); put(bo, f'G{r}', a['coupon'] / 100, '0.000%'); put(bo, f'H{r}', a['price'], '0.000'); put(bo, f'I{r}', a['mat'], DATE); put(bo, f'J{r}', a['note'] + '. The price shown is the fund price of 21 December 2026', wrap=True); r += 1

r += 1; band(bo, r, 'Documents, on the website of the US Securities and Exchange Commission'); r += 1
for b in B:
    for i, (n, p) in enumerate(b['src']):
        put(bo, f'A{r}', b['name'] if i == 0 else None); put(bo, f'B{r}', n); across(bo, r, 3, SEC + p, color=LINK); bo[f'C{r}'].hyperlink = SEC + p; bo[f'C{r}'].font = font(LINK); r += 1

# ------------------------------------------------------------------ Results
re_, r = sheet('Results', 'Results', 'What each set of notes pays, and what that pay is for. Yields are to maturity, with scheduled repayments', ['src', 'link'], [40, 10, 10, 11, 11, 11, 13, 13, 14, 13, 11, 15, 15, 13, 13], NAVY)
heads(re_, r, ['Notes (company behind the rent)', 'Price', 'Yield', 'Treasury yield', 'Tenant risk', 'Building risk', 'Refinancing risk', 'Not explained', 'Yield of the backer\'s own bonds', 'Notes less backer', 'Model value', 'Rent value / debt at maturity', 'Yield at which rent is worth only the debt', 'Loss in one bad year', 'Principal per MW ($m)']); r += 1; e0 = r
RS = {}
order = sorted(B, key=lambda b: ('CoreWeave Google Oracle Meta Amazon'.split().index(b['behind']), b['name']))
for b in order:
    k = b['key']; put(re_, f'A{r}', f"{b['name']} ({b['behind']})")
    put(re_, f'B{r}', b['price'], '0.0')
    for c, q, f in zip('CDEFGH', ('ym', 'ys', 'pt', 'pb', 'pr', 'px_'), [PCT2] * 6): put(re_, f'{c}{r}', f'={vr(k, q)}', f, bold=c in 'CH')
    put(re_, f'I{r}', f"={vr(k, 'own')}", PCT2); put(re_, f'J{r}', f'=C{r}-I{r}', '+0.00%;-0.00%;0.00%'); put(re_, f'K{r}', f"={vr(k, 'value')}", '0.0'); put(re_, f'L{r}', f"={vr(k, 'cover')}", MULT); put(re_, f'M{r}', f"={vr(k, 'be')}", PCT)
    put(re_, f'N{r}', f'=Stress!G{S_[k]}', PCT); put(re_, f'O{r}', f"={vr(k, 'size')}/{vr(k, 'mw')}", NUM); RS[k] = r; r += 1
put(re_, f'A{r}', 'Mean', bold=True); total(re_, r)
for c in 'CDEFGH': put(re_, f'{c}{r}', f'=AVERAGE({c}{e0}:{c}{r - 1})', PCT2, bold=True)
RM = r; r += 2
for q in (('Yield', 'the return to maturity at the price of 21 December 2026; Raylan Finance at its issue price'),
          ('Tenant, building and refinancing risk', 'the extra yield that would pay fairly for each risk, given what the bonds of the companies behind the rent already charge for their failure'),
          ('Not explained', 'the rest of the yield: pay for what the model leaves out, or for risks lenders judge larger than it does'),
          ("Yield of the backer's own bonds", 'mean of its ordinary bonds due 2030-2032 (Credit)'),
          ('Loss in one bad year', 'CoreWeave, Fluidstack and Anthropic all fail in late 2027, into a glut (Stress)')):
    put(re_, f'A{r}', q[0], wrap=True); across(re_, r, 2, q[1], italic=True, color=GREY); r += 1

# ------------------------------------------------------------------ Checks
ck, r = sheet('Checks', 'Checks', 'Each line tests one thing; OK means it holds', ['src', 'link'], [80, 14, 14, 12, 12], PALE)
heads(ck, r, ['Test', 'Figure', 'Should be', 'Allowed gap', 'Result']); r += 1; c0 = r
def chk(label, a, z, tol, fmt=NUM2):
    global r
    put(ck, f'A{r}', label, wrap=True); put(ck, f'B{r}', a, fmt); put(ck, f'C{r}', z, fmt); put(ck, f'D{r}', tol, '0.000', color=BLACK); put(ck, f'E{r}', f'=IF(ABS(B{r}-C{r})<=D{r},"OK","CHECK")', align='right'); r += 1
for b in B:
    k = b['key']; chk(f"{b['name']}: the parts of the yield add up to the yield", f"={vr(k, 'ys')}+{vr(k, 'pt')}+{vr(k, 'pb')}+{vr(k, 'pr')}+{vr(k, 'px_')}", f"={vr(k, 'ym')}", 1e-6, '0.0000%')
for b in B:
    k = b['key']; chk(f"{b['name']}: losses and value add up to the certain value", f"=({vr(k, 'value')}*{b['size']}/100+{vr(k, 'ai')})/{vr(k, 'safe')}+0", f"=({vr(k, 'exp')}+{vr(k, 'rt')}+{vr(k, 'rb')}-{vr(k, 'rf')})/{vr(k, 'safe')}", 1e-9, '0.0000')
chk('APLD ComputeCo 4: coverage in 2028, against 1.15x in its financial summary (at an 8.25% coupon)', f"={vr('cc4', 'dscr28')}", 1.15, .05)
chk('APLD ComputeCo 3: coverage in 2028, against 1.19x in its financial summary (at a 7.5% coupon)', f"={vr('cc3', 'dscr28')}", 1.19, .07)
chk("CSDC Finance I: coverage in 2029, against the 1.275x its indenture targets", f"={vr('clsk', 'dscr29')}", 1.275, .05)
chk('Stingray Compute: coverage in 2029, against the 1.25x its indenture targets', f"={vr('sting', 'dscr29')}", 1.25, .05)
chk("APLD ComputeCo: coverage in 2029, against Fitch's average of 1.26x for 2026-2036, on a slower repayment after 2030", f"={vr('cc1', 'dscr29')}", 1.26, .25)
chk("Cipher Compute: coverage in 2029, against Fitch's average of 1.20x for 2026-2035", f"={vr('barber', 'dscr29')}", 1.20, .10)
chk('Yearly chances of the three endings after a tenant failure add up to 1', f"=Valuation!{A['wA']}+Valuation!{A['wB']}+Valuation!{A['wC']}", 1, 1e-9)
JNK = {'helios': (19592269.74, 22086000), 'corz': (18729314.04, 20044000), 'cc1': (15348211.64, 15014000), 'wulf': (20394732.84, 20087000), 'cc2': (11583294.84, 12636000)}
SPHY = {'helios': (25217307.43, 28427000), 'corz': (22989289.23, 24603000), 'cc1': (16707817.44, 16344000), 'wulf': (21902483.04, 21572000), 'cc2': (13256254.09, 14461000)}
for k in JNK:
    nm = next(b['name'] for b in B if b['key'] == k); chk(f'{nm}: price in one State Street fund, against the other (market value / par value)', f'={JNK[k][0]}/{JNK[k][1]}*100', f'={SPHY[k][0]}/{SPHY[k][1]}*100', .01, '0.000')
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
    ('The group', 'Thirteen sets of notes with $31.0bn of principal, sold in dollars between October 2025 and December 2026: those of their kind found whose contract, tenant and price are all public. Edged Compute is priced but not valued, since its contract is private. Two sets sold by Hut 8 are investment grade and repaid in full from rent, so they are left out'),
    ('CoreWeave', 'Rents computing power to AI companies. It pays the rent behind four of the thirteen sets'),
    ('Fluidstack; Anthropic', 'An AI computing company and an AI developer, neither with a public credit rating. Google backs their rent once the buildings are delivered')])
group('How the valuation works', [
    ('1. What could go wrong', 'The tenant and its backer stop paying, the site is never finished, or the balance cannot be refinanced at maturity'),
    ('2. How likely', "The yearly chance that a tenant fails is read from the price of its own bonds on the same day. An unfinished site is treated as a single-B company, since lenders then rely on the developer"),
    ('3. What is left', 'A site whose tenant has failed keeps its lease, is re-let at the market rent, or is re-let in a glut. The market rent is the mean of the leases in the group signed by Amazon, Meta and Oracle'),
    ('4. Value and pay', 'Expected payments are discounted at Treasury yields, since the chances taken from bond prices already include what investors charge for risk (Jarrow and Turnbull, Journal of Finance, 1995). The yield above Treasuries is then split among the three risks and a remainder')])
group('Terms', [
    ('Notes', 'bonds; senior secured notes have first claim on the site, the lease and the accounts of the issuer'),
    ('Indenture', 'the contract between the issuer and the holders of its notes'),
    ('Backer', 'the company whose promise finally stands behind the rent: the tenant itself, its parent or Google'),
    ('Computing load (MW)', 'the electrical power reserved for the computers themselves, the measure by which data centers are leased'),
    ('Cash available for debt payments', 'rent less running costs, land rent and upkeep'),
    ('Glut', 'more data centers than tenants want, so that an empty site waits longer and earns less')])
group('Sheets', [('Results', 'yield, its parts and the main tests for each set of notes'), ('Valuation', 'assumptions, then one block for each set of notes'), ('Stress', 'one bad year, concentration by backer, and the money due in 2030 and 2031'), ('Credit', "Treasury yields and the bonds of the companies behind the rent"), ('Rents', 'cash per kW at each site and the market rent'), ('Bonds', 'terms, status and documents'), ('Checks', 'tests of the model')], link=True)
band(bg, r, 'Colour code'); r += 1
for k_ in ('src', 'key', 'link', None): put(bg, f'A{r}', LEGEND[k_][0].split(':')[0], fill=LEGEND[k_][1]); put(bg, f'B{r}', LEGEND[k_][0].split(': ')[1]); r += 1
r += 1
group('Notation', [('$m; $bn', 'millions and billions of US dollars'), ('MW; kW', 'megawatts and kilowatts; 1 MW is 1,000 kW'), ('BB; B; single-B', 'credit ratings below investment grade, B being the weaker'), ('CBRE; Fitch; ICE BofA', 'a property adviser; a credit rating agency; a family of bond indices')])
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
            if c.alignment.vertical != 'center': c.alignment = Alignment(wrap_text=c.alignment.wrap_text, horizontal=c.alignment.horizontal, vertical='center')
wb._sheets = [wb[n] for n in ('Background', 'Results', 'Valuation', 'Stress', 'Credit', 'Rents', 'Bonds', 'Checks')]
wb.save(OUT)
import json
json.dump(dict(V=V, RS=RS, RM=RM, S=S_, ST=ST, BEH=BEH, w0=w0, RENT=RENT, MKT=MKT, OWN=OWN, SPR=SPR, A=A, INT=INT, CK=CK), open(os.path.join(os.path.dirname(OUT), 'refs.json'), 'w'))
print('saved', OUT)
