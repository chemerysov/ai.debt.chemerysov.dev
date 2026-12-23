"""Changes one judgement at a time in the built workbook and writes how the yields change: flex.py <xlsx> <out.json>"""
import json, os, re, sys
from openpyxl.utils import column_index_from_string as ci
from xlcalc import Book
from facts import B
p, out = sys.argv[1:3]; R = json.load(open(os.path.join(os.path.dirname(p), 'refs.json')))
def cell(ref):
    m = re.match(r'\$?([A-Z]+)\$?(\d+)', ref); return int(m[2]), ci(m[1])
base = Book(p)
RU = R['RU'].split('!')
WHERE = {**{k: ('Valuation', a) for k, a in R['A'].items()}, 'RU': tuple(RU), 'fitx': ('Valuation', R['V']['corz']['fitx'])}
OUT = ('ym', 'yv', 'pt', 'pb', 'pr', 'px_', 'value', 'Rmean', 'Rstar', 'pstar', 'cover', 'be', 'pf', 'fail', 'sHarsh', 'sMix')
def run(changes, mkt=1.0):
    b = Book.__new__(Book); b.wb = base.wb; b.cells = dict(base.cells); b.memo = {}; b.busy = set()
    for k, v in changes.items(): sh, ref = WHERE[k]; b.cells[(sh, *cell(ref))] = v
    if mkt != 1: sh, ref = R['MKT'].split('!'); b.cells[(sh, *cell(ref))] = base.v(sh, ref) * mkt
    o = {x['key']: {q: b.v('Valuation', R['V'][x['key']][q]) for q in OUT} for x in B}
    o['_'] = dict(loss=b.v('Stress', f"G{R['ST']}"), lossMix=b.v('Stress', f"I{R['ST']}"), tenant=b.v('Results', f"G{R['RW']}"), building=b.v('Results', f"H{R['RW']}"), unexplained=b.v('Results', f"J{R['RW']}"))
    return o, b.v('Checks', R['CK'])
ib = base.v('Valuation', R['A']['ib']); vol = base.v('Valuation', R['A']['vol'])
# label, the worse end, the better end, market rent multiplied by (worse, better)
RUNS = {
    'kept': ("Chance a failed tenant's site is kept: 25% or 75%, from 50%", dict(wA=.25), dict(wA=.75), 1, 1),
    'glutp': ('Chance a failure comes in a glut: 75% or 25%, from 50%', dict(pg=.75), dict(pg=.25), 1, 1),
    'rent': ('Market rent: a quarter lower or higher', {}, {}, .75, 1.25),
    'glut': ('Rent in a glut: 40% or 80% of the market rent, from 60%', dict(cut=.4), dict(cut=.8), 1, 1),
    'wait': ('Time to re-let: half as long again, or half', dict(dB=27, dC=45), dict(dB=9, dC=15), 1, 1),
    'buyer': ('Yield a buyer of the site wants: 2 points higher or lower', dict(k=.1088), dict(k=.0688), 1, 1),
    'equip': ("Equipment CoreWeave owns at Core Scientific's sites: bought at full cost, or left behind for nothing", dict(fitx=7.8), dict(fitx=0), 1, 1),
    'recov': ("Recovered on a failed company's own bonds: 55% or 25%, from 40%", dict(RU=.55), dict(RU=.25), 1, 1),
    'site': ('Chance a site is not delivered: twice or half', dict(ib=ib * 2), dict(ib=ib / 2), 1, 1),
    'half': ('Recovered from an undelivered site: 40% or 80%, from 60%', dict(Rb=.4), dict(Rb=.8), 1, 1),
    'refi': ('Cover a new lender wants and volatility of yields: 1.30x and half as much again, or 1.00x and half', dict(cov=1.3, vol=vol * 1.5), dict(cov=1.0, vol=vol / 2), 1, 1)}
res = {'base': run({})[0], 'runs': {}}; ok = run({})[1]
for k, (lab, worse, better, mw, mb) in RUNS.items():
    a, ca = run(worse, mw); z, cz = run(better, mb); res['runs'][k] = dict(label=lab, worse=a, better=z); assert ca == cz == ok, (k, ca, cz)
allw = {}; [allw.update(w) for _, w, _, _, _ in RUNS.values()]
res['all'] = run(allw, .75)[0]
json.dump(res, open(out, 'w'))
grp = {'CoreWeave': [b['key'] for b in B if b['behind'] == 'CoreWeave'], 'strong': [b['key'] for b in B if b['behind'] != 'CoreWeave']}
f = lambda o, g: sum(o[k]['px_'] for k in grp[g]) / len(grp[g]) * 100
if __name__ == '__main__':
    print('base', [round(f(res['base'], g), 2) for g in grp], round(res['base']['_']['unexplained'] * 100, 2))
    for k, x in res['runs'].items(): print(k, 'worse', [round(f(x['worse'], g), 2) for g in grp], round(x['worse']['_']['unexplained'] * 100, 2), 'better', [round(f(x['better'], g), 2) for g in grp], round(x['better']['_']['unexplained'] * 100, 2))
    print('all worse', [round(f(res['all'], g), 2) for g in grp], {k: round(v['px_'] * 100, 2) for k, v in res['all'].items() if k != '_'})
