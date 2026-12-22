"""Changes one judgement at a time in the built workbook and writes how the yields change: flex.py <xlsx> <out.json>"""
import json, os, sys
from xlcalc import Book, Err
from facts import B
p, out = sys.argv[1:3]; R = json.load(open(os.path.join(os.path.dirname(p), 'refs.json')))
def cell(ref): 
    import re; from openpyxl.utils import column_index_from_string as ci
    m = re.match(r'\$?([A-Z]+)\$?(\d+)', ref); return int(m[2]), ci(m[1])
base = Book(p)
def run(changes, mkt=1.0):
    b = Book.__new__(Book); b.wb = base.wb; b.cells = dict(base.cells); b.memo = {}; b.busy = set()
    for k, v in changes.items(): b.cells[('Valuation', *cell(R['A'][k]))] = v
    if mkt != 1: sh, ref = R['MKT'].split('!'); b.cells[(sh, *cell(ref))] = base.v(sh, ref) * mkt
    o = {}
    for x in B:
        V = R['V'][x['key']]; o[x['key']] = {q: b.v('Valuation', V[q]) for q in ('ym', 'yv', 'pt', 'pb', 'pr', 'px_', 'value', 'Rmean', 'Rstar', 'pstar', 'cover', 'be')}
    checks = b.v('Checks', R['CK']); return o, checks
ib = base.v('Valuation', R['A']['ib'])
RUNS = {
    'kept': ('Chance a failed tenant\'s lease is kept: 25% or 75%, from 50%', dict(wA=.25, wB=.375), dict(wA=.75, wB=.125), 1, 1),
    'rent': ('Market rent: a quarter lower or higher', {}, {}, .75, 1.25),
    'glut': ('Rent in a glut: 40% or 80% of the market rent, from 60%', dict(cut=.4), dict(cut=.8), 1, 1),
    'wait': ('Time to re-let: half as long again, or half', dict(dB=27, dC=45), dict(dB=9, dC=15), 1, 1),
    'buyer': ('Yield a buyer of the site wants: 2 points higher or lower', dict(k=.1088), dict(k=.0688), 1, 1),
    'site': ('Chance a site is never finished: twice or half', dict(ib=ib * 2), dict(ib=ib / 2), 1, 1),
    'half': ('Recovered from an unfinished site: 40% or 80%, from 60%', dict(Rb=.4), dict(Rb=.8), 1, 1),
    'yields': ('Uncertainty of yields at maturity: 40% or 10%, from 25%', dict(sig=.4), dict(sig=.1), 1, 1)}
res = {'base': run({})[0], 'runs': {}}
for k, (lab, worse, better, mw, mb) in RUNS.items():
    a, ca = run(worse, mw); z, cz = run(better, mb); res['runs'][k] = dict(label=lab, worse=a, better=z); assert ca == cz == run({})[1], (k, ca, cz)
allw = {}; [allw.update(w) for _, w, _, _, _ in RUNS.values()]
res['all'] = run(allw, .75)[0]
json.dump(res, open(out, 'w'))
grp = {'CoreWeave': [b['key'] for b in B if b['behind'] == 'CoreWeave'], 'strong': [b['key'] for b in B if b['behind'] != 'CoreWeave']}
f = lambda o, g: sum(o[k]['px_'] for k in grp[g]) / len(grp[g]) * 100
if __name__ == '__main__':
    print('base', [round(f(res['base'], g), 2) for g in grp])
    for k, x in res['runs'].items(): print(k, 'worse', [round(f(x['worse'], g), 2) for g in grp], 'better', [round(f(x['better'], g), 2) for g in grp])
    print('all worse', [round(f(res['all'], g), 2) for g in grp], {k: round(v['px_'] * 100, 2) for k, v in res['all'].items()})
