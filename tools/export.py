# /// script
# dependencies = ["openpyxl"]
# ///
"""Writes src/data/debt.json, every figure the site shows, from the workbook's results, and puts the workbook up for download."""
import json, pathlib, re, shutil, sys
import openpyxl
root = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root / 'model/scripts'))
import facts as F
wb = openpyxl.load_workbook(root / 'model/ai_data_center_debt.xlsx', data_only=True)
R = json.loads((root / 'model/refs.json').read_text()); X = json.loads((root / 'model/flex.json').read_text())
def g(sh, ref): v = wb[sh][ref.replace('$', '')].value; assert v is not None and not str(v).startswith('#'), (sh, ref, v); return v
def ref(full): return g(*full.split('!'))
assert g('Checks', R['CK']) == 0
A = {k: g('Valuation', a) for k, a in R['A'].items() if k != 'val'}
notes = []
for b in F.B:
    k = b['key']; v = lambda q: g('Valuation', R['V'][k][q]); s = R['S'][k]
    col = lambda c: g('Results', f"{c}{R['RS'][k]}")
    notes.append(dict(key=k, name=b['name'], site=b['site'], dev=b['dev'], tenant=b['tenant'], behind=b['behind'], mw=b['mw'], size=b['size'], coupon=b['coupon'], issue=b['issue'], price=b['price'],
        matures=b['mat'].isoformat(), done=b['done'].isoformat(), leaseEnd=b['lease'].isoformat(), signed=b['signed'], status=b['status'], behindNote=b['behindnote'], cashNote=b['cashnote'], repayNote=b['repaynote'], leaseNote=b['leasenote'], estimated=b['est'],
        dsra=b['dsra'], cash=[b['cash'].get(y, 0) for y in range(2027, 2032)], docs=[dict(name=n, href=F.SEC + p) for n, p in b['src']],
        **{q: v(p) for q, p in dict(yieldMarket='ym', treasury='ys', tenantPay='pt', buildingPay='pb', refiPay='pr', unexplained='px_', own='own', cover='cover', sink='be', recovery='Rmean', recoveryAtPrice='Rstar', chanceAtPrice='pstar', fail='fail', i0='i0', i1='i1', coverage='dscr29', due='due').items()},
        value=v('value'), rent=ref(R['RENT'][k]), perMw=b['size'] / b['mw'], owed28=g('Stress', f'C{s}'), siteKept=v('ek'), siteMarket=v('ew'), siteGlut=v('eg'), loss=g('Stress', f'F{s}')))
n = lambda ks, q: sum(x[q] for x in notes if x['key'] in ks) / len(ks)
cw = [x['key'] for x in notes if x['behind'] == 'CoreWeave']; st = [x['key'] for x in notes if x['behind'] != 'CoreWeave']
f = lambda o, ks: sum(o[k]['px_'] for k in ks) / len(ks)
flex = [dict(label=r['label'], coreweave=[f(r['worse'], cw), f(r['better'], cw)], strong=[f(r['worse'], st), f(r['better'], st)]) for r in X['runs'].values()]
assert abs(f(X['base'], cw) - n(cw, 'unexplained')) < 1e-6, 'run flex.py again'
out = dict(date=F.VAL.isoformat(), notes=notes, assumptions=A, market=ref(R['MKT']), credit={c: dict(yield_=g('Credit', R['OWN'][c]), spread=g('Credit', R['SPR'][c])) for c in F.CREDIT},
    index=F.INDEX, flex=flex, base=dict(coreweave=n(cw, 'unexplained'), strong=n(st, 'unexplained')), allWorse=dict(coreweave=f(X['all'], cw), strong=f(X['all'], st)),
    mean={q: sum(x[q] for x in notes) / len(notes) for q in ('yieldMarket', 'treasury', 'tenantPay', 'buildingPay', 'refiPay', 'unexplained')},
    stress=dict(owed=g('Stress', f"C{R['ST']}"), loss=g('Stress', f"F{R['ST']}")), wall=[g('Stress', f"C{R['w0'] + i}") for i in range(3)],
    support=[dict(year=y, owed=o, cover=c) for y, o, c in ((2026, 5250, 0), (2027, 5250, 1802), (2028, 5141, 5141), (2029, 5029, 5029), (2030, 4891, 4891), (2031, 4726, 4726))],
    also=[dict(name=a['name'], size=a['size'], coupon=a['coupon'], price=a['price'], note=a['note']) for a in F.ALSO])
(root / 'src/data/debt.json').write_text(json.dumps(out, indent='\t') + '\n')
shutil.copy(root / 'model/ai_data_center_debt.xlsx', root / 'public/files/ai-data-center-debt.xlsx')
print(len(notes), 'notes', out['mean'])
