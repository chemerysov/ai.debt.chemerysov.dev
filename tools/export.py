# /// script
# dependencies = ["openpyxl"]
# ///
"""Writes src/data/debt.json, every figure the site shows, from the workbook's results, and puts the workbook up for download."""
import json, pathlib, shutil, sys
import openpyxl
root = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root / 'model/scripts'))
import facts as F
wb = openpyxl.load_workbook(root / 'model/ai_data_center_debt.xlsx', data_only=True)
R = json.loads((root / 'model/refs.json').read_text()); X = json.loads((root / 'model/flex.json').read_text())
def g(sh, ref): v = wb[sh][ref.replace('$', '')].value; assert v is not None and not str(v).startswith('#'), (sh, ref, v); return v
def ref(full): return g(*full.split('!'))
assert g('Checks', R['CK']) == 0
A = {k: g('Valuation', a) for k, a in R['A'].items() if k not in ('val', 'sd')}
FIELDS = dict(yieldMarket='ym', yieldWorst='yw', treasury='ys', tenantPay='pt', buildingPay='pb', refiPay='pr', unexplained='px_', own='own', cover='cover', sink='be', noRefi='pf', wait='ext', recovery='Rmean',
              recoveryAtPrice='Rstar', chanceAtPrice='pstar', fail='fail', i0='i0', i1='i1', coverage='dscr29', due='due', value='value', cashYield='dy', perMw='permw', leaseLeft='left',
              siteKept='ek', siteKeptGlut='ekg', siteMarket='ew', siteGlut='eg', claim='cN', claimGlut='cG', backHarsh='sHarsh', backMix='sMix')
notes = []
for b in F.B:
    k = b['key']; v = lambda q: g('Valuation', R['V'][k][q]); s = R['S'][k]
    notes.append(dict(key=k, name=b['name'], site=b['site'], dev=b['dev'], tenant=b['tenant'], behind=b['behind'], early=b['early'], mw=b['mw'], size=b['size'], coupon=b['coupon'], issue=b['issue'], price=b['price'],
        matures=b['mat'].isoformat(), done=b['done'].isoformat(), leaseEnd=b['lease'].isoformat(), call=b['call'].isoformat(), signed=b['signed'], priced=b['priced'], issueSpread=b['ispread'], rating=b['rating'],
        status=b['status'], behindNote=b['behindnote'], cashNote=b['cashnote'], repayNote=b['repaynote'], leaseNote=b['leasenote'], estimated=b['est'], equipment=b.get('fitx', 0),
        dsra=b['dsra'], cash=[b['cash'].get(y, 0) for y in range(2027, 2032)], docs=[dict(name=n, href=F.SEC + p) for n, p in b['src']],
        **{q: v(p) for q, p in FIELDS.items()}, rent=ref(R['RENT'][k]), owed=g('Stress', f'C{s}'), inBadYear=bool(g('Stress', f'F{s}')), loss=g('Stress', f'G{s}'), lossMix=g('Stress', f'I{s}'),
        yearsLeft=g('Results', f"B{R['x0'] + [x['key'] for x in sorted(F.B, key=lambda b: ('CoreWeave Google Oracle Meta Amazon'.split().index(b['behind']), b['name']))].index(k)}")))
also = []
for a in F.ALSO:
    q = R['ALSOROW'][a['name']]; c = lambda col: wb['Credit'][f'{col}{q}'].value
    also.append(dict(name=a['name'], size=a['size'], coupon=a['coupon'], price=a['price'], matures=a['mat'].isoformat(), mw=a['mw'], tenant=a['tenant'], behind=a['behind'], dev=a['dev'], note=a['note'], source=a['src'],
                     yield_=c('F'), spread=c('G'), own=c('H'), over=c('I'), perMw=a['size'] / a['mw'] if a['mw'] else None))
# The two investment-grade bonds valued the same way, and the four that are only priced.
SAFE = dict(yieldMarket='ym', treasury='ys', tenantPay='pt', buildingPay='pb', unexplained='px_', own='own', fail='fail', recovery='Rmean', coverage='dscr29', cashYield='dy', perMw='permw', value='value', backHarsh='sHarsh', backMix='sMix', i1='i1')
safe = []
for b in F.SAFE:
    k = b['key']; v = lambda q: g('Valuation', R['V'][k][q])
    safe.append(dict(key=k, name=b['name'], site=b['site'], dev=b['dev'], tenant=b['tenant'], behind=b['behind'], credit=b['credit'], mw=b['mw'], size=b['size'], coupon=b['coupon'], price=b['price'], matures=b['mat'].isoformat(),
        done=b['done'].isoformat(), leaseEnd=b['lease'].isoformat(), priced=b['priced'], issueSpread=b['ispread'], rating=b['rating'], status=b['status'], behindNote=b['behindnote'], cashNote=b['cashnote'], repayNote=b['repaynote'],
        priceNote=b['pricenote'], firstRepaid=min(b['inst']).isoformat(), **{q: v(p) for q, p in SAFE.items()}, rent=ref(R['RENT'][k])))
igp = []
for x in F.IGP:
    q = R['IGROW'][x['name']]; c = lambda col: wb['Credit'][f'{col}{q}'].value
    igp.append(dict(name=x['name'], tenant=x['tenant'], size=x['size'], coupon=x['coupon'], due=x['mat'].year, price=x['price'], note=x['note'], yield_=c('F'), spread=c('G'), own=c('H'), over=c('I'), level=x['level']))
grp = dict(coreweave=[x['key'] for x in notes if x['behind'] == 'CoreWeave'], strong=[x['key'] for x in notes if x['behind'] != 'CoreWeave'])
avg = lambda o, ks, q='px_': sum(o[k][q] for k in ks) / len(ks)
side = lambda o: dict(coreweave=avg(o, grp['coreweave']), strong=avg(o, grp['strong']), all=o['_']['unexplained'], tenant=o['_']['tenant'], building=o['_']['building'], loss=o['_']['loss'], lossMix=o['_']['lossMix'],
                      noRefi=sum(o[k]['pf'] for k in o if k != '_') / 13, notes={k: o[k]['px_'] for k in o if k != '_'})
assert abs(X['base']['_']['unexplained'] - g('Results', f"J{R['RW']}")) < 1e-9, 'run flex.py again'
w = lambda c, row='RW': g('Results', f"{c}{R[row]}")
mean = lambda row: dict(yieldMarket=w('D', row), yieldWorst=w('E', row), treasury=w('F', row), tenantPay=w('G', row), buildingPay=w('H', row), refiPay=w('I', row), unexplained=w('J', row))
out = dict(date=F.VAL.isoformat(), notes=notes, also=also, safe=safe, igPriced=igp, own10={c: g('Credit', a) for c, a in R['OWN10'].items()}, assumptions=A, market=ref(R['MKT']),
    credit={c: dict(yield_=g('Credit', R['OWN'][c]), spread=g('Credit', R['SPR'][c]), chance=ref(R['INT'][c])) for c in F.CREDIT}, index={k: dict(spread=F.INDEX[k] / 100, chance=ref(R['INT'][k])) for k in F.INDEX},
    recoveryBonds=ref(R['RU']), flex=[dict(key=k, label=r['label'], worse=side(r['worse']), better=side(r['better'])) for k, r in X['runs'].items()], base=side(X['base']), allWorse=side(X['all']),
    weighted=mean('RW'), mean=mean('RM'), fit=dict(zip(('intercept', 'slope', 'r2'), (g('Results', f'C{r}') for r in R['X']))),
    stress=dict(owed=g('Stress', f"C{R['ST']}"), loss=g('Stress', f"G{R['ST']}"), lossMix=g('Stress', f"I{R['ST']}"), by={c: dict(size=g('Stress', f'C{r}'), share=g('Stress', f'D{r}'), loss=g('Stress', f'E{r}'), lossMix=g('Stress', f'F{r}')) for c, r in R['BEH'].items()}),
    wall=[g('Stress', f"C{R['w0'] + i}") for i in range(3)],
    support=[dict(year=y, owed=o, cover=c) for y, o, c in ((2026, 5250, 0), (2027, 5250, 1802), (2028, 5141, 5141), (2029, 5029, 5029), (2030, 4891, 4891), (2031, 4726, 4726))],
    ig=[dict(x) for x in F.IG], backers=[dict(name=k, **{q: x[q] for q in ('at', 'debt', 'leases', 'leases_signed', 'cfo', 'capex', 'note', 'src')}, months=x.get('months')) for k, x in F.BACKERS.items()],
    developers=[dict(name=k, **x) for k, x in F.DEVELOPERS.items()],
    wider=dict(fed=F.MARKET['fed'][0], dcbonds=F.MARKET['dcbonds'][0], dcjunk=F.MARKET['dcjunk'][0], anthropic=F.MARKET['anthropic'][0], signed=ref(R['MK']['signed']), ig=ref(R['MK']['ig']), also=ref(R['MK']['also']), valued=ref(R['MK']['valued']),
               basket=[x[0] for x in F.MARKET['basket'][:2]], hy=[x[0] for x in F.MARKET['hy'][:2]], cds=[x[0] for x in F.MARKET['cds'][:3]], vol=F.MARKET['vol'][0]))
(root / 'src/data/debt.json').write_text(json.dumps(out, indent='\t') + '\n')
shutil.copy(root / 'model/ai_data_center_debt.xlsx', root / 'public/files/ai-data-center-debt.xlsx')
print(len(notes), 'notes', {k: round(v * 100, 2) for k, v in out['weighted'].items()})
