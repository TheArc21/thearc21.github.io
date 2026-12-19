"""Independent check of the workbook: rebuilds the model in plain Python and compares every key output.
Run: python verify_model.py [path/to/attach-rate-planning-model.xlsx]
Needs openpyxl. The workbook must have saved values (open and save it in Excel once if you edited it)."""
from openpyxl import load_workbook
from decimal import Decimal, ROUND_HALF_UP
import math
import sys, os
PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), 'attach-rate-planning-model.xlsx')
wb = load_workbook(PATH, data_only=True)
MC = ['C','D','E','F','G','H']
def row(ws, r): return [wb[ws][f'{c}{r}'].value for c in MC]
def rnd(x): return int(Decimal(str(x)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
# ---- independent model
req = {'A':[1500,1600,1700,1650,1600,1550],'B':[150,180,210,240,270,300]}
pri = {'A':[1600,1650,1700,1700,1650,1600],'B':[140,160,190,220,250,280]}
bld = {'A':[1750]*6,'B':[160,170,190,220,250,290]}
bi0 = {'A':200,'B':10}; tgt={'A':0.10,'B':0.05}; mixc={'A':0.5,'B':0.7}; mixp={'A':0.6,'B':0.75}
asp = {'A':300000,'B':3500000}
skus=['NIC-F1','NIC-F2','SW-F1','SW-F2','XCVR','CBL']
aasp=dict(zip(skus,[1500,1800,40000,45000,800,2000])); abi=dict(zip(skus,[2000,600,60,40,3000,300]))
asup={'NIC-F1':[15200,16500,18400,20000,21400,22800],'NIC-F2':[8800,9400,10200,10800,13000,14500],'SW-F1':[470,500,550,600,640,690],
      'SW-F2':[300,330,360,375,390,400],'XCVR':[46000,52000,56000,60000,65000,69000],'CBL':[1850,2000,2150,2150,2150,2200]}
bill={('A',1):[8,0,0.25,0,16,1],('A',2):[0,8,0,0.25,16,1],('B',1):[72,0,2.25,0,144,2],('B',2):[0,72,0,2.25,144,2]}
eff=lambda p,mix:[mix*bill[(p,1)][j]+(1-mix)*bill[(p,2)][j] for j in range(6)]
effc={p:eff(p,mixc[p]) for p in 'AB'}; effp={p:eff(p,mixp[p]) for p in 'AB'}
# build plan
ship={}; unmet={}
for p in 'AB':
    bi=bi0[p]; ship[p]=[]; unmet[p]=[]
    for i in range(6):
        nx = req[p][i+1] if i<5 else req[p][i]
        tei = rnd(tgt[p]*nx); rb=max(0,req[p][i]+tei-bi); pb=min(rb,bld[p][i]); sh=min(req[p][i],bi+pb)
        ship[p].append(sh); unmet[p].append(req[p][i]-sh); bi = bi+pb-sh
# attach demand
dem={s:[req['A'][i]*effc['A'][j]+req['B'][i]*effc['B'][j] for i in range(6)] for j,s in enumerate(skus)}
demp={s:[pri['A'][i]*effp['A'][j]+pri['B'][i]*effp['B'][j] for i in range(6)] for j,s in enumerate(skus)}
pos={s:[abi[s]+sum(asup[s][:i+1])-sum(dem[s][:i+1]) for i in range(6)] for s in skus}
def flag(s,i):
    nx = dem[s][i+1] if i<5 else dem[s][i]
    p=pos[s][i]
    return 'SHORT' if p<0 else ('WATCH' if p<0.05*nx else ('EXCESS' if p>0.30*nx else 'OK'))
flags={s:[flag(s,i) for i in range(6)] for s in skus}
need={s:[ship['A'][i]*effc['A'][j]+ship['B'][i]*effc['B'][j] for i in range(6)] for j,s in enumerate(skus)}
cov={}
for s in skus:
    av=abi[s]+asup[s][0]; cov[s]=[]
    for i in range(6):
        if i>0: av = av - min(av, need[s][i-1]) + asup[s][i]
        cov[s].append(1 if need[s][i]==0 else min(1, av/need[s][i]))
r1=[min(cov['NIC-F1'][i],cov['SW-F1'][i],cov['XCVR'][i],cov['CBL'][i]) for i in range(6)]
r2=[min(cov['NIC-F2'][i],cov['SW-F2'][i],cov['XCVR'][i],cov['CBL'][i]) for i in range(6)]
sets={p:[math.floor(ship[p][i]*(mixc[p]*r1[i]+(1-mixc[p])*r2[i])) for i in range(6)] for p in 'AB'}
sol={p:asp[p]+sum(effc[p][j]*aasp[s] for j,s in enumerate(skus)) for p in 'AB'}
solp={p:asp[p]+sum(effp[p][j]*aasp[s] for j,s in enumerate(skus)) for p in 'AB'}
reqrev=sum(req[p][i]*sol[p] for p in 'AB' for i in range(6))
planrev=sum(sets[p][i]*sol[p] for p in 'AB' for i in range(6))
corerisk=sum((req[p][i]-ship[p][i])*sol[p] for p in 'AB' for i in range(6))
attrisk=sum((ship[p][i]-sets[p][i])*sol[p] for p in 'AB' for i in range(6))
priorrev=sum(pri[p][i]*solp[p] for p in 'AB' for i in range(6))
# ---- compare
def close(a,b,tol=1e-6): return abs(a-b) <= tol*max(1,abs(b))
errs=0
def chk(name, got, exp):
    global errs
    ok = all((close(g,e) if isinstance(e,(int,float)) else g==e) for g,e in zip(got,exp)) if isinstance(exp,list) else (close(got,exp) if isinstance(exp,(int,float)) else got==exp)
    if not ok: errs+=1
    print(('OK  ' if ok else 'FAIL'), name, got if not ok else '')
    if not ok: print('     expected', exp)
chk('SYS-A ship', row('Build Plan',12), ship['A']); chk('SYS-B ship', row('Build Plan',25), ship['B'])
chk('SYS-B unmet', row('Build Plan',26), unmet['B'])
for j,s in enumerate(skus):
    chk(f'demand {s}', row('Attach View',12+j), dem[s]); chk(f'prior {s}', row('Attach View',19+j), demp[s])
    chk(f'pos {s}', row('Attach View',43+j), pos[s]); chk(f'flag {s}', row('Attach View',50+j), flags[s])
    chk(f'need {s}', row('Attach View',59+j), need[s]); chk(f'cov {s}', row('Attach View',73+j), cov[s])
chk('sets A', row('Attach View',82), sets['A']); chk('sets B', row('Attach View',83), sets['B'])
rg=wb['Revenue Gap']
chk('req rev', rg['K26'].value, reqrev); chk('plan rev', rg['K27'].value, planrev)
chk('core risk', rg['K29'].value, corerisk); chk('attach risk', rg['K30'].value, attrisk); chk('prior rev', rg['K32'].value, priorrev)
print('errors:', errs)
print('--- story numbers ---')
print('SYS-B ship', ship['B'], 'unmet', unmet['B'], 'sum', sum(unmet['B']))
print('flags'); [print(' ', s, flags[s]) for s in skus]
print('cov NIC-F2', [round(x,3) for x in cov['NIC-F2']])
print('sets A', sets['A'], 'sets B', sets['B'])
print('sol A %.0f  B %.0f' % (sol['A'], sol['B']))
print('request $%.1fM plan $%.1fM risk $%.1fM (core $%.1fM, attach $%.1fM) pct %.2f%%  prior $%.1fM change $%.1fM' % (reqrev/1e6, planrev/1e6, (reqrev-planrev)/1e6, corerisk/1e6, attrisk/1e6, 100*(reqrev-planrev)/reqrev, priorrev/1e6, (reqrev-priorrev)/1e6))
S=wb['Summary']
for r in range(20,31):
    vals=[S[f'{c}{r}'].value for c in 'ABCDEFG']
    print(r, vals)
for r in range(6,17):
    print(r, [S[f'{c}{r}'].value for c in 'ACDE'])
al=wb['Allocation']
for r in [7,8,9,12,13,14,15,16,19,20,21,22,23,26,27,28,29,30,33,34,35,36]:
    print('AL', r, al[f'A{r}'].value, [al[f'{c}{r}'].value for c in MC+['K']])
av=wb['Attach View']
for r in range(34,40):
    print('DEC', [av[f'{c}{r}'].value for c in 'BCDEFGHI'])
