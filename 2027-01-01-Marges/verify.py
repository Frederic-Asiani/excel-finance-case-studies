import csv,json,openpyxl
from pathlib import Path
P=Path(__file__).parent
data=list(csv.DictReader(open(P/'donnees.csv',encoding='utf-8')))
assert len(data)==96 and len({(r['Mois'],r['Produit'],r['Canal']) for r in data})==96
j=json.load(open(P/'resultats.json'))
for c in j:
 t=[0]*7
 for r in data:
  if c!='Tous' and r['Canal']!=c:continue
  q,p,k,Q,Px,K=[int(r[x]) for x in ['Volume budget','Prix budget','Coût budget','Volume réel','Prix réel','Coût réel']]
  v=[q*p,Q*Px,q*p-q*k,Q*Px-Q*K,Q*(p-k)-q*(p-k),Q*Px-Q*p,Q*k-Q*K]
  t=[a+b for a,b in zip(t,v)]
 assert t==j[c]['totals']
 assert t[3]-t[2]==sum(t[4:])
 assert j[c]['rates']==[t[2]/t[0],t[3]/t[1]]
fn=P/'Excel-Marges-Volume-Prix-Cout.xlsx'
w=openpyxl.load_workbook(fn,data_only=True)
assert [w['Calculs'].cell(6,c).value for c in range(2,9)]==j['Tous']['totals']
assert w['Calculs']['B8'].value==0
for n,x in enumerate(['A6','E6','I6','A9','E9','I9','A28','E28','I28']):
 t=j['Tous']['totals']; expect=[t[1],t[3],t[3]/t[1],t[0],t[2],t[3]-t[2],*t[4:]][n]
 assert abs(w['Dashboard'][x].value-expect)<1e-8, (x,expect,w['Dashboard'][x].value)
f=openpyxl.load_workbook(fn)
assert len(f['Dashboard']._charts)==2 and len(f['Donnees'].tables)==1 and len(f['Dashboard'].data_validations.dataValidation)==1
assert all(f['Donnees'].cell(i,10).data_type=='f' for i in range(2,98))
print('PASS - 96 unique rows, 3 filters independently computed, reconciliation verified, all default dashboard caches, 2 native charts, source table and validation')
