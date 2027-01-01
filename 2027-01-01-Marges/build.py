import csv, random, json, xlsxwriter
from pathlib import Path
from xlsxwriter.utility import xl_col_to_name
P=Path(__file__).parent
random.seed(270101)
products=[('Alpha',120,74),('Beta',85,46),('Gamma',55,30),('Delta',165,99)]
channels=['Direct','Distribution']
rows=[]
for m in range(1,13):
 for product, pb, cb in products:
  for ch in channels:
   qb=random.randint(130,290); qa=round(qb*random.uniform(.96,1.25))
   pa=round(pb*random.uniform(.84,1.04)); ca=round(cb*random.uniform(1.02,1.18))
   rows.append([m,product,ch,qb,pb,cb,qa,pa,ca])
headers=['Mois','Produit','Canal','Volume budget','Prix budget','Coût budget','Volume réel','Prix réel','Coût réel']
with (P/'donnees.csv').open('w',newline='',encoding='utf-8') as f:
 w=csv.writer(f);w.writerow(headers);w.writerows(rows)
def measure(r):
 m,p,ch,qb,pb,cb,qa,pa,ca=r
 return [qb*pb,qa*pa,qb*(pb-cb),qa*(pa-ca),(qa-qb)*(pb-cb),qa*(pa-pb),qa*(cb-ca)]
def sums(rs): return [sum(v) for v in zip(*(measure(r) for r in rs))]
metrics=sums(rows)
out={}
for c in ['Tous']+channels:
 rs=[r for r in rows if c=='Tous' or c==r[2]]; vals=sums(rs)
 assert vals[3]-vals[2]==sum(vals[4:])
 out[c]={'totals':vals,'rates':[vals[2]/vals[0],vals[3]/vals[1]],'products':{p:sums([r for r in rs if r[1]==p]) for p,_,_ in products}}
(P/'resultats.json').write_text(json.dumps(out,indent=2))
wb=xlsxwriter.Workbook(str(P/'Excel-Marges-Volume-Prix-Cout.xlsx'))
d=wb.add_worksheet('Dashboard'); s=wb.add_worksheet('Donnees'); a=wb.add_worksheet('Calculs'); g=wb.add_worksheet('Guide')
D='#111827'; C='#0891B2'; LIGHT='#E6F4F7'; GR='#526478'; RED='#B42318'
fmt=lambda **kw: wb.add_format(kw)
title=fmt(bg_color=D,font_color='#FFFFFF',bold=True,font_size=26,valign='vcenter')
sub=fmt(bg_color=D,font_color='#BFEAF2',font_size=12,valign='vcenter')
lab=fmt(bg_color=LIGHT,font_color=GR,bold=True,font_size=10,valign='vcenter')
money=fmt(bg_color='#FFFFFF',font_color=D,bold=True,font_size=22,num_format='#,##0 "USD";[Red](#,##0) "USD"',valign='vcenter')
pct=fmt(bg_color='#FFFFFF',font_color=D,bold=True,font_size=22,num_format='0.0%',valign='vcenter')
plain=fmt(font_color=D,font_size=11,valign='vcenter')
head=fmt(bg_color=D,font_color='#FFFFFF',bold=True,valign='vcenter')
num=fmt(num_format='#,##0;[Red](#,##0)',font_color=D)
select=fmt(bg_color=LIGHT,font_color=C,bold=True,font_size=13,border=1,border_color=C)
note=fmt(font_color=GR,font_size=10,text_wrap=True,valign='vcenter')
d.hide_gridlines(2); d.set_zoom(85);d.set_column('A:L',14);d.set_row(0,32);d.set_row(1,25);d.set_row(2,24)
d.merge_range('A1:L1','CONTRÔLE DE GESTION  /  MARGES',title)
d.merge_range('A2:L2','Cas pratique  ·  2026  ·  Entreprise fictive  ·  Freddy Asiani',sub)
d.merge_range('A3:C3','Canal à analyser',lab);d.merge_range('D3:F3','Tous',select)
d.data_validation('D3',{'validate':'list','source':['Tous']+channels})
d.merge_range('G3:L3','USD  |  Volume, prix et coût unitaire',lab)
# source
extra=['CA budget','CA réel','Marge budget','Marge réelle','Effet volume','Effet prix','Effet coût']
s.add_table(0,0,len(rows),15,{'name':'Transactions','style':'Table Style Medium 2','columns':[{'header':x} for x in headers+extra]})
s.freeze_panes(1,3);s.set_column(0,2,16);s.set_column(3,15,15)
for i,r in enumerate(rows,1):
 s.write_row(i,0,r); n=i+1
 fs=[f'D{n}*E{n}',f'G{n}*H{n}',f'D{n}*(E{n}-F{n})',f'G{n}*(H{n}-I{n})',f'(G{n}-D{n})*(E{n}-F{n})',f'G{n}*(H{n}-E{n})',f'G{n}*(F{n}-I{n})']
 for j,(f,v) in enumerate(zip(fs,measure(r)),9):s.write_formula(i,j,'='+f,num,v)
a.write_row(0,0,['Produit']+extra,head);a.set_column('A:A',16);a.set_column('B:H',17)
for i,(p,_,_) in enumerate(products,1):
 a.write(i,0,p,plain); vv=sums([r for r in rows if r[1]==p]); n=i+1
 for j,v in enumerate(vv,1):
  col=xl_col_to_name(j+8)
  formula=f'=IF(Dashboard!$D$3="Tous",SUMIF(Donnees!$B$2:$B$97,$A{n},Donnees!${col}$2:${col}$97),SUMIFS(Donnees!${col}$2:${col}$97,Donnees!$B$2:$B$97,$A{n},Donnees!$C$2:$C$97,Dashboard!$D$3))'
  a.write_formula(i,j,formula,num,v)
a.write(5,0,'TOTAL',head)
for j,v in enumerate(metrics,1):
 col=xl_col_to_name(j);a.write_formula(5,j,f'=SUM({col}2:{col}5)',num,v)
a.write(7,0,'Contrôle',head);a.write_formula('B8','=E6-D6-SUM(F6:H6)',num,0)
def card(rng_label,rng_val,label,formula,v,style=money):
 d.merge_range(rng_label,label,lab);d.merge_range(rng_val,'',style);d.write_formula(rng_val.split(':')[0],formula,style,v)
d.set_row(4,23);d.set_row(5,39);d.set_row(7,23);d.set_row(8,39)
card('A5:C5','A6:C6','CA RÉEL','=Calculs!C6',metrics[1])
card('E5:G5','E6:G6','MARGE RÉELLE','=Calculs!E6',metrics[3])
card('I5:L5','I6:L6','TAUX DE MARGE RÉEL','=IFERROR(Calculs!E6/Calculs!C6,0)',metrics[3]/metrics[1],pct)
card('A8:C8','A9:C9','CA BUDGET','=Calculs!B6',metrics[0])
card('E8:G8','E9:G9','MARGE BUDGET','=Calculs!D6',metrics[2])
card('I8:L8','I9:L9','ÉCART DE MARGE','=Calculs!E6-Calculs!D6',metrics[3]-metrics[2])
d.merge_range('A11:F11','01  /  Marge réelle vs budget par produit',head)
d.merge_range('G11:L11','02  /  Décomposition de l’écart',head)
c=wb.add_chart({'type':'column'})
for nm,col,color in [('Budget','D','#9CA3AF'),('Réel','E',C)]:
 c.add_series({'name':nm,'categories':'=Calculs!$A$2:$A$5','values':f'=Calculs!${col}$2:${col}$5','fill':{'color':color},'border':{'none':True}})
c.set_legend({'position':'bottom'});c.set_y_axis({'num_format':'#,##0','major_gridlines':{'visible':True,'line':{'color':'#E2E8F0'}}});c.set_chartarea({'border':{'none':True}})
a.write_column('A10',['Volume','Prix','Coût']); 
for k,v in enumerate(metrics[4:],9): a.write_formula(k,1,f'={xl_col_to_name(k-4)}6',num,v)
c2=wb.add_chart({'type':'bar'})
c2.add_series({'name':'Effet en USD','categories':'=Calculs!$A$10:$A$12','values':'=Calculs!$B$10:$B$12','points':[{'fill':{'color':C}},{'fill':{'color':RED}},{'fill':{'color':RED}}],'data_labels':{'value':True,'num_format':'#,##0'}})
c2.set_legend({'none':True});c2.set_x_axis({'num_format':'#,##0','major_gridlines':{'visible':True,'line':{'color':'#E2E8F0'}}});c2.set_chartarea({'border':{'none':True}})
d.insert_chart('A12',c,{'x_scale':1.16,'y_scale':.95});d.insert_chart('G12',c2,{'x_scale':1.16,'y_scale':.95})
for j,(p,v) in enumerate(zip(['Effet volume','Effet prix','Effet coût'],metrics[4:])):
 cs=['A','E','I'][j];ce=['C','G','L'][j]
 card(f'{cs}27:{ce}27',f'{cs}28:{ce}28',p.upper(),f'=Calculs!{xl_col_to_name(5+j)}6',v)
d.set_row(26,22);d.set_row(27,36);d.set_row(29,26)
d.merge_range('A30:L30','Lecture : un volume favorable peut masquer une érosion du prix et une hausse du coût. Écarts positifs = favorables.',note)
d.merge_range('A31:L31','Contrôle : somme des trois effets = écart de marge. Hypothèses : taxes et charges fixes exclues. Source : données synthétiques.',note)
d.set_row(30,27);d.set_landscape();d.set_paper(9);d.fit_to_pages(1,1);d.print_area('A1:L31');d.set_margins(.2,.2,.25,.25)
g.set_column('A:A',28);g.set_column('B:B',105);g.write_row(0,0,['Champ','Définition'],head)
guide=[('Grain','1 ligne = 1 mois × 1 produit × 1 canal (96 lignes). Entièrement fictif.'),('Marge brute','CA – coûts variables directs. Pas un résultat net.'),('Effet volume','(Q réel - Q budget) × (P budget - C budget), agrégé par ligne.'),('Effet prix','Q réel × (P réel - P budget).'),('Effet coût','Q réel × (C budget - C réel).'),('Contrôle','Marge réelle - marge budget = somme des effets. Effet mix non isolé.'),('Taux de marge','Marge totale / CA total, non moyenne des pourcentages.'),('Navigation','Modifier le canal en D3 ; la vue complète et les graphiques se mettent à jour.'),('Périmètre','Données synthétiques 2026 en USD, hors taxes ; charges fixes exclues.'),('Reproduction','python build.py ; nécessite xlsxwriter.')]
for i,row in enumerate(guide,1):g.write_row(i,0,row,plain)
wb.close()
print(json.dumps(out['Tous'],ensure_ascii=False))
