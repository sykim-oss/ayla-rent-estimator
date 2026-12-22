import sys, json, statistics as st, openpyxl, datetime
wb=openpyxl.load_workbook(sys.argv[1],data_only=True); q=wb['조회']
D=json.load(open(sys.argv[2],encoding='utf-8'))['deals']
dongs={'성수동1가','성수동2가','송정동'}
def py(m): return round(m/3.3058,1)
sel=[x for x in D if x['dong'] in dongs and x['kind']=='오피스텔' and x['gu']=='성동구']
noc=[(x['rent']+x['dep']*0.005)/py(x['m2']) for x in sel]
band=sorted(n for x,n in zip(sel,noc) if 10.5<=x['m2']<=19.5)
k=int(len(band)*0.2)//2; tm=st.mean(band[k:len(band)-k]) if band else 0
allm=st.mean(noc); u=4.5
exp={'C26':len(band),'D26':len(noc),'C27':st.mean(band),'D27':allm,'C28':st.median(band),'D28':st.median(noc),'C29':tm,'D29':allm,
 'C30':tm*u,'D30':allm*u,'C31':tm*u*1.2,'D31':allm*u*1.9,'C32':tm*u*1.2*150,'D32':allm*u*1.9*150,'C35':tm*u,'D35':allm*u*1.6,'D36':allm*u*1.6*150}
m=allm*u; MG=m*1.6*150; FIX=m*1.9*150
for col,p in zip('CDEF',(0,.15,.3,.45)):
    sp=m*1.6*(1+p); rev=sp*150*.95; ll=MG+.5*max(0,rev-MG)
    exp.update({f'{col}48':sp,f'{col}49':rev,f'{col}50':ll,f'{col}51':rev-ll,f'{col}52':rev-FIX})
for col,p in zip('CDE',(.6,.9,1.2)): exp.update({f'{col}44':m*(1+p),f'{col}45':m*(1+p)*150})
bad=0
for ref,x in exp.items():
    got=q[ref].value; ok=isinstance(got,(int,float)) and abs(got-x)<1e-6*max(1,abs(x)); bad+=not ok
    if not ok or ref in('C26','D26','C29','D29','C31','D31','C35','D35'): print(ref,got,round(x,3),'OK' if ok else 'FAIL')
print('C39',q['C39'].value); print('C40',q['C40'].value,'E26',q['E26'].value,'E27',q['E27'].value)
f=openpyxl.load_workbook(sys.argv[1])
for ws in f.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.data_type=='f':
                v=wb[ws.title][c.coordinate].value
                if isinstance(v,str) and v.startswith('#'): bad+=1; print('ERR',ws.title,c.coordinate,v)
print('bad',bad)
