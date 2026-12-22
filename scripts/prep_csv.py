"""국토부 실거래가 공개시스템 CSV(오피스텔·연립다세대·단독다가구) -> 서울 거래 목록 JSON"""
import csv, json, sys
def load(p):
    rows=list(csv.reader(open(p,encoding='utf-8')))
    hi=next(i for i,r in enumerate(rows) if r and r[0]=='NO'); h=rows[hi]
    meta=[r[0] for r in rows[:hi] if r]
    return meta,[dict(zip(h,r)) for r in rows[hi+1:] if len(r)==len(h)]
num=lambda s: float(str(s).replace(',','').strip() or 0)
out=[]
spec=[(sys.argv[1],'오피스텔','단지명','전용면적(㎡)',None),(sys.argv[2],'연립다세대','건물명','전용면적(㎡)',40),(sys.argv[3],'단독다가구',None,'계약면적(㎡)',40)]
for path,kind,namecol,areacol,maxa in spec:
    meta,R=load(path)
    for r in R:
        sgg=r['시군구']
        if not sgg.startswith('서울특별시'): continue
        m2=num(r[areacol])
        if not m2 or (maxa and m2>maxa): continue
        parts=sgg.split()
        ym=r['계약년월']; d=int(r['계약일'] or 1)
        out.append(dict(type=r['전월세구분'],name=(r[namecol] if namecol else '') or kind,addr=(sgg+' '+r['번지']).strip(),
            road=r.get('도로명',''),date=f"{ym[:4]}-{ym[4:]}-{d:02d}",m2=m2,dep=num(r['보증금(만원)']),rent=num(r['월세금(만원)']),
            kind=kind,contract=r['계약구분'],gu=parts[1],dong=parts[2] if len(parts)>2 else '',lat=None,lng=None))
json.dump(dict(source='국토교통부 실거래가 공개시스템 전월세 CSV (서윤님 제공, 2026-12-22 내려받음): 오피스텔 전체, 연립다세대·단독다가구 40㎡ 이하, 서울',
               period='2026-11-23 ~ 2026-12-22',updated='2026-12-22',deals=out),open(sys.argv[4],'w',encoding='utf-8'),ensure_ascii=False)
import collections; print(len(out),collections.Counter(o['kind'] for o in out),collections.Counter(o['type'] for o in out))
