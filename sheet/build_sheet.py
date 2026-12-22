import sys, json, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

DATA, OUT = sys.argv[1], sys.argv[2]
D=json.load(open(DATA,encoding='utf-8')); rows=D['deals']
F=lambda **k: Font(name='Arial', size=k.pop('size',10), **k)
BLUE=F(color='0000FF'); BOLD=F(bold=True); TITLE=F(bold=True,size=14); GREEN=F(color='008000')
YEL=PatternFill('solid',fgColor='FFF2CC'); HEAD=PatternFill('solid',fgColor='D9E2F3'); KEY=PatternFill('solid',fgColor='E2EFDA')
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
wb=Workbook(); q=wb.active; q.title='조회'
a=wb.create_sheet('가정'); g=wb.create_sheet('지역가중치'); d=wb.create_sheet('실거래'); h=wb.create_sheet('설명')
q.sheet_view.showGridLines=False
def put(ws,ref,val,font=None,fill=None,fmt=None,align=None,border=True):
    c=ws[ref]; c.value=val
    if isinstance(val,str) and not val.startswith('='): c.data_type='s'
    c.font=font or F()
    if fill: c.fill=fill
    if fmt: c.number_format=fmt
    if align: c.alignment=align
    if border: c.border=BOX
    return c

# ---------- 가정 ----------
a.column_dimensions['B'].width=36; a.column_dimensions['C'].width=12; a.column_dimensions['D'].width=64
put(a,'B1','가정 (서윤님이 조정하는 값)',TITLE,border=False)
put(a,'B2','파란 글씨 칸이 입력값입니다. 바꾸면 조회 탭이 바로 다시 계산됩니다.',border=False)
A=[('전월세 전환율(연)',0.06,'0.0%','테라289 시트 역산: 보증금 1,000만원 = 월 5만원 (연 6%)'),
   ('절사 비율(위·아래 각각)',0.10,'0%','면적대 표본의 위아래 10%씩을 빼고 평균'),
   ('최소 표본 수',5,'0','면적대 표본이 이보다 적으면 조회 탭에 경고'),
   ('평 환산 계수(㎡/평)',3.3058,'0.0000','1평 = 3.3058㎡'),
   ('고정임차료 프리미엄 (전체 평균 기준)',0.90,'0%','테라289 시트: 고정임차료 = 시장가 x (1+90%)'),
   ('MG 프리미엄 (전체 평균 기준)',0.60,'0%','테라289 시트: MG = 시장가 x (1+60%)'),
   ('고정임차료 프리미엄 (면적대 기준)',0.20,'0%','제안값, 확인 필요: 북아현 검토 때 마스터리스를 같은 면적대 시세 +23%로 잡음'),
   ('MG 프리미엄 (면적대 기준)',0.00,'0%','제안값, 확인 필요: MG는 같은 면적대 시세 수준'),
   ('RS 비율 (MG 초과 매출 중 건물주 몫)',0.50,'0%','테라289 시트: MG 초과 임대매출의 50%'),
   ('공실률',0.05,'0%','테라289 시트 민감도 기준'),
   ('타겟 임대료 시나리오 1',0.60,'0%','코리빙 프리미엄'),
   ('타겟 임대료 시나리오 2',0.90,'0%','코리빙 프리미엄'),
   ('타겟 임대료 시나리오 3',1.20,'0%','코리빙 프리미엄'),
   ('판매가 민감도 1',0.00,'0%','아일라 판매가 = MG 실당 x (1+가산율). 북아현 검토는 마스터리스 +30%'),
   ('판매가 민감도 2',0.15,'0%',''),('판매가 민감도 3',0.30,'0%',''),('판매가 민감도 4',0.45,'0%','')]
put(a,'B4','항목',BOLD,HEAD); put(a,'C4','값',BOLD,HEAD); put(a,'D4','출처·메모',BOLD,HEAD)
AR={}
for i,(k,v,fmt,memo) in enumerate(A):
    r=5+i; put(a,f'B{r}',k); put(a,f'C{r}',v,BLUE,fmt=fmt); put(a,f'D{r}',memo); AR[k]=f'가정!$C${r}'
a['D5'].comment=Comment('Source: 테라289 인근 500m 오피스텔 실거래가 조사 시트 (서윤님 제공, 2026-12-22). 프리미엄·RS·공실 값도 같은 시트에서 가져옴.','Claude')
CONV,TRIM,MINN,PY=AR['전월세 전환율(연)'],AR['절사 비율(위·아래 각각)'],AR['최소 표본 수'],AR['평 환산 계수(㎡/평)']
FIXP,MGP=AR['고정임차료 프리미엄 (전체 평균 기준)'],AR['MG 프리미엄 (전체 평균 기준)']
FIXB,MGB=AR['고정임차료 프리미엄 (면적대 기준)'],AR['MG 프리미엄 (면적대 기준)']
RS,VAC=AR['RS 비율 (MG 초과 매출 중 건물주 몫)'],AR['공실률']
SC=[AR[f'타겟 임대료 시나리오 {i}'] for i in (1,2,3)]; SE=[AR[f'판매가 민감도 {i}'] for i in (1,2,3,4)]

# ---------- 지역가중치 ----------
GU=[('종로구',11110),('중구',11140),('용산구',11170),('성동구',11200),('광진구',11215),('동대문구',11230),('중랑구',11260),('성북구',11290),('강북구',11305),('도봉구',11320),('노원구',11350),('은평구',11380),('서대문구',11410),('마포구',11440),('양천구',11470),('강서구',11500),('구로구',11530),('금천구',11545),('영등포구',11560),('동작구',11590),('관악구',11620),('서초구',11650),('강남구',11680),('송파구',11710),('강동구',11740)]
for col,w in zip('ABCD',(12,14,12,52)): g.column_dimensions[col].width=w
for col,t in zip('ABCD',('구','법정동 코드(5자리)','지역 가중치','메모')): put(g,f'{col}1',t,BOLD,HEAD)
g['B1'].comment=Comment('Source: 행정표준코드관리시스템 법정동코드 앞 5자리. 국토부 실거래가 API의 LAWD_CD로 씀.','Claude')
for i,(n,c) in enumerate(GU):
    r=2+i; put(g,f'A{r}',n); put(g,f'B{r}',c,fmt='0'); put(g,f'C{r}',1.0,BLUE,fmt='0.00'); put(g,f'D{r}','')
g['D2'].value='기본값은 모두 1.00. 아일라 지점 실적(선정릉·신촌·여의)으로 맞춰 가며 조정'
GLAST=1+len(GU)

# ---------- 조회 입력 ----------
for col,w in zip('ABCDEFG',(2,36,18,18,16,16,30)): q.column_dimensions[col].width=w
put(q,'B1','아일라 가능가 조회',TITLE,border=False)
put(q,'B2','노란 칸만 입력하면 됩니다. 나머지는 자동 계산이고, 근거 거래는 실거래 탭에 있습니다. (예시: 테라289)',border=False)
put(q,'B4','입력',BOLD,HEAD); put(q,'C4','',fill=HEAD)
INP=[(5,'물건명','테라289',None),(6,'주소','서울특별시 성동구 성수동2가 아차산로5길 26',None),(7,'구','성동구',None),
     (9,'비교 지역 방식 (동/구/반경)','동',None),(10,'비교할 동 (쉼표로 구분)','성수동1가,성수동2가,송정동',None),
     (11,'함께 볼 인접 구 (구 방식·불러오기용)','광진구',None),
     (12,'실 전용면적(㎡)',15,'0.0'),(13,'세대수',150,'#,##0'),(14,'반경(m, 반경 방식)',500,'#,##0'),(15,'조회 기간(개월)',12,'0'),
     (16,'기준일',datetime.date(2026,12,22),'yyyy-mm-dd'),(17,'면적대 범위(±)',0.30,'0%'),
     (18,'계약 유형 (전체/월세/전세)','전체',None),(19,'계약 구분 (전체/신규)','전체',None),
     (20,'비교 주택 유형 (오피스텔/오피스텔+원룸형)','오피스텔',None),(21,'결과에 쓸 기준 (면적대/전체)','전체',None),
     (22,'입지 보정 (역세권 등, 기본 1.00)',1.0,'0.00')]
for r,k,v,fmt in INP: put(q,f'B{r}',k); put(q,f'C{r}',v,BLUE,YEL,fmt=fmt)
put(q,'B8','구 코드 / 지역 가중치'); put(q,'C8',f'=INDEX(지역가중치!$B$2:$B${GLAST},MATCH($C$7,지역가중치!$A$2:$A${GLAST},0))',fmt='0')
put(q,'D8',f'=INDEX(지역가중치!$C$2:$C${GLAST},MATCH($C$7,지역가중치!$A$2:$A${GLAST},0))',GREEN,fmt='0.00')
put(q,'B23','실 전용면적(평)'); put(q,'C23',f'=ROUND(C12/{PY},1)',fmt='0.0')
put(q,'D10','동 방식: 실거래 탭 L열의 동 이름과 같게',F(color='808080'),border=False)
put(q,'D14','반경 방식은 아일라 > 거리 계산 후 사용',F(color='808080'),border=False)
put(q,'D20','원룸형 = 연립다세대·단독다가구 40㎡ 이하',F(color='808080'),border=False)
q['C5'].comment=Comment('예시 값: 테라289 조사 시트(서윤님 제공)의 물건 조건. 새 물건을 볼 때 바꿔 넣으세요.','Claude')
for rr,opts in ((7,'"'+','.join(n for n,_ in GU)+'"'),(9,'"동,구,반경"'),(18,'"전체,월세,전세"'),(19,'"전체,신규"'),(20,'"오피스텔,오피스텔+원룸형"'),(21,'"면적대,전체"')):
    dv=DataValidation(type='list',formula1=opts,allow_blank=False); q.add_data_validation(dv); dv.add(f'C{rr}')

# ---------- 실거래 ----------
H=['구분','단지명','주소','계약일','면적(㎡)','보증금(만원)','월세(만원)','거리(m)','주택유형','계약구분','구','동',
   '면적(평)','환산월세(만원)','NOC(만원/㎡)','NOC(만원/평)','지역 일치','포함(기본)','포함(+면적대)','NOC 평(기본 표본)','NOC 평(면적대 표본)']
W=[6,24,30,11,9,10,9,8,10,8,9,10,8,11,10,10,8,9,9,12,13]
for i,(t,w) in enumerate(zip(H,W)):
    col=chr(65+i); d.column_dimensions[col].width=w
    put(d,f'{col}1',t,BOLD,HEAD,align=Alignment(wrap_text=True,vertical='center'))
d['A1'].comment=Comment('Source: 국토교통부 실거래가 공개시스템 전월세 CSV (서윤님 제공, 2026-12-22 내려받음), 계약일 2026-11-23~2026-12-22, 서울만. 오피스텔 4,916건 전체 + 연립다세대·단독다가구 40㎡ 이하 9,144건. 단독다가구 면적은 계약면적, 번지 일부 가림. 좌표·거리는 아일라 > 거리 계산으로 채움.','Claude')
d.freeze_panes='A2'
NROW=15000; L=NROW+1
for i in range(NROW):
    r=2+i
    if i<len(rows):
        x=rows[i]
        for col,v in zip('ABC',(x['type'],x['name'],x['addr'])):
            c=d[f'{col}{r}']; c.value=v; c.data_type='s'
        d[f'D{r}']=datetime.date.fromisoformat(x['date'])
        d[f'E{r}']=x['m2']; d[f'F{r}']=x['dep']; d[f'G{r}']=x['rent']
        for col,v in zip('IJKL',(x['kind'],x['contract'],x['gu'],x['dong'])):
            c=d[f'{col}{r}']; c.value=v; c.data_type='s'
    d[f'D{r}'].number_format='yyyy-mm-dd'
    f={'M':f'=IF($E{r}="","",ROUND($E{r}/{PY},1))',
       'N':f'=IF($E{r}="","",$G{r}+$F{r}*{CONV}/12)',
       'O':f'=IF($E{r}="","",$N{r}/$E{r})',
       'P':f'=IF($E{r}="","",$N{r}/$M{r})',
       'Q':f'=IF($E{r}="","",IF(조회!$C$9="반경",AND($H{r}<>"",N($H{r})<=조회!$C$14),IF(조회!$C$9="동",ISNUMBER(SEARCH(","&$L{r}&",",","&SUBSTITUTE(조회!$C$10," ","")&",")),ISNUMBER(SEARCH(","&$K{r}&",",","&SUBSTITUTE(조회!$C$7&","&조회!$C$11," ","")&",")))))',
       'R':f'=IF($E{r}="","",IF(AND($Q{r},$D{r}>=EDATE(조회!$C$16,-조회!$C$15),OR(조회!$C$18="전체",$A{r}=조회!$C$18),OR(조회!$C$19="전체",$J{r}=조회!$C$19),OR(조회!$C$20="오피스텔+원룸형",$I{r}="오피스텔")),1,0))',
       'S':f'=IF($R{r}=1,IF(AND($E{r}>=조회!$C$12*(1-조회!$C$17),$E{r}<=조회!$C$12*(1+조회!$C$17)),1,0),"")',
       'T':f'=IF($R{r}=1,$P{r},"")','U':f'=IF($S{r}=1,$P{r},"")'}
    for col,fm in f.items():
        c=d[f'{col}{r}']; c.value=fm
        c.number_format={'M':'0.0','N':'#,##0.0','O':'0.00','P':'0.0','T':'0.0','U':'0.0'}.get(col,'General')
def rng(col): return f'실거래!${col}$2:${col}${L}'

# ---------- 결과 ----------
put(q,'B25','결과',BOLD,HEAD); put(q,'C25','면적대 기준',BOLD,HEAD,align=Alignment(horizontal='center')); put(q,'D25','전체 평균 (기존 방식)',BOLD,HEAD,align=Alignment(horizontal='center',wrap_text=True))
out=[(26,'표본 수 (건)',f'=COUNT({rng("U")})',f'=COUNT({rng("T")})','#,##0'),
 (27,'평균 NOC (만원/평)','=IF(C26=0,0,AVERAGE('+rng("U")+'))','=IF(D26=0,0,AVERAGE('+rng("T")+'))','0.0'),
 (28,'중위 NOC (만원/평)','=IF(C26=0,0,MEDIAN('+rng("U")+'))','=IF(D26=0,0,MEDIAN('+rng("T")+'))','0.0'),
 (29,'기준 NOC (만원/평)',f'=IF(C26=0,0,TRIMMEAN({rng("U")},2*{TRIM}))','=D27','0.0'),
 (30,'시장 환산월세 (실당, 만원)','=C29*$C$23*$D$8*$C$22','=D29*$C$23*$D$8*$C$22','#,##0.0'),
 (31,'아일라 가능가: 고정임차료 (실당, 만원)',f'=C30*(1+{FIXB})',f'=D30*(1+{FIXP})','#,##0.0'),
 (32,'고정임차료 월 총액 (만원)','=C31*$C$13','=D31*$C$13','#,##0'),
 (33,'고정임차료 연 총액 (억원)','=C32*12/10000','=D32*12/10000','#,##0.0'),
 (34,'고정임차료 전용평당 NOC (만원/평)','=IF($C$23=0,0,C31/$C$23)','=IF($C$23=0,0,D31/$C$23)','0.0'),
 (35,'아일라 가능가: MG (실당, 만원)',f'=C30*(1+{MGB})',f'=D30*(1+{MGP})','#,##0.0'),
 (36,'MG 월 총액 (만원)','=C35*$C$13','=D35*$C$13','#,##0'),
 (37,'RS: MG 초과 매출 중 건물주 몫',f'={RS}',f'={RS}','0%'),
 (38,'적용 프리미엄: 고정임차료 / MG',f'=TEXT({FIXB},"0%")&" / "&TEXT({MGB},"0%")',f'=TEXT({FIXP},"0%")&" / "&TEXT({MGP},"0%")',None)]
for r,k,c1,c2,fmt in out:
    hl=r in (31,35)
    put(q,f'B{r}',k,BOLD if hl else None,KEY if hl else None)
    put(q,f'C{r}',c1,BOLD if hl else None,KEY if hl else None,fmt=fmt); put(q,f'D{r}',c2,fmt=fmt)
put(q,'E26',f'=IF(C26<{MINN},"면적대 표본이 적어요. 범위를 넓히거나 전체 평균을 함께 보세요.","")',F(color='C00000'),border=False)
put(q,'E27','=IF(D26=0,"조건에 맞는 거래가 없어요. 동 이름이나 방식을 확인해 주세요.","")',F(color='C00000'),border=False)
SEL='IF($C$21="면적대",1,2)'
put(q,'B39','한 줄 요약',BOLD,border=False)
put(q,'C39',f'=$C$5&": 고정임차료 실당 "&TEXT(INDEX(C31:D31,1,{SEL}),"#,##0")&"만원 (월 "&TEXT(INDEX(C32:D32,1,{SEL}),"#,##0")&"만원), 또는 MG 실당 "&TEXT(INDEX(C35:D35,1,{SEL}),"#,##0")&"만원 + 초과매출 "&TEXT({RS},"0%")&". 근거: "&IF($C$9="반경","반경 "&$C$14&"m",IF($C$9="동",$C$10,$C$7&" "&$C$11))&" 실거래 "&INDEX(C26:D26,1,{SEL})&"건, 기준 NOC "&TEXT(INDEX(C29:D29,1,{SEL}),"0.0")&"만원/평"',border=False)
put(q,'B40','참고: 기존 방식 가능가는 같은 면적대 시세보다',border=False)
put(q,'C40','=IF(C30=0,"","고정 "&TEXT(D31/C30-1,"+0%;-0%")&", MG "&TEXT(D35/C30-1,"+0%;-0%"))',border=False)
put(q,'B42','기존 방식 시나리오: 전체 평균 시장가 x (1+코리빙 프리미엄)',BOLD,HEAD)
for col,s in zip('CDE',SC): put(q,f'{col}42',f'={s}',BOLD,HEAD,fmt='0%')
for r,k in ((43,'시장 환산월세 (실당, 만원)'),(44,'타겟 임대료 (실당, 만원)'),(45,'월 매출 (만원, 공실 없음)')): put(q,f'B{r}',k)
for col in 'CDE':
    put(q,f'{col}43','=$D$30',fmt='#,##0.0'); put(q,f'{col}44',f'={col}43*(1+{col}$42)',fmt='#,##0.0'); put(q,f'{col}45',f'={col}44*$C$13',fmt='#,##0')
put(q,'B47','민감도: 판매가 = MG 실당 x (1+가산율), 공실 반영',BOLD,HEAD)
for j,col in enumerate('CDEF'): put(q,f'{col}47',f'={SE[j]}',BOLD,HEAD,fmt='0%')
for r,k in ((48,'아일라 판매가 (실당, 만원)'),(49,'아일라 월 매출 (만원)'),(50,'건물주 수입: MG+RS (만원)'),(51,'아일라 GP: MG+RS (만원)'),(52,'아일라 GP: 고정임차료 (만원)')): put(q,f'B{r}',k)
MGM=f'IF($C$21="면적대",$C$36,$D$36)'
for col in 'CDEF':
    put(q,f'{col}48',f'=IF($C$21="면적대",$C$35,$D$35)*(1+{col}$47)',fmt='#,##0.0')
    put(q,f'{col}49',f'={col}48*$C$13*(1-{VAC})',fmt='#,##0')
    put(q,f'{col}50',f'={MGM}+{RS}*MAX(0,{col}49-{MGM})',fmt='#,##0')
    put(q,f'{col}51',f'={col}49-{col}50',fmt='#,##0;(#,##0);"-"')
    put(q,f'{col}52',f'={col}49-IF($C$21="면적대",$C$32,$D$32)',fmt='#,##0;(#,##0);"-"')
put(q,'B54','실거래 데이터',border=False)
put(q,'C54',f'국토부 실거래가 공개시스템 CSV, 계약일 {D["period"]}, 서울 {len(rows):,}건 (오피스텔 4,916 + 원룸형 9,144)',border=False)
q.freeze_panes='A4'

# ---------- 설명 ----------
h.column_dimensions['A'].width=112
lines=['아일라 가능가 조회 시트: 계산 방식','',
'1. 환산월세 = 월세 + 보증금 x 전환율 / 12  (기본 전환율 연 6%, 보증금 1,000만원 = 월 5만원)',
'2. NOC(만원/평) = 환산월세 / 면적(평), 면적(평) = ㎡ / 3.3058 (소수 첫째 자리 반올림)',
'3. 표본: 비교 지역(동 목록, 구, 또는 반경) 안, 조회 기간 안, 계약 유형·구분·주택 유형이 맞는 거래 (실거래 탭의 포함 열)',
'4. 면적대 기준: 위 표본 중 물건 실 면적 ±30% 거래만 쓰고, 위아래 10%씩 뺀 절사평균을 기준 NOC로 씀',
'   전체 평균(기존 방식): 면적 구분 없이 단순 평균 (테라289 조사 시트와 같은 방식)',
'5. 시장 환산월세(실당) = 기준 NOC x 실 전용면적(평) x 지역 가중치 x 입지 보정',
'6. 아일라 가능가',
'   고정임차료 = 시장 환산월세 x (1 + 고정임차료 프리미엄) x 세대수',
'   MG + RS = MG(시장 환산월세 x (1 + MG 프리미엄) x 세대수) + MG 초과 매출의 50%',
'   프리미엄은 기준마다 따로 둠: 전체 평균 기준 90% / 60% (테라289 시트), 면적대 기준 20% / 0% (제안값, 확인 필요)',
'7. 민감도: 아일라 판매가 = MG 실당 x (1 + 가산율), 매출 = 판매가 x 세대수 x (1 - 공실 5%), GP = 매출 - 건물주 수입 (운영비 반영 전)',
'',
'면적대 기준을 따로 둔 이유',
'작은 호실일수록 평당 임대료가 높습니다. 테라289 조사 시트(119건)에서 20㎡ 미만 거래는 26.7만원/평, 전체 평균은 16.3만원/평이었습니다.',
'전체 평균을 4.5평 호실에 곱하면 시장가가 73만원으로 낮게 잡히고, 같은 면적대 시세 120만원과 차이가 큽니다.',
'',
'실거래 데이터',
'지금 데이터: 국토부 실거래가 공개시스템에서 내려받은 전월세 CSV, 계약일 2026-11-23~2026-12-22 (한 달), 서울만.',
'오피스텔은 전체, 원룸형(연립다세대·단독다가구)은 40㎡ 이하만 넣었습니다. 단독다가구 면적은 계약면적이고 번지 일부가 가려져 있습니다.',
'한 달치라 동 단위 표본이 적을 수 있습니다. 같은 사이트에서 기간을 12개월로 넓혀 내려받으면 그대로 바꿔 넣을 수 있습니다.',
'',
'반경 방식 쓰기 (Apps Script)',
'1. 확장 프로그램 > Apps Script에 Code.gs를 붙여넣고 저장, 시트를 새로 고치면 "아일라" 메뉴가 생깁니다.',
'2. 아일라 > 거리 계산: 물건 주소와, 조회 구·인접 구 안의 거래 주소를 좌표로 바꿔 H열(거리)을 채웁니다. 키가 필요 없습니다.',
'3. 비교 지역 방식을 "반경"으로 바꾸면 거리 기준으로 계산합니다.',
'4. (선택) 공공데이터포털 인증키가 있으면 아일라 > 실거래 불러오기로 국토부 API에서 최신 거래를 직접 받습니다.',
'',
'유의할 점',
'국토부 자료에는 동·호가 없고 주소가 법정동+지번이라, 좌표는 건물 단위로 잡힙니다.',
'갱신계약은 시세보다 낮게 잡히는 경향이 있습니다. 신규 계약만 보려면 계약 구분을 "신규"로 두세요.',
'지역 가중치는 모두 1.00으로 시작합니다. 아일라 지점 실제 판매가와 비교해 조정해 가면 됩니다.']
heads={'면적대 기준을 따로 둔 이유','실거래 데이터','반경 방식 쓰기 (Apps Script)','유의할 점'}
for i,t in enumerate(lines):
    c=h[f'A{i+1}']; c.value=t; c.data_type='s'; c.font=TITLE if i==0 else (BOLD if t in heads else F())
wb.save(OUT); print('rows',len(rows))
