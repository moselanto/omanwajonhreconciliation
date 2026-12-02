import json, glob, re, xlsxwriter
pages=[]
for f in sorted(glob.glob('/home/user/work/pages_*.json')): pages+=json.load(open(f))
pages.sort(key=lambda p:p['n'])
TB=[28.35,105.29,182.23,259.17,336.11,413.05,489.99]
lines=[]
for pg in pages:
    bylines={}
    for t in pg['runs']:
        if pg['n']==1 and t['top']<651: continue
        if t['top']>800: continue
        c=max([0]+[i for i in range(7) if TB[i]<=t['x0']+0.6])
        bylines.setdefault(t['top'],{})[c]=t['text'].strip()
    for top in sorted(bylines): lines.append((pg['n'],bylines[top]))
txns=[]; opening=closing=None; cur=None; mode=None
for pn,l in lines:
    c0=l.get(0,'')
    if re.fullmatch(r'\d{8}',c0):
        cur={'page':pn,'cols':{i:[l[i]] if i in l else [] for i in range(7)}}; txns.append(cur); mode='t'; continue
    if c0.startswith('Balance Start'): opening=l.get(1); mode='o'; continue
    if c0.startswith('Closing'): closing=l.get(1); mode='c'; continue
    if mode=='t':
        for i,v in l.items(): cur['cols'][i].append(v)
def num(s):
    s=s.replace(',','').strip()
    return float(s) if s else None
wb=xlsxwriter.Workbook('/home/user/work/Statement 2025 - Transactions Data.xlsx')
ws=wb.add_worksheet('Transactions')
H=wb.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#4A221C','border':1,'border_color':'#4A221C','text_wrap':True,'valign':'vcenter','font_name':'Arial','font_size':10})
T=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','valign':'top'})
W=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','valign':'top','text_wrap':True})
D=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','valign':'top','num_format':'yyyy-mm-dd'})
N=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','valign':'top','num_format':'#,##0.00;[Red]-#,##0.00;""'})
TT=wb.add_format({'bold':True,'font_name':'Arial','font_size':14,'font_color':'#4A221C'})
L=wb.add_format({'bold':True,'font_name':'Arial','font_size':10})
LN=wb.add_format({'bold':True,'font_name':'Arial','font_size':10,'num_format':'#,##0.00'})
OK=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','valign':'top','align':'center'})
ws.write('A1','BLUEWAVE MULTISUPPLIES - National Bank account 01020227022000 (KES) - Statement 1 Jan 2025 to 31 Dec 2025',TT)
ws.write('A2','Opening balance',L); ws.write_number('C2',num(opening),LN)
ws.write('A3','Closing balance (statement)',L); ws.write_number('C3',num(closing),LN)
n=len(txns); first=6; last=first+n-1
ws.write('E2','Total credits',L); ws.write_formula('F2',f'=SUM(F{first}:F{last})',LN)
ws.write('E3','Total debits',L); ws.write_formula('F3',f'=SUM(G{first}:G{last})',LN)
ws.write('H2','Computed closing',L); ws.write_formula('I2','=C2+F2+F3',LN)
ws.write('H3','Difference',L); ws.write_formula('I3','=ROUND(C3-I2,2)',LN)
hdr=['Booking Date','Transaction Ref','Description','Value Date','Statement Page','Credit','Debit','Balance','Balance Check']
ws.write_row(4,0,hdr,H)
import datetime
bad=0; prev=num(opening)
for k,t in enumerate(txns):
    r=first-1+k; c=t['cols']
    bd=''.join(c[0]); vd=''.join(c[3])
    def dt(s):
        try: return datetime.datetime.strptime(s,'%Y%m%d')
        except: return None
    for col,s in ((0,bd),(3,vd)):
        d=dt(s)
        if d: ws.write_datetime(r,col,d,D)
        else: ws.write_string(r,col,s,T)
    ws.write_string(r,1,''.join(c[1]),T)
    ws.write_string(r,2,' '.join(c[2]),W)
    ws.write_number(r,4,t['page'],T)
    cr=num(''.join(c[4])); db=num(''.join(c[5])); bal=num(''.join(c[6]))
    ws.write(r,5,cr if cr is not None else '',N); ws.write(r,6,db if db is not None else '',N); ws.write_number(r,7,bal,N)
    pr = 'C2' if k==0 else f'H{r}'
    ws.write_formula(r,8,f'=IF(ROUND({pr}+N(F{r+1})+N(G{r+1})-H{r+1},2)=0,"OK","CHECK")',OK)
    if round(prev+(cr or 0)+(db or 0)-bal,2)!=0: bad+=1
    prev=bal
ws.set_column('A:A',12); ws.set_column('B:B',26); ws.set_column('C:C',60); ws.set_column('D:D',12); ws.set_column('E:E',9); ws.set_column('F:H',16); ws.set_column('I:I',13)
ws.freeze_panes(5,0); ws.autofilter(4,0,last-1,8)
ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1,0); ws.repeat_rows(4)

import calendar
ms=wb.add_worksheet('Monthly Summary')
MT=wb.add_format({'bold':True,'font_name':'Arial','font_size':14,'font_color':'#4A221C'})
MS=wb.add_format({'italic':True,'font_name':'Arial','font_size':9,'font_color':'#595959'})
MH=wb.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#4A221C','border':1,'border_color':'#4A221C','text_wrap':True,'valign':'vcenter','align':'center','font_name':'Arial','font_size':10})
MD=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','num_format':'mmmm yyyy','align':'left'})
MN=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','num_format':'#,##0.00;[Red]-#,##0.00;"-"'})
MI=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','num_format':'#,##0','align':'center'})
MC=wb.add_format({'font_name':'Arial','font_size':10,'border':1,'border_color':'#D9D9D9','align':'center'})
MTL=wb.add_format({'bold':True,'font_name':'Arial','font_size':10,'bg_color':'#F2E6E3','top':2,'top_color':'#4A221C','bottom':1,'bottom_color':'#4A221C','border_color':'#4A221C'})
MTN=wb.add_format({'bold':True,'font_name':'Arial','font_size':10,'bg_color':'#F2E6E3','top':2,'top_color':'#4A221C','bottom':1,'bottom_color':'#4A221C','num_format':'#,##0.00;[Red]-#,##0.00;"-"'})
MTI=wb.add_format({'bold':True,'font_name':'Arial','font_size':10,'bg_color':'#F2E6E3','top':2,'top_color':'#4A221C','bottom':1,'bottom_color':'#4A221C','num_format':'#,##0','align':'center'})
ms.write('A1','BLUEWAVE MULTISUPPLIES - Monthly Summary 2025 (KES)',MT)
ms.write('A2','National Bank account 01020227022000. All figures are formulas linked to the Transactions sheet, grouped by booking date. Debits are shown as negative amounts, as on the statement.',MS)
hdr=['Month','Opening Balance','Credits','Debits','Net Movement','Month-End Balance','Transactions','Check']
ms.write_row(3,0,hdr,MH); ms.set_row(3,30)
R=f'Transactions!$A${first}:$A${last}'; FR=f'Transactions!$F${first}:$F${last}'; GR=f'Transactions!$G${first}:$G${last}'; HR=f'Transactions!$H${first}:$H${last}'
# python-side values for cached results
rows=[]
for t in txns:
    d=datetime.datetime.strptime(''.join(t['cols'][0]),'%Y%m%d')
    rows.append((d,num(''.join(t['cols'][4])) or 0,num(''.join(t['cols'][5])) or 0,num(''.join(t['cols'][6]))))
ob=num(opening)
for m in range(1,13):
    r=4+m-1; er=r+1
    mstart=datetime.datetime(2025,m,1); mend=datetime.datetime(2025,m,calendar.monthrange(2025,m)[1])
    sel=[x for x in rows if mstart<=x[0]<=mend]
    cr=round(sum(x[1] for x in sel),2); db=round(sum(x[2] for x in sel),2)
    upto=[x for x in rows if x[0]<=mend]; cb=upto[-1][3] if upto else ob
    ms.write_datetime(r,0,mstart,MD)
    ms.write_formula(r,1,'=Transactions!$C$2' if m==1 else f'=F{er-1}',MN,ob)
    crit=f'{R},">="&$A{er},{R},"<="&EOMONTH($A{er},0)'
    ms.write_formula(r,2,f'=SUMIFS({FR},{crit})',MN,cr)
    ms.write_formula(r,3,f'=SUMIFS({GR},{crit})',MN,db)
    ms.write_formula(r,4,f'=C{er}+D{er}',MN,round(cr+db,2))
    ms.write_formula(r,5,f'=IFERROR(LOOKUP(2,1/({R}<=EOMONTH($A{er},0)),{HR}),B{er})',MN,cb)
    ms.write_formula(r,6,f'=COUNTIFS({crit})',MI,len(sel))
    ms.write_formula(r,7,f'=IF(ROUND(B{er}+E{er}-F{er},2)=0,"OK","CHECK")',MC,'OK' if round(ob+cr+db-cb,2)==0 else 'CHECK')
    ob=cb
tr=16
ms.write(tr,0,'Total 2025',MTL)
ms.write_formula(tr,1,'=B5',MTN,num(opening))
ms.write_formula(tr,2,'=SUM(C5:C16)',MTN,round(sum(x[1] for x in rows),2))
ms.write_formula(tr,3,'=SUM(D5:D16)',MTN,round(sum(x[2] for x in rows),2))
ms.write_formula(tr,4,'=SUM(E5:E16)',MTN,round(sum(x[1]+x[2] for x in rows),2))
ms.write_formula(tr,5,'=F16',MTN,rows[-1][3])
ms.write_formula(tr,6,'=SUM(G5:G16)',MTI,len(rows))
ms.write_formula(tr,7,'=IF(ROUND(B17+E17-F17,2)=0,"OK","CHECK")',MTL,'OK')
ms.write('A19','Closing balance printed on statement',L); ms.write_formula('F19','=Transactions!$C$3',LN,num(closing))
ms.write('A20','Difference (December entries value-dated January 2026)',L); ms.write_formula('F20','=F17-F19',LN,round(rows[-1][3]-num(closing),2))
ms.set_column('A:A',16); ms.set_column('B:F',19); ms.set_column('G:G',13); ms.set_column('H:H',10)
ms.freeze_panes(4,1)
ms.set_landscape(); ms.set_paper(9); ms.fit_to_pages(1,1); ms.hide_gridlines(2)
ms.print_area('A1:H20')
ms.activate()

wb.close()
cred=sum(num(''.join(t['cols'][4])) or 0 for t in txns); deb=sum(num(''.join(t['cols'][5])) or 0 for t in txns)
print('txns',n,'opening',opening,'closing',closing,'credits',round(cred,2),'debits',round(deb,2),'computed',round(num(opening)+cred+deb,2),'balance breaks',bad,'last bal',prev)

# ---- Monthly Summary sheet (appended) ----
