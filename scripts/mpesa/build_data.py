import json, glob, sys, re, datetime, calendar, xlsxwriter
Y=sys.argv[1]; OUT=sys.argv[2]; YEAR=2000+int(Y)
pages=[]
for f in sorted(glob.glob(f'/home/user/mp/a{Y}_*.json')): pages+=json.load(open(f))
pages.sort(key=lambda p:p['n'])
COLS=[36.0,105.73,175.47,280.07,349.8,419.53,489.27,559.0]
def ci(x): return min(range(8),key=lambda k:abs(COLS[k]-x))
rows=[]; summ={}
for pg in pages:
    rects=pg['rects']
    # table row groups: rects whose x-span matches a single table column
    groups={}
    for i,r in enumerate(rects):
        x0,y0,x1,y1=r['b']; a=ci(x0); b=ci(x1)
        if abs(COLS[a]-x0)<1.5 and abs(COLS[b]-x1)<1.5 and b==a+1:
            groups.setdefault((round(y0,1),round(y1,1)),{})[a]=i
    segs_by_r={}
    for s in pg['segs']:
        if s['rid']>=0: segs_by_r.setdefault(s['rid'],[]).append(s)
    for key in sorted(groups):
        g=groups[key]
        if len(g)!=7: continue
        vals=[]
        for c in range(7):
            ss=sorted(segs_by_r.get(g[c],[]),key=lambda s:s['top'])
            parts=[''.join(t for t,_ in s['runs']) for s in ss]
            sep='' if c==0 else ' '
            vals.append(sep.join(parts).strip())
        if vals[0]=='Receipt No.': continue
        rows.append((pg['n'],vals))
    if pg['n']==1:
        for s in pg['segs']:
            t=''.join(x for x,_ in s['runs'])
            m=re.match(r'Total Transactions:\s*([\d,]+)',t)
            if m: summ['count']=int(m.group(1).replace(',',''))
        tot=[ ''.join(x for x,_ in s['runs']) for s in pg['segs'] if s['rid']>=0 and abs(s['top']-231.0)<1.5]
        summ['tot']=tot
def num(s):
    s=s.replace(',','').strip(); return float(s) if s else 0.0
rec=[]
for pn,v in rows:
    dt=datetime.datetime.strptime(v[1],'%Y-%m-%d %H:%M:%S')
    rec.append({'page':pn,'rcpt':v[0],'dt':dt,'det':v[2],'st':v[3],'pi':num(v[4]),'wd':num(v[5]),'bal':num(v[6])})
n=len(rec)
breaks=0
for i in range(n-1):
    if round(rec[i+1]['bal']+rec[i]['pi']-rec[i]['wd']-rec[i]['bal'],2)!=0: breaks+=1
opening=round(rec[-1]['bal']-rec[-1]['pi']+rec[-1]['wd'],2)
closing=rec[0]['bal']
tpi=round(sum(r['pi'] for r in rec),2); twd=round(sum(r['wd'] for r in rec),2)
print('rows',n,'expected',summ.get('count'),'pdf totals',summ.get('tot'),'paid in',tpi,'withdrawn',twd,'opening',opening,'closing',closing,'breaks',breaks)
GREEN='#43B02A'
wb=xlsxwriter.Workbook(OUT)
base={'font_name':'Century Gothic','font_size':9}
def fm(**k): d=dict(base); d.update(k); return wb.add_format(d)
H=fm(bold=True,font_color='#FFFFFF',bg_color=GREEN,border=1,border_color=GREEN,text_wrap=True,valign='vcenter',align='center')
T=fm(border=1,border_color='#D9D9D9',valign='top')
W=fm(border=1,border_color='#D9D9D9',valign='top',text_wrap=True)
D=fm(border=1,border_color='#D9D9D9',valign='top',num_format='yyyy-mm-dd hh:mm:ss')
N=fm(border=1,border_color='#D9D9D9',valign='top',num_format='#,##0.00;[Red]-#,##0.00')
C=fm(border=1,border_color='#D9D9D9',valign='top',align='center')
TT=fm(bold=True,font_size=14,font_color=GREEN); L=fm(bold=True); LN=fm(bold=True,num_format='#,##0.00;[Red]-#,##0.00'); LI=fm(bold=True,num_format='#,##0')
S=fm(italic=True,font_size=8,font_color='#595959')
ws=wb.add_worksheet('Transactions')
first=7; last=first+n-1
ws.write('A1',f'BLUEWAVE MULTISUPPLIES LTD 1 - M-PESA Merchant Account, Shortcode 6377016 - Statement 1 Jan {YEAR} to 31 Dec {YEAR}',TT)
ws.write('A2','Rows are in the same order as the statement (newest first). Balance Check compares each balance with the older row below it plus Paid In minus Withdrawn.',S)
ws.write('A3','Opening balance (derived)',L); ws.write_formula('C3',f'=ROUND(G{last}-E{last}+F{last},2)',LN,opening)
ws.write('A4','Closing balance',L); ws.write_formula('C4',f'=G{first}',LN,closing)
ws.write('D3','Total Paid In',L); ws.write_formula('E3',f'=SUM(E{first}:E{last})',LN,tpi)
ws.write('D4','Total Withdrawn',L); ws.write_formula('E4',f'=SUM(F{first}:F{last})',LN,twd)
ws.write('F3','Computed closing',L); ws.write_formula('G3','=C3+E3-E4',LN,round(opening+tpi-twd,2))
ws.write('F4','Difference',L); ws.write_formula('G4','=ROUND(C4-G3,2)',LN,round(closing-(opening+tpi-twd),2))
ws.write('H3','Transactions',L); ws.write_formula('I3',f'=COUNTA(A{first}:A{last})',LI,n)
nb=sum(1 for i in range(n-1) if round(rec[i+1]['bal']+rec[i]['pi']-rec[i]['wd']-rec[i]['bal'],2)!=0)
ws.write('H4','Rows flagged CHECK',L); ws.write_formula('I4',f'=COUNTIF(I{first}:I{last},"CHECK")',LI,nb)
hdr=['Receipt No.','Completion Time','Details','Transaction Status','Paid In','Withdrawn','Balance','Statement Page','Balance Check']
ws.write_row(first-2,0,hdr,H); ws.set_row(first-2,28)
for i,r in enumerate(rec):
    x=first-1+i; er=x+1
    ws.write_string(x,0,r['rcpt'],T); ws.write_datetime(x,1,r['dt'],D); ws.write_string(x,2,r['det'],W); ws.write_string(x,3,r['st'],T)
    ws.write_number(x,4,r['pi'],N); ws.write_number(x,5,r['wd'],N); ws.write_number(x,6,r['bal'],N); ws.write_number(x,7,r['page'],C)
    prev = f'G{er+1}' if i<n-1 else '$C$3'
    ok = 'OK' if (i==n-1 or round(rec[i+1]['bal']+r['pi']-r['wd']-r['bal'],2)==0) else 'CHECK'
    ws.write_formula(x,8,f'=IF(ROUND({prev}+E{er}-F{er}-G{er},2)=0,"OK","CHECK")',C,ok)
ws.set_column('A:A',13); ws.set_column('B:B',19); ws.set_column('C:C',48); ws.set_column('D:D',15); ws.set_column('E:G',15); ws.set_column('H:H',9); ws.set_column('I:I',12)
ws.freeze_panes(first-1,0); ws.autofilter(first-2,0,last-1,8)
ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1,0); ws.repeat_rows(first-2)
# monthly
ms=wb.add_worksheet('Monthly Summary')
ms.write('A1',f'BLUEWAVE MULTISUPPLIES LTD 1 - M-PESA Monthly Summary {YEAR} (KES)',TT)
ms.write('A2','All figures are formulas linked to the Transactions sheet, grouped by completion time.',S)
mh=['Month','Opening Balance','Paid In','Withdrawn','Net Movement','Month-End Balance','Transactions','Check']
ms.write_row(3,0,mh,H); ms.set_row(3,30)
MD=fm(border=1,border_color='#D9D9D9',num_format='mmmm yyyy',align='left'); MN=fm(border=1,border_color='#D9D9D9',num_format='#,##0.00;[Red]-#,##0.00;"-"'); MI=fm(border=1,border_color='#D9D9D9',num_format='#,##0',align='center')
TL=fm(bold=True,bg_color='#E8F5E3',top=2,top_color=GREEN,bottom=1,bottom_color=GREEN); TN=fm(bold=True,bg_color='#E8F5E3',top=2,top_color=GREEN,bottom=1,bottom_color=GREEN,num_format='#,##0.00;[Red]-#,##0.00;"-"'); TI=fm(bold=True,bg_color='#E8F5E3',top=2,top_color=GREEN,bottom=1,bottom_color=GREEN,num_format='#,##0',align='center')
A=f'Transactions!$B${first}:$B${last}'; E=f'Transactions!$E${first}:$E${last}'; Fr=f'Transactions!$F${first}:$F${last}'; G=f'Transactions!$G${first}:$G${last}'
ob=opening
for m in range(1,13):
    r=3+m; er=r+1
    ms_=datetime.datetime(YEAR,m,1); me=datetime.datetime(YEAR,m,calendar.monthrange(YEAR,m)[1],23,59,59)
    sel=[x for x in rec if ms_<=x['dt']<=me]
    pi=round(sum(x['pi'] for x in sel),2); wd=round(sum(x['wd'] for x in sel),2)
    upto=[x for x in rec if x['dt']<=me]; cb=upto[0]['bal'] if upto else ob
    crit=f'{A},">="&$A{er},{A},"<"&EDATE($A{er},1)'
    ms.write_datetime(r,0,ms_,MD)
    ms.write_formula(r,1,'=Transactions!$C$3' if m==1 else f'=F{er-1}',MN,ob)
    ms.write_formula(r,2,f'=SUMIFS({E},{crit})',MN,pi)
    ms.write_formula(r,3,f'=SUMIFS({Fr},{crit})',MN,wd)
    ms.write_formula(r,4,f'=C{er}-D{er}',MN,round(pi-wd,2))
    ms.write_formula(r,5,f'=IFERROR(INDEX({G},MATCH(1,INDEX(({A}<EDATE($A{er},1))*1,0),0)),B{er})',MN,cb)
    ms.write_formula(r,6,f'=COUNTIFS({crit})',MI,len(sel))
    ms.write_formula(r,7,f'=IF(ROUND(B{er}+E{er}-F{er},2)=0,"OK","CHECK")',MI,'OK' if round(ob+pi-wd-cb,2)==0 else 'CHECK')
    ob=cb
ms.write(16,0,f'Total {YEAR}',TL)
ms.write_formula(16,1,'=B5',TN,opening); ms.write_formula(16,2,'=SUM(C5:C16)',TN,tpi); ms.write_formula(16,3,'=SUM(D5:D16)',TN,twd)
ms.write_formula(16,4,'=SUM(E5:E16)',TN,round(tpi-twd,2)); ms.write_formula(16,5,'=F16',TN,closing); ms.write_formula(16,6,'=SUM(G5:G16)',TI,n)
ms.write_formula(16,7,'=IF(ROUND(B17+E17-F17,2)=0,"OK","CHECK")',TL,'OK')
tot=summ.get('tot',[])
pdfpi=num(tot[1]) if len(tot)>1 else 0; pdfpo=num(tot[2]) if len(tot)>2 else 0
ms.write('A19','Statement summary (page 1): Total Paid In',L); ms.write_number('F19',pdfpi,LN)
ms.write('A20','Statement summary (page 1): Total Paid Out',L); ms.write_number('F20',pdfpo,LN)
ms.write('A21','Difference Paid In (transactions vs summary)',L); ms.write_formula('F21','=ROUND(C17-F19,2)',LN,round(tpi-pdfpi,2))
ms.write('A22','Difference Paid Out (transactions vs summary)',L); ms.write_formula('F22','=ROUND(D17-F20,2)',LN,round(twd-pdfpo,2))
ms.write('A23','Statement summary (page 1): Total Transactions',L); ms.write_number('F23',summ.get('count',0),LI)
ms.set_column('A:A',18); ms.set_column('B:F',19); ms.set_column('G:G',13); ms.set_column('H:H',10)
ms.freeze_panes(4,1); ms.set_landscape(); ms.set_paper(9); ms.fit_to_pages(1,1); ms.hide_gridlines(2); ms.print_area('A1:H23')
ms.activate()
wb.close()
for m in range(1,13):
    ms_=datetime.datetime(YEAR,m,1); me=datetime.datetime(YEAR,m,calendar.monthrange(YEAR,m)[1],23,59,59)
    sel=[x for x in rec if ms_<=x['dt']<=me]
    print(m,round(sum(x['pi'] for x in sel),2),round(sum(x['wd'] for x in sel),2),len(sel))
