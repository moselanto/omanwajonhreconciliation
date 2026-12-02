import json, glob, re, xlsxwriter
from PIL import Image
im=Image.open('/home/user/logo-000.jpg'); im.save('/home/user/work/logo.png',dpi=(96,96))
pages=[]
for f in sorted(glob.glob('/home/user/work/p24_*.json')): pages+=json.load(open(f))
pages.sort(key=lambda p:p['n'])

import pdfplumber, re as _re
_w1=pdfplumber.open('/home/user/s2024.pdf').pages[0].extract_words(x_tolerance=2)
def _fix_p1(runs):
    out=[]
    for t in runs:
        if _re.search(r'^ {3,}|\S {3,}\S',t['text']) and not _re.search(r'\d+ / \d+',t['text']):
            same=[o for o in runs if o is not t and abs(o['top']-t['top'])<0.6 and o['x0']>t['x0']]
            lim=min([o['x0'] for o in same]+[1e9])
            ws_=[w for w in _w1 if abs(w['top']-t['top'])<0.6 and w['x0']>=t['x0']-0.5 and w['x0']<lim-0.5]
            ws_.sort(key=lambda w:w['x0']); grp=[]
            for w in ws_:
                if grp and w['x0']-grp[-1][-1]['x1']<0.6*t['size']: grp[-1].append(w)
                else: grp.append([w])
            for g in grp:
                n=dict(t); n['text']=' '.join(w['text'] for w in g); n['x0']=g[0]['x0']; out.append(n)
        else: out.append(t)
    return out
for _p in pages:
    if _p['n']==1: _p['runs']=_fix_p1(_p['runs'])
assert len(pages)==433, len(pages)
PT=0.75
B=[28.35,105.29,182.23,259.17,297.64,336.11,413.05,438.95,489.99,566.93]
NC=len(B)-1
TOP=28.35
def hexc(c):
    c=(list(c)+[0,0,0])[:3]
    return '#%02X%02X%02X'%tuple(int(round(float(v)*255)) for v in c)
def colidx(x):
    best=min(range(len(B)),key=lambda i:abs(B[i]-x)); return best if abs(B[best]-x)<1.2 else None
wb=xlsxwriter.Workbook('/home/user/work/Statement 2024 - Print Replica.xlsx',{'strings_to_numbers':False,'strings_to_formulas':False,'strings_to_urls':False})
# columns with pixel error diffusion
bpx=[round((b-B[0])/PT) for b in B]
fmt_cache={}
def F(key):
    if key not in fmt_cache:
        d={'font_name':'Arial','valign':'top','align':'left','text_wrap':False,'num_format':'@'}
        font,borders,fill=key[:3]
        if len(key)>3 and key[3]: d['shrink']=True
        if font:
            d['font_size']=font[0]; d['bold']=font[1]; d['font_color']=font[2]
        for side,col in borders:
            d[side]=1; d[side+'_color']=col
        if fill: d['bg_color']=fill; d['pattern']=1
        fmt_cache[key]=wb.add_format(d)
    return fmt_cache[key]
row0=0; breaks=[]; collisions=0; logo_pos=None
PAGE_H=785.19
for pg in pages:
    p1 = pg['n']==1
    ws=wb.add_worksheet('Page %03d'%pg['n'])
    last = pg['n']==len(pages)
    co = 1 if last else 0
    if last: ws.set_column_pixels(0,0,round((B[0]-2.8)/PT))
    for i in range(NC): ws.set_column_pixels(i+co,i+co,bpx[i+1]-bpx[i])
    row0=0
    ys=set([TOP])
    for r in pg['rects']:
        if r[3]-r[1]<5 and r[4] and not r[5]: continue  # tiny filled text-span boxes (page 1 header labels)
        ys.update([r[1],r[3]])
    for l in pg['lines']:
        if l[3]<=800: ys.update([l[1],l[3]])
    for t in pg['runs']: ys.add(t['top']-1.85*t['size']/10.0)
    if p1: ys.update([238.35,438.35])
    ys=sorted(y for y in ys if TOP-0.5<=y<=800)
    cuts=[]
    for y in ys:
        if not cuts or y-cuts[-1]>0.7: cuts.append(y)
    # split tall rows
    c2=[cuts[0]]
    for y in cuts[1:]:
        while y-c2[-1]>400: c2.append(c2[-1]+380)
        c2.append(y)
    cuts=c2
    def ridx(y):
        best=min(range(len(cuts)),key=lambda i:abs(cuts[i]-y)); return best
    nrows=len(cuts)-1
    cells={}  # (r,c) -> dict
    def cell(r,c): return cells.setdefault((r,c),{'b':{},'fill':None,'text':None,'font':None})
    def hedge(y,x0,x1,col):
        k=ridx(y); c0=colidx(x0); c1=colidx(x1)
        if c0 is None or c1 is None: return
        for c in range(c0,c1):
            if k<nrows: cell(k,c)['b']['top']=col
            if k>0: cell(k-1,c)['b']['bottom']=col
    def vedge(x,y0,y1,col):
        c=colidx(x); r0=ridx(y0); r1=ridx(y1)
        if c is None: return
        for r in range(r0,r1):
            if c<NC: cell(r,c)['b']['left']=col
            if c>0: cell(r,c-1)['b']['right']=col
    for r in pg['rects']:
        x0,y0,x1,y1,fill,stroke,sc,nsc,lw=r
        if fill:
            c0=colidx(x0);c1=colidx(x1)
            if c0 is not None and c1 is not None:
                for rr in range(ridx(y0),ridx(y1)):
                    for c in range(c0,c1): cell(rr,c)['fill']=hexc(nsc)
        if stroke:
            col=hexc(sc)
            hedge(y0,x0,x1,col); hedge(y1,x0,x1,col); vedge(x0,y0,y1,col); vedge(x1,y0,y1,col)
    for l in pg['lines']:
        x0,y0,x1,y1,sc,lw=l
        if y1>800: continue
        col=hexc(sc)
        if abs(y1-y0)<0.5: hedge(y0,x0,x1,col)
        elif abs(x1-x0)<0.5: vedge(x0,y0,y1,col)
    for t in pg['runs']:
        y=t['top']-1.85*t['size']/10.0
        r=ridx(y)
        c=max([0]+[i for i in range(NC) if B[i]<=t['x0']+0.6]); y_ok=(TOP-3<=t['top']<=800)
        if not y_ok: continue
        txt=t['text'].rstrip()
        resid=t['x0']-B[c]
        if resid>3: txt=' '*max(0,round((resid-1.5)/(0.278*t['size'])))+txt
        ce=cell(r,c)
        if ce['text']: collisions+=1; ce['text']+=' '+txt.strip()
        else: ce['text']=txt
        ce['font']=(round(t['size'],1),'Bold' in t['fontname'],hexc(t['color']))
    # row heights with error diffusion
    px=[round((y-TOP)/PT) for y in cuts]
    for i in range(nrows):
        ws.set_row_pixels(row0+i, max(1,px[i+1]-px[i]))
    if p1:
        k=ridx(238.35); logo_pos=(row0+k, round((31.686-B[0])/PT))
    for i in range(nrows):
        for c in range(NC):
            ce=cells.get((i,c))
            if not ce: continue
            shr=False
            if ce['text'] and ce['font'] and c+1<NC and (cells.get((i,c+1)) or {}).get('text'):
                from reportlab.pdfbase.pdfmetrics import stringWidth as _sw
                if _sw(ce['text'].rstrip(),'Helvetica-Bold' if ce['font'][1] else 'Helvetica',ce['font'][0])+1.5>B[c+1]-B[c]: shr=True
            key=(ce['font'],tuple(sorted(ce['b'].items())),ce['fill'],shr)
            if ce['text'] is not None: ws.write_string(row0+i,c+co,ce['text'],F(key))
            else: ws.write_blank(row0+i,c+co,None,F(key))
    used=px[-1]; target=round((PAGE_H-TOP)/PT)
    extra=0
    if target>used:
        ws.set_row_pixels(row0+nrows,target-used); extra=1
    row0+=nrows+extra
    # bottom rule at the page edge (original: 0.85pt black line at y=841.9 from x=28.4 to 566.9 on every page)
    a_=max(used,round((PAGE_H-TOP)/PT)); e_=int((841.85-TOP)/PT)
    if 'bfmt' not in globals(): globals()['bfmt']=wb.add_format({'bottom':1,'bottom_color':'#000000'})
    if last:
        # 'Powered by TCPDF' line: drawn with text render mode 3 (invisible) in the original, so white here (searchable, not visible)
        tp=[t for t in pg['runs'] if t['top']>830 and 'TCPDF' in t['text']]
        b_=round((838.9-TOP)/PT)
        ws.set_row_pixels(row0,b_-a_); ws.set_row_pixels(row0+1,e_-b_)
        if tp:
            ws.write_string(row0+1,0,tp[0]['text'].strip(),wb.add_format({'font_name':'Arial','font_size':1,'valign':'top','num_format':'@','font_color':'#FFFFFF'}))
        for c in range(NC): ws.write_blank(row0+1,c+co,None,bfmt)
        row0+=2
    else:
        ws.set_row_pixels(row0,e_-a_)
        for c in range(NC): ws.write_blank(row0,c,None,bfmt)
        row0+=1
    if p1:
        ws.insert_image(logo_pos[0],0,'/home/user/work/logo.png',{'x_offset':logo_pos[1],'y_offset':0,'x_scale':(200/PT)/1057,'y_scale':(200/PT)/644,'object_position':3})
    ws.set_paper(9); ws.set_portrait(); ws.fit_to_pages(1,1)
    ws.set_margins(left=(2.8 if last else 28.35)/72,right=0.25,top=28.35/72,bottom=0)
    ws.set_header('',{'margin':0}); ws.set_footer('',{'margin':0})
    ws.print_area(0,0,row0-1,NC-1+co)
    ws.hide_gridlines(2)
    ws.ignore_errors({'number_stored_as_text':'A1:Z900'})
    breaks.append(row0)
wb.set_properties({'title':'Account Statement 2024 - BLUEWAVE MULTISUPPLIES','author':'NATIONAL BANK','comments':'Print replica of statement PDF 20240110-206251-7700109826'})
wb.close()
print('sheets',len(wb.worksheets()),'pages',len(breaks),'collisions',collisions,'formats',len(fmt_cache))
