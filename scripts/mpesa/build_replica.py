import json, glob, sys, xlsxwriter
Y=sys.argv[1]  # '24' or '25'
OUT=sys.argv[2]
pages=[]
PFX=sys.argv[3] if len(sys.argv)>3 else 'a'
for f in sorted(glob.glob(f'/home/user/mp/{PFX}{Y}_*.json')): pages+=json.load(open(f))
pages.sort(key=lambda p:p['n'])
PT=0.75; TOP=30.0; LEFT=36.0; RIGHT=559.0; PAGE_BOTTOM=812.0
IMGS={(100,100):'/home/user/mp/qr.png',(2605,133):'/home/user/mp/banner.png',(677,409):f'/home/user/mp/stamp{Y}.png',(1269,1269):f'/home/user/mp/water{Y}.png'}
def hexc(c):
    c=(list(c)+[0,0,0])[:3]; return '#%02X%02X%02X'%tuple(max(0,min(255,int(round(float(v)*255)))) for v in c)
wb=xlsxwriter.Workbook(OUT,{'strings_to_numbers':False,'strings_to_formulas':False,'strings_to_urls':False})
fcache={}
def F(font=None,borders=(),fill=None,align='left',wrap=False):
    key=(font,tuple(sorted(borders)),fill,align,wrap)
    if key not in fcache:
        d={'font_name':'Century Gothic','valign':'top','align':align,'text_wrap':wrap,'num_format':'@'}
        if font: d['font_size']=font[0]; d['font_color']=font[1]
        for side,col in borders: d[side]=1; d[side+'_color']=col
        if fill: d['bg_color']=fill; d['pattern']=1
        fcache[key]=wb.add_format(d)
    return fcache[key]
tf={}
def TF(font):
    if font not in tf: tf[font]=wb.add_format({'font_name':'Century Gothic','font_size':font[0],'font_color':font[1]})
    return tf[font]
def merge_close(vals,tol):
    out=[]
    for v in sorted(vals):
        if not out or v-out[-1]>tol: out.append(v)
    return out
stats={'segs':0,'center':0,'right':0,'left':0}
for pg in pages:
    ws=wb.add_worksheet('Page %03d'%pg['n'])
    rects=pg['rects']; segs=pg['segs']
    # classify segments
    for s in segs:
        if s['rid']>=0:
            rx0,_,rx1,_=rects[s['rid']]['b']
        else: rx0,rx1=LEFT,RIGHT
        lg=s['x0']-rx0; rg=rx1-s['x1']; cd=abs((s['x0']+s['x1'])/2-(rx0+rx1)/2)
        if s['rid']>=0:
            if cd<1.2 and lg>3.5: al='center'
            elif rg<lg and rg<4.5: al='right'
            else: al='left'
        else:
            if cd<1.5 and lg>15: al='center'
            elif rg<4.5 and lg>15: al='right'
            else: al='left'
        s['al']=al; s['cx']=(rx0,rx1)
    xs=[LEFT,RIGHT]
    for r in rects: xs+= [r['b'][0],r['b'][2]]
    for l in pg['lines']: xs+=[l[0],l[2]]
    for s in segs:
        if s['rid']<0 and s['al']=='left': xs.append(s['x0']-2.0)
    xs=[x for x in xs if LEFT-0.5<=x<=RIGHT+0.5]
    B=merge_close(xs,1.2); B[0]=LEFT; B[-1]=RIGHT if abs(B[-1]-RIGHT)<1.5 else B[-1]
    NC=len(B)-1
    bpx=[round((b-LEFT)/PT) for b in B]
    for i in range(NC): ws.set_column_pixels(i,i,max(1,bpx[i+1]-bpx[i]))
    def cidx(x):
        i=min(range(len(B)),key=lambda k:abs(B[k]-x)); return i if abs(B[i]-x)<1.5 else None
    def cleft(x): return max([0]+[i for i in range(NC) if B[i]<=x+0.01])
    ys=[TOP]
    for r in rects: ys+=[r['b'][1],r['b'][3]]
    for l in pg['lines']: ys+=[l[1],l[3]]
    def rtop(s): return s['top']-0.23*s['runs'][0][1][0]-0.75
    # group free segments into blocks of consecutive lines
    free=sorted([s for s in segs if s['rid']<0],key=lambda s:(s['top'],s['x0']))
    blocks=[]
    for s in free:
        z=s['runs'][0][1][0]
        hit=None
        for b in blocks:
            l=b[-1]
            if abs(l['x0']-s['x0'])<1.0 and 0.5<s['top']-l['top']<1.45*z and l['al']==s['al']: hit=b
        if hit is not None: hit.append(s)
        else: blocks.append([s])
    for b in blocks: ys.append(rtop(b[0]))
    ys=[y for y in ys if TOP-0.5<=y<=PAGE_BOTTOM]
    cuts=merge_close(ys,0.7); cuts[0]=TOP
    end=max([cuts[-1]]+[s['bottom'] for s in segs]+[r['b'][3] for r in rects]+[im[3] for im in pg['imgs']])+1
    if end>cuts[-1]+0.7: cuts.append(end)
    if PAGE_BOTTOM>cuts[-1]+0.7: cuts.append(PAGE_BOTTOM)
    nrows=len(cuts)-1
    def ridx(y): return min(range(len(cuts)),key=lambda k:abs(cuts[k]-y))
    def rrow(y): return max([0]+[i for i in range(nrows) if cuts[i]<=y+0.01])
    px=[round((c-TOP)/PT) for c in cuts]
    for i in range(nrows): ws.set_row_pixels(i,max(1,px[i+1]-px[i]))
    cells={}
    def cell(r,c): return cells.setdefault((r,c),{'b':{},'fill':None})
    def hedge(y,x0,x1,col):
        k=ridx(y); c0=cidx(x0); c1=cidx(x1)
        if c0 is None or c1 is None: return
        for c in range(c0,c1):
            if k<nrows: cell(k,c)['b']['top']=col
            if k>0: cell(k-1,c)['b']['bottom']=col
    def vedge(x,y0,y1,col):
        c=cidx(x); r0=ridx(y0); r1=ridx(y1)
        if c is None: return
        for r in range(r0,r1):
            if c<NC: cell(r,c)['b']['left']=col
            if c>0: cell(r,c-1)['b']['right']=col
    for r in rects:
        x0,y0,x1,y1=r['b']
        if r['fill']:
            c0=cidx(x0);c1=cidx(x1)
            if c0 is not None and c1 is not None:
                for rr in range(ridx(y0),ridx(y1)):
                    for c in range(c0,c1): cell(rr,c)['fill']=hexc(r['fill'])
    for r in rects:
        if r['stroke']:
            x0,y0,x1,y1=r['b']; col=hexc(r['stroke'])
            hedge(y0,x0,x1,col);hedge(y1,x0,x1,col);vedge(x0,y0,y1,col);vedge(x1,y0,y1,col)
    for l in pg['lines']:
        x0,y0,x1,y1,sc,lw=l
        if abs(y1-y0)<0.6: hedge(y0,x0,x1,hexc(sc))
        elif abs(x1-x0)<0.6: vedge(x0,y0,y1,hexc(sc))
    # place text
    texts={}
    def fit(z,n,H):
        if n*1.23*z+1.0<=H: return z
        return max(5.0,int(((H-1.0)/(1.23*n))*2+1e-6)/2.0)
    # table cells: group by rect
    byr={}
    for s in segs:
        if s['rid']>=0: byr.setdefault(s['rid'],[]).append(s)
    for rid,ss in byr.items():
        rx0,ry0,rx1,ry1=rects[rid]['b']
        lines=[]
        for s in sorted(ss,key=lambda s:(s['top'],s['x0'])):
            if lines and abs(lines[-1][0]['top']-s['top'])<1.0: lines[-1].append(s)
            else: lines.append([s])
        r=ridx(ry0); rb=ridx(ry1)
        if rb<=r: rb=r+1
        H=cuts[rb]-cuts[r]
        z=lines[0][0]['runs'][0][1][0]; f=fit(z,len(lines),H)
        col=hexc(lines[0][0]['runs'][0][1][2]); al=lines[0][0]['al']
        c=cidx(rx0); c1=cidx(rx1)
        if c is None or c1 is None: c=cleft(rx0+0.5); c1=c+1
        c1=c1-1
        txt='\n'.join(' '.join(''.join(t for t,_ in s['runs']) for s in ln) for ln in lines)
        if al=='left':
            gap=lines[0][0]['x0']-B[c]
            if gap>5: 
                pad=' '*max(0,round((gap-2.5)/(0.277*f)))
                txt='\n'.join(pad+x for x in txt.split('\n'))
        texts[(r,c)]={'txt':txt,'font':(f,col),'al':al,'c1':c1,'wrap':len(lines)>1}
        stats['segs']+=len(ss); stats[al]+=1
    # free text blocks
    for bl in blocks:
        s0=bl[0]; r=rrow(rtop(s0)+0.01)
        H=cuts[r+1]-cuts[r]
        z=s0['runs'][0][1][0]; f=fit(z,len(bl),H)
        al=s0['al']
        if al=='left':
            c=cleft(s0['x0']-1.0); c1=c
            if len(bl)>1: c1=NC-1
        else:
            c=cidx(s0['cx'][0]); c1=cidx(s0['cx'][1])
            if c is None or c1 is None: c=cleft(s0['x0']-1.0); c1=c+1
            c1=c1-1
        if len(bl)==1:
            runs=[(t,(f,hexc(ff[2]))) for t,ff in s0['runs'] if t]
            if al=='left':
                gap=s0['x0']-B[c]
                if gap>5: runs[0]=(' '*max(0,round((gap-2.5)/(0.277*f)))+runs[0][0],runs[0][1])
            key=(r,c)
            if key in texts and 'runs' in texts[key]: texts[key]['runs']+=[(' ',runs[0][1])]+runs
            else: texts[key]={'runs':runs,'al':al,'c1':c1,'wrap':False,'font':runs[0][1]}
        else:
            txt='\n'.join(''.join(t for t,_ in s['runs']) for s in bl)
            texts[(r,c)]={'txt':txt,'font':(f,hexc(s0['runs'][0][1][2])),'al':al,'c1':c1,'wrap':True}
        stats['segs']+=len(bl); stats[al]+=1
    merged=set()
    for (r,c),t in sorted(texts.items()):
        ce=cells.get((r,c),{'b':{},'fill':None})
        font=t['font']
        if t['c1']>c:
            # merged range format: borders from edges
            b={}
            first=cells.get((r,c),{'b':{},'fill':None}); last=cells.get((r,t['c1']),{'b':{},'fill':None})
            for side in ('top','bottom'):
                if side in first['b']: b[side]=first['b'][side]
            if 'left' in first['b']: b['left']=first['b']['left']
            if 'right' in last['b']: b['right']=last['b']['right']
            fmt=F(font,tuple(b.items()),first['fill'],t['al'],t['wrap'])
            ws.merge_range(r,c,r,t['c1'],'',fmt)
            for cc in range(c,t['c1']+1): merged.add((r,cc))
        else:
            fmt=F(font,tuple(ce['b'].items()),ce['fill'],t['al'],t['wrap'])
        if 'txt' in t:
            ws.write_string(r,c,t['txt'],fmt); merged.add((r,c)); continue
        fonts=set(f for _,f in t['runs'])
        if len(t['runs'])>1 and len(fonts)>1:
            parts=[]
            for txt,f in t['runs']: parts+=[TF(f),txt]
            ws.write_rich_string(r,c,*parts,fmt)
        else:
            ws.write_string(r,c,''.join(x for x,_ in t['runs']),fmt)
        merged.add((r,c))
    for (r,c),ce in cells.items():
        if (r,c) in merged: continue
        ws.write_blank(r,c,None,F(None,tuple(ce['b'].items()),ce['fill']))
    for im in pg['imgs']:
        x0,top,x1,bot,src=im
        path=IMGS.get(tuple(src))
        if not path: print('unknown image',pg['n'],src); continue
        r=rrow(top+0.01); c=cleft(x0)
        ws.insert_image(r,c,path,{'x_offset':round((x0-B[c])/PT),'y_offset':round((top-cuts[r])/PT),
            'x_scale':((x1-x0)/PT)/src[0],'y_scale':((bot-top)/PT)/src[1],'object_position':3})
    ws.set_paper(9); ws.set_portrait(); ws.fit_to_pages(1,1)
    ws.set_margins(left=LEFT/72,right=0.4,top=TOP/72,bottom=0.25)
    ws.set_header('',{'margin':0}); ws.set_footer('',{'margin':0})
    ws.print_area(0,0,nrows-1,NC-1); ws.hide_gridlines(2)
    ws.ignore_errors({'number_stored_as_text':'A1:Z600'})
wb.set_properties({'title':f'M-PESA Statement 20{Y} - BLUEWAVE MULTISUPPLIES LTD 1 (Shortcode 6377016)','author':'Safaricom M-PESA'})
wb.close()
print('pages',len(pages),stats,'formats',len(fcache))
