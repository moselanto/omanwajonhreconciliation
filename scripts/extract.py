import pdfplumber, json, sys
TB=[28.35,105.29,182.23,259.17,336.11,413.05,489.99,566.93]
def col_of(x):
    c=0
    for i,b in enumerate(TB[:-1]):
        if x>=b-0.6: c=i
    return c
S,E=int(sys.argv[1]),int(sys.argv[2])
out=[]
PDF=sys.argv[3] if len(sys.argv)>3 else '/home/user/statement.pdf'; PFX=sys.argv[4] if len(sys.argv)>4 else 'pages'
pdf=pdfplumber.open(PDF)
for pn in range(S,min(E,len(pdf.pages))):
    p=pdf.pages[pn]
    pg={'n':pn+1,'rects':[],'lines':[],'runs':[]}
    for r in p.rects:
        pg['rects'].append([r['x0'],r['top'],r['x1'],r['bottom'],bool(r['fill']),bool(r['stroke']),list(r['stroking_color']) if isinstance(r['stroking_color'],(list,tuple)) else [r['stroking_color']]*3, list(r['non_stroking_color']) if isinstance(r['non_stroking_color'],(list,tuple)) else [r['non_stroking_color']]*3, r.get('linewidth',1)])
    segs=[]
    for l in p.lines:
        segs.append([l['x0'],l['top'],l['x1'],l['bottom'],list(l['stroking_color']) if isinstance(l['stroking_color'],(list,tuple)) else [0,0,0],l.get('linewidth',1)])
    for cv in p.curves:
        pts=cv['pts']; sc=cv['stroking_color'] if isinstance(cv['stroking_color'],(list,tuple)) else (0,0,0)
        if not cv['stroke']: continue
        for a,b in zip(pts,pts[1:]):
            segs.append([min(a[0],b[0]),min(a[1],b[1]),max(a[0],b[0]),max(a[1],b[1]),list(sc),cv.get('linewidth',1)])
    pg['lines']=segs
    # header region on page 1 uses gap-based runs; table region splits at table boundaries
    tabletop = 621.0 if pn==0 else -1
    chars=sorted(p.chars,key=lambda c:(round(c['top'],1),c['x0']))
    lines={}
    for ch in chars:
        lines.setdefault(round(ch['top'],1),[]).append(ch)
    for top,chs in lines.items():
        chs.sort(key=lambda c:c['x0'])
        runs=[]; cur=None
        for ch in chs:
            new=False
            if cur is None: new=True
            elif top>=tabletop:
                if col_of(ch['x0'])!=col_of(cur['x0']): new=True
            else:
                if ch['x0']-cur['x1']>2.5 and ch['text']!=' ': new=True
            if not new and cur and (ch['size']!=cur['size'] or ch['fontname']!=cur['fontname'] or tuple(ch['non_stroking_color'] or (0,))!=tuple(cur['color'] or (0,))):
                new=True
            if new:
                cur={'x0':ch['x0'],'x1':ch['x1'],'top':top,'bottom':ch['bottom'],'text':ch['text'],'size':ch['size'],'fontname':ch['fontname'],'color':list(ch['non_stroking_color']) if isinstance(ch['non_stroking_color'],(list,tuple)) else [ch['non_stroking_color']]*3}
                runs.append(cur)
            else:
                cur['text']+=ch['text']; cur['x1']=ch['x1']
        for r in runs:
            if r['text'].strip()=='' : continue
            pg['runs'].append(r)
    out.append(pg)
    if pn%50==0: print(pn,flush=True)
json.dump(out,open(f"/home/user/work/{PFX}_{S:04d}.json","w"))
print('done')
