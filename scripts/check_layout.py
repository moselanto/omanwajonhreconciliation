import subprocess, re, sys, collections, json, html
def words(pdf):
    out=subprocess.run(['pdftotext','-bbox',pdf,'-'],capture_output=True,text=True).stdout
    pages=[]
    for pg in re.finditer(r'<page width="([\d.]+)" height="([\d.]+)">(.*?)</page>',out,re.S):
        W,H=float(pg.group(1)),float(pg.group(2)); ws=[]
        for m in re.finditer(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">(.*?)</word>',pg.group(3)):
            x0,y0,x1,y1=map(float,m.groups()[:4]); t=html.unescape(m.group(5))
            if y0<H and x0<W: ws.append((t,x0,y0,x1,y1))
        pages.append(((W,H),ws))
    return pages
o,r,tag=sys.argv[1:4]
A=words(o); B=words(r)
res={'tag':tag,'pages_orig':len(A),'pages_rep':len(B),'sizes':sorted(set((round(w),round(h)) for (w,h),_ in B)),'text_diff_pages':[],'pos':[]}
dys=[]; dxs=[]; bad=[]
for i,((_,wa),(_,wb)) in enumerate(zip(A,B)):
    ca=collections.Counter(''.join(t for t,*_ in wa)); cb=collections.Counter(''.join(t for t,*_ in wb))
    if ca!=cb: res['text_diff_pages'].append((i+1,dict(ca-cb),dict(cb-ca)))
    idx=collections.defaultdict(list)
    for w in wb: idx[w[0]].append(w)
    for t,x0,y0,x1,y1 in wa:
        c=idx.get(t)
        if not c: continue
        same=[w for w in wa if abs(w[2]-y0)<1.0 and w is not None]
        starts=not any(0<=x0-w[3]<4.0 for w in same)
        ends=not any(0<=w[1]-x1<4.0 for w in same)
        best=min(c,key=lambda w:abs(w[2]-y0)*3+min(abs(w[1]-x0),abs(w[3]-x1)))
        dy=best[2]-y0; dys.append(dy)
        cand=[]
        if starts: cand.append(abs(best[1]-x0))
        if ends: cand.append(abs(best[3]-x1))
        if not cand: continue
        dx=min(cand); dxs.append(dx)
        if dx>3: bad.append((i+1,t,round(dx,1),round(dy,1)))
    
dys.sort(); dxs.sort()
q=lambda a,p:a[min(len(a)-1,int(len(a)*p))]
res['words_matched']=len(dys); res['dy_median']=round(q(dys,.5),2); res['dy_p1_p99']=(round(q(dys,.01),2),round(q(dys,.99),2)); res['dx_p99']=round(q(dxs,.99),2); res['dx_max']=round(dxs[-1],2)
res['dy_spread_bad']=sum(1 for d in dys if abs(d-q(dys,.5))>2.0); res['words_off_gt3pt']=len(bad); res['examples']=bad[:8]; res['text_diff_n']=len(res['text_diff_pages']); res['text_diff_pages']=res['text_diff_pages'][:4]
print(json.dumps(res))
