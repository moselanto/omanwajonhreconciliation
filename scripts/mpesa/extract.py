import pdfplumber, json, sys, numpy as np
S,E,PDF,PFX=int(sys.argv[1]),int(sys.argv[2]),sys.argv[3],sys.argv[4]
def col(c):
    if c is None: return [0,0,0]
    if isinstance(c,(list,tuple)):
        c=list(c)
        if len(c)==1: return [c[0]]*3
        if len(c)==4:  # cmyk
            C,M,Y,K=c; return [(1-C)*(1-K),(1-M)*(1-K),(1-Y)*(1-K)]
        return c[:3]
    return [c]*3
out=[]
pdf=pdfplumber.open(PDF)
for pn in range(S,min(E,len(pdf.pages))):
    p=pdf.pages[pn]
    rects=[];seen={}
    for r in p.rects:
        key=(round(r['x0'],2),round(r['top'],2),round(r['x1'],2),round(r['bottom'],2))
        d=seen.get(key)
        if d is None:
            d={'b':list(key),'fill':None,'stroke':None,'lw':0}; seen[key]=d; rects.append(d)
        if r['fill']: d['fill']=col(r['non_stroking_color'])
        if r['stroke']: d['stroke']=col(r['stroking_color']); d['lw']=r.get('linewidth',0.5)
    lines=[[l['x0'],l['top'],l['x1'],l['bottom'],col(l['stroking_color']),l.get('linewidth',0.5)] for l in p.lines]
    imgs=[[im['x0'],im['top'],im['x1'],im['bottom'],list(im['srcsize'])] for im in p.images]
    R=np.array([d['b'] for d in rects]) if rects else np.zeros((0,4))
    area=(R[:,2]-R[:,0])*(R[:,3]-R[:,1]) if len(R) else None
    chars=[c for c in p.chars]
    if chars and len(R):
        cx=np.array([(c['x0']+c['x1'])/2 for c in chars]); cy=np.array([(c['top']+c['bottom'])/2 for c in chars])
        inside=(cx[:,None]>=R[None,:,0]-0.3)&(cx[:,None]<=R[None,:,2]+0.3)&(cy[:,None]>=R[None,:,1]-0.3)&(cy[:,None]<=R[None,:,3]+0.3)
        A=np.where(inside,area[None,:],np.inf)
        rid=np.where(inside.any(1),A.argmin(1),-1)
    else:
        rid=np.full(len(chars),-1)
    lines_d={}
    for c,ri in zip(chars,rid):
        lines_d.setdefault(round(c['top'],1),[]).append((c,int(ri)))
    segs=[]
    for top in sorted(lines_d):
        chs=sorted(lines_d[top],key=lambda t:t[0]['x0'])
        cur=None
        for c,ri in chs:
            fmt=(round(c['size'],1),c['fontname'],tuple(round(v,3) for v in col(c['non_stroking_color'])))
            new = cur is None or ri!=cur['rid'] or (ri==-1 and c['x0']-cur['x1']>2.5 and c['text']!=' ' and cur['runs'][-1][0][-1:]!=' ' ) or (ri==-1 and c['x0']-cur['x1']>8)
            if new:
                cur={'rid':ri,'x0':c['x0'],'x1':c['x1'],'top':top,'bottom':c['bottom'],'runs':[[c['text'],fmt]]}; segs.append(cur)
            else:
                if cur['runs'][-1][1]==fmt: cur['runs'][-1][0]+=c['text']
                else: cur['runs'].append([c['text'],fmt])
                if c['text']!=' ': cur['x1']=max(cur['x1'],c['x1'])
                else: cur['x1']=max(cur['x1'],c['x0']) if False else cur['x1']
    # trim segments: drop pure whitespace, strip trailing spaces, recompute x0 for leading spaces
    S2=[]
    for s in segs:
        txt=''.join(r[0] for r in s['runs'])
        if not txt.strip(): continue
        while s['runs'] and not s['runs'][-1][0].rstrip(): s['runs'].pop()
        s['runs'][-1][0]=s['runs'][-1][0].rstrip()
        s['runs']=[[t,list(f)] for t,f in s['runs']]
        S2.append(s)
    out.append({'n':pn+1,'w':float(p.width),'h':float(p.height),'rects':rects,'lines':lines,'imgs':imgs,'segs':S2})
json.dump(out,open(f'/home/user/mp/{PFX}_{S:04d}.json','w'))
print('done',S,E)
