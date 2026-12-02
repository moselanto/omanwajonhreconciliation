import json, glob, sys, copy, re
Y=sys.argv[1]
pages=[]
for f in sorted(glob.glob(f'/home/user/mp/a{Y}_*.json')): pages+=json.load(open(f))
pages.sort(key=lambda p:p['n'])
COLS=[36.0,105.73,175.47,280.07,349.8,419.53,489.27,559.0]
def ci(x): return min(range(8),key=lambda k:abs(COLS[k]-x))
def split(pg):
    groups={}
    for i,r in enumerate(pg['rects']):
        x0,y0,x1,y1=r['b']; a=ci(x0); b=ci(x1)
        if abs(COLS[a]-x0)<1.5 and abs(COLS[b]-x1)<1.5 and b==a+1: groups.setdefault((round(y0,2),round(y1,2)),[]).append(i)
    rows=[]; used=set()
    for key in sorted(groups):
        g=groups[key]
        if len(g)!=7: continue
        segs=[s for s in pg['segs'] if s['rid'] in g]
        if any(''.join(t for t,_ in s['runs'])=='Receipt No.' for s in segs): continue
        g=sorted(g,key=lambda i:pg['rects'][i]['b'][0])
        idx={rid:k for k,rid in enumerate(g)}
        y0=pg['rects'][g[0]]['b'][1]
        rr=[copy.deepcopy(pg['rects'][i]) for i in g]
        for r in rr: r['b'][1]-=y0; r['b'][3]-=y0
        ss=[]
        for s in segs:
            s=copy.deepcopy(s); s['rid']=idx[s['rid']]; s['top']-=y0; s['bottom']-=y0; ss.append(s)
        rows.append({'y0':y0,'h':key[1]-key[0],'rects':rr,'segs':ss}); used.update(g)
    tpl_rects=[]; m={}
    for i,r in enumerate(pg['rects']):
        if i not in used: m[i]=len(tpl_rects); tpl_rects.append(copy.deepcopy(r))
    tpl_segs=[]
    for s in pg['segs']:
        if s['rid']>=0 and s['rid'] in used: continue
        s=copy.deepcopy(s)
        if s['rid']>=0: s['rid']=m[s['rid']]
        tpl_segs.append(s)
    tpl={'rects':tpl_rects,'segs':tpl_segs,'lines':copy.deepcopy(pg['lines']),'imgs':copy.deepcopy(pg['imgs'])}
    return rows,tpl
allrows=[]; per=[]
for pg in pages:
    rows,tpl=split(pg); per.append(rows); allrows+=rows
    if pg['n']==1: tpl1=tpl; start1=rows[0]['y0']
    if pg['n']==2: tpl2=tpl; start2=rows[0]['y0']
# infer page-fill limit from the original pagination
lo=max(r[-1]['y0']+r[-1]['h'] for r in per)
hi=min(per[i][-1]['y0']+per[i][-1]['h']+per[i+1][0]['h'] for i in range(len(per)-1))
print('rows',len(allrows),'limit range',lo,hi)
assert lo<hi
L=lo+0.01
def pack(rows):
    out=[]; cur=[]; y=start1
    for r in rows:
        if y+r['h']>L: out.append(cur); cur=[]; y=start2
        cur.append((y,r)); y+=r['h']
    out.append(cur); return out
# validate: original order must reproduce original page breaks
orig=pack(allrows)
same=len(orig)==len(per) and all(len(a)==len(b) for a,b in zip(orig,per))
print('original pagination reproduced:',same,len(orig),len(per))
assert same
srt=pack(list(reversed(allrows)))
N=len(srt); out=[]
for pi,pl in enumerate(srt):
    tpl=copy.deepcopy(tpl1 if pi==0 else tpl2)
    for s in tpl['segs']:
        for k,(t,f) in enumerate(s['runs']):
            if re.match(r'Page \d+ of \d+',t): s['runs'][k]=[f'Page {pi+1} of {N}',f]
    for y,r in pl:
        base=len(tpl['rects'])
        for rc in r['rects']:
            rc=copy.deepcopy(rc); rc['b'][1]+=y; rc['b'][3]+=y; tpl['rects'].append(rc)
        for s in r['segs']:
            s=copy.deepcopy(s); s['rid']+=base; s['top']+=y; s['bottom']+=y; tpl['segs'].append(s)
    tpl['n']=pi+1; out.append(tpl)
json.dump(out,open(f'/home/user/mp/s{Y}_0000.json','w'))
first=''.join(t for t,_ in out[0]['segs'][[i for i,s in enumerate(out[0]['segs']) if s['rid']>=0][-1]]['runs'])
print('sorted pages',N)
