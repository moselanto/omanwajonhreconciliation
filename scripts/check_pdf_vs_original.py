import pdfplumber, json, sys, collections
o,r,tag,a,b=sys.argv[1],sys.argv[2],sys.argv[3],int(sys.argv[4]),int(sys.argv[5])
res={'mismatch':[],'sizes':set()}
with pdfplumber.open(o) as po, pdfplumber.open(r) as pr:
    no,nr=len(po.pages),len(pr.pages)
    for i in range(a-1,min(b,no,nr)):
        A=po.pages[i]; B=pr.pages[i]; A=A.within_bbox((0,0,A.width,A.height)); B=B.within_bbox((0,0,B.width,B.height))
        res['sizes'].add((round(B.width),round(B.height)))
        wa=collections.Counter((A.extract_text(x_tolerance=1.5) or '').split()); wb=collections.Counter((B.extract_text(x_tolerance=1.5) or '').split())
        ca=collections.Counter(''.join(wa.elements())); cb=collections.Counter(''.join(wb.elements()))
        if ca!=cb: res['mismatch'].append((i+1,list((wa-wb).items())[:6],list((wb-wa).items())[:6]))
        po.pages[i].close(); pr.pages[i].close()
print(json.dumps({'tag':tag,'range':[a,b],'pages_orig':no,'pages_rep':nr,'sizes':sorted(res['sizes']),'n_mismatch':len(res['mismatch']),'mismatch':res['mismatch'][:4]}),flush=True)
