# Render an xlsxwriter-produced workbook to PDF, one A4 page per sheet, emulating Excel print layout.
import sys, zipfile, re, io, json, math
import xml.etree.ElementTree as ET
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import EmbeddedType1Face, Font, stringWidth
from reportlab.lib.utils import ImageReader
NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'xdr':'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing','a':'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pr':'http://schemas.openxmlformats.org/package/2006/relationships'}
face=EmbeddedType1Face('/usr/share/fonts/type1/urw-base35/URWGothic-Book.afm','/usr/share/fonts/X11/Type1/URWGothic-Book.pfb')
pdfmetrics.registerTypeFace(face); pdfmetrics.registerFont(Font('Gothic',face.name,'WinAnsiEncoding'))
METRICS={'Gothic':(1.006,0.220,1.226),'Helvetica':(0.905,0.212,1.149),'Helvetica-Bold':(0.905,0.212,1.149)}
def fontmap(name,bold):
    if name and 'Gothic' in name: return 'Gothic'
    return 'Helvetica-Bold' if bold else 'Helvetica'
A4W,A4H=595.276,841.89
def col_letters(ref):
    m=re.match(r'([A-Z]+)(\d+)',ref); c=0
    for ch in m.group(1): c=c*26+ord(ch)-64
    return int(m.group(2))-1,c-1
def rgb(s):
    if not s: return None
    s=s[-6:]; return tuple(int(s[i:i+2],16)/255 for i in (0,2,4))
def main(IN,OUT,p0=None,p1=None,report=None):
    z=zipfile.ZipFile(IN)
    st=ET.fromstring(z.read('xl/styles.xml'))
    fonts=[]
    for f in st.find('m:fonts',NS):
        sz=f.find('m:sz',NS); col=f.find('m:color',NS); nm=f.find('m:name',NS)
        fonts.append((float(sz.get('val')) if sz is not None else 11.0, f.find('m:b',NS) is not None, rgb(col.get('rgb')) if col is not None and col.get('rgb') else (0,0,0), nm.get('val') if nm is not None else 'Calibri'))
    fills=[]
    for f in st.find('m:fills',NS):
        p=f.find('m:patternFill',NS); fg=p.find('m:fgColor',NS) if p is not None else None
        fills.append(rgb(fg.get('rgb')) if (p is not None and p.get('patternType')=='solid' and fg is not None and fg.get('rgb')) else None)
    borders=[]
    for b in st.find('m:borders',NS):
        d={}
        for side in ('left','right','top','bottom'):
            e=b.find('m:'+side,NS)
            if e is not None and e.get('style'):
                c=e.find('m:color',NS); d[side]=rgb(c.get('rgb')) if c is not None and c.get('rgb') else (0,0,0)
        borders.append(d)
    xfs=[]
    for x in st.find('m:cellXfs',NS):
        al=x.find('m:alignment',NS)
        xfs.append({'font':int(x.get('fontId',0)),'fill':int(x.get('fillId',0)),'border':int(x.get('borderId',0)),
            'h':al.get('horizontal','general') if al is not None else 'general','v':al.get('vertical','bottom') if al is not None else 'bottom',
            'wrap':al is not None and al.get('wrapText')=='1','shrink':al is not None and al.get('shrinkToFit')=='1'})
    ss=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si',NS):
            t=si.find('m:t',NS)
            if t is not None: ss.append([(t.text or '',None)])
            else:
                runs=[]
                for r in si.findall('m:r',NS):
                    rp=r.find('m:rPr',NS); f=None
                    if rp is not None:
                        sz=rp.find('m:sz',NS); col=rp.find('m:color',NS); nm=rp.find('m:rFont',NS)
                        f=(float(sz.get('val')) if sz is not None else None, rp.find('m:b',NS) is not None, rgb(col.get('rgb')) if col is not None and col.get('rgb') else (0,0,0), nm.get('val') if nm is not None else None)
                    runs.append((r.find('m:t',NS).text or '',f))
                ss.append(runs)
    wbx=ET.fromstring(z.read('xl/workbook.xml'))
    sheets=[s.get('name') for s in wbx.find('m:sheets',NS)]
    pa={}
    dn=wbx.find('m:definedNames',NS)
    if dn is not None:
        for d in dn:
            if d.get('name')=='_xlnm.Print_Area':
                m=re.search(r'\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)',d.text)
                r0,c0=col_letters(m.group(1)+m.group(2)); r1,c1=col_letters(m.group(3)+m.group(4)); pa[int(d.get('localSheetId'))]=(r0,c0,r1,c1)
    rels={}
    c=canvas.Canvas(OUT,pagesize=(A4W,A4H),pageCompression=1)
    c.setTitle(IN.split('/')[-1].replace('.xlsx',''))
    imgcache={}; rep=[]
    rng=range(len(sheets)) if p0 is None else range(p0-1,p1)
    for si in rng:
        x=ET.fromstring(z.read(f'xl/worksheets/sheet{si+1}.xml'))
        colpx={}
        cols=x.find('m:cols',NS)
        if cols is not None:
            for cdef in cols:
                w=float(cdef.get('width')); px=int(((256*w+18)/256.0)*7)  # Excel: max digit width 7px (Calibri 11)
                for k in range(int(cdef.get('min'))-1,int(cdef.get('max'))): colpx[k]=px
        rowh={}; cells={}
        for row in x.find('m:sheetData',NS):
            r=int(row.get('r'))-1
            if row.get('ht'): rowh[r]=float(row.get('ht'))
            for ce in row:
                rr,cc=col_letters(ce.get('r')); s=int(ce.get('s',0)); t=ce.get('t'); val=None
                if t=='s': val=ss[int(ce.find('m:v',NS).text)]
                elif t=='inlineStr': val=[(''.join(tt.text or '' for tt in ce.iter('{%s}t'%NS['m'])),None)]
                elif ce.find('m:v',NS) is not None: val=[(ce.find('m:v',NS).text,None)]
                cells[(rr,cc)]=(s,val)
        merges={}
        mc=x.find('m:mergeCells',NS)
        if mc is not None:
            for m in mc:
                a,b=m.get('ref').split(':'); r0,c0=col_letters(a); r1,c1=col_letters(b); merges[(r0,c0)]=(r1,c1)
        covered=set()
        for (r0,c0),(r1,c1) in merges.items():
            for rr in range(r0,r1+1):
                for cc in range(c0,c1+1):
                    if (rr,cc)!=(r0,c0): covered.add((rr,cc))
        pm=x.find('m:pageMargins',NS); ml=float(pm.get('left'))*72; mr=float(pm.get('right'))*72; mt=float(pm.get('top'))*72; mb=float(pm.get('bottom'))*72
        ps=x.find('m:pageSetup',NS); paper=ps.get('paperSize') if ps is not None else None
        fit=x.find('m:sheetPr/m:pageSetUpPr',NS) is not None
        area=pa.get(si)
        if area is None:
            rmax=max([k[0] for k in cells]+[0]); cmax=max([k[1] for k in cells]+[0]); area=(0,0,rmax,cmax)
        R0,C0,R1,C1=area
        cw=[colpx.get(k,64)*0.75 for k in range(C1+1)]; rh=[rowh.get(k,15.0) for k in range(R1+1)]
        X=[0.0]
        for w in cw: X.append(X[-1]+w)
        Y=[0.0]
        for h in rh: Y.append(Y[-1]+h)
        W=X[C1+1]-X[C0]; H=Y[R1+1]-Y[R0]
        aw=A4W-ml-mr; ah=A4H-mt-mb
        sc=min(1.0,aw/W,ah/H) if fit else 1.0
        if fit: sc=math.floor(sc*100+1e-9)/100.0
        issues=[]
        if paper!='9': issues.append('paper size not A4 (%s)'%paper)
        if not fit: issues.append('fit-to-page not set')
        c.saveState()
        c.translate(ml,A4H-mt); c.scale(sc,-sc)  # y down
        def box(r0,c0,r1,c1): return X[c0]-X[C0],Y[r0]-Y[R0],X[c1+1]-X[C0],Y[r1+1]-Y[R0]
        # fills
        for (r,cc),(s,val) in cells.items():
            if not(R0<=r<=R1 and C0<=cc<=C1): continue
            fl=fills[xfs[s]['fill']]
            if fl and (r,cc) not in covered:
                r1,c1=merges.get((r,cc),(r,cc)); x0,y0,x1,y1=box(r,cc,r1,c1)
                c.setFillColorRGB(*fl); c.rect(x0,y0,x1-x0,y1-y0,stroke=0,fill=1)
        # borders
        c.setLineWidth(0.6); c.setLineCap(2)
        inmerge={}
        for (r0_,c0_),(r1_,c1_) in merges.items():
            for rr in range(r0_,r1_+1):
                for cc_ in range(c0_,c1_+1): inmerge[(rr,cc_)]=(r0_,c0_,r1_,c1_)
        for (r,cc),(s,val) in cells.items():
            if not(R0<=r<=R1 and C0<=cc<=C1): continue
            bd=borders[xfs[s]['border']]
            if not bd: continue
            x0,y0,x1,y1=box(r,cc,r,cc)
            mg=inmerge.get((r,cc))
            for side,col in bd.items():
                if mg and ((side=='top' and r!=mg[0]) or (side=='bottom' and r!=mg[2]) or (side=='left' and cc!=mg[1]) or (side=='right' and cc!=mg[3])): continue
                c.setStrokeColorRGB(*col)
                if side=='top': c.line(x0,y0,x1,y0)
                elif side=='bottom': c.line(x0,y1,x1,y1)
                elif side=='left': c.line(x0,y0,x0,y1)
                else: c.line(x1,y0,x1,y1)
        # images
        try:
            srels=ET.fromstring(z.read(f'xl/worksheets/_rels/sheet{si+1}.xml.rels'))
            dpath=[r_.get('Target') for r_ in srels if 'drawing' in r_.get('Type')]
        except KeyError: dpath=[]
        for dp in dpath:
            dname='xl/drawings/'+dp.split('/')[-1]
            dr=ET.fromstring(z.read(dname))
            drels={r_.get('Id'):r_.get('Target') for r_ in ET.fromstring(z.read('xl/drawings/_rels/'+dp.split('/')[-1]+'.rels'))}
            for anc in dr:
                fr=anc.find('xdr:from',NS); to=anc.find('xdr:to',NS)
                def pos(e):
                    col=int(e.find('xdr:col',NS).text); co=int(e.find('xdr:colOff',NS).text)/12700; row=int(e.find('xdr:row',NS).text); ro=int(e.find('xdr:rowOff',NS).text)/12700
                    cwid=cw[col] if col<len(cw) else 48; rhei=rh[row] if row<len(rh) else 15
                    return X[col]-X[C0]+min(co,cwid), Y[row]-Y[R0]+min(ro,rhei), (co>cwid+0.5 or ro>rhei+0.5)
                ax0,ay0,bad0=pos(fr); ax1,ay1,bad1=pos(to)
                if bad0 or bad1: issues.append('image anchor offset larger than its cell (Excel squashes it)')
                emb=anc.find('.//a:blip',NS).get('{%s}embed'%NS['r'])
                media='xl/media/'+drels[emb].split('/')[-1]
                if media not in imgcache: imgcache[media]=ImageReader(io.BytesIO(z.read(media)))
                c.saveState(); c.translate(ax0,ay1); c.scale(1,-1)
                c.drawImage(imgcache[media],0,0,ax1-ax0,ay1-ay0,mask='auto'); c.restoreState()
        # text
        for (r,cc),(s,val) in sorted(cells.items()):
            if val is None or not(R0<=r<=R1 and C0<=cc<=C1) or (r,cc) in covered: continue
            text=''.join(t for t,_ in val)
            if not text.strip(): continue
            xf=xfs[s]; bf=fonts[xf['font']]
            r1,c1=merges.get((r,cc),(r,cc)); x0,y0,x1,y1=box(r,cc,r1,c1)
            runs=[]
            for t,f in val:
                ff=bf if f is None else (f[0] or bf[0], f[1], f[2], f[3] or bf[3])
                runs.append((t,fontmap(ff[3],ff[1]),ff[0],ff[2]))
            lines=[[]]
            for t,fn,sz,col in runs:
                parts=t.split('\n')
                for i,p in enumerate(parts):
                    if i>0: lines.append([])
                    if p: lines[-1].append((p,fn,sz,col))
            szmax=max(r_[2] for r_ in runs); fn0=runs[0][1]; asc,desc,lh=METRICS[fn0]
            lineh=lh*szmax; blockh=lineh*len(lines)
            al=xf['h']; 
            if al=='general': al='left'
            # horizontal extent with Excel overflow into empty neighbours
            lx0,lx1=x0,x1
            widths=[sum(stringWidth(p,fn,sz) for p,fn,sz,col in ln) for ln in lines]
            need=max(widths)+1.5
            if xf.get('shrink') and need>x1-x0 and max(widths)>0:
                k_=(x1-x0-1.5)/max(widths)
                lines=[[(p,fn,sz*k_,col) for p,fn,sz,col in ln] for ln in lines]
                widths=[w*k_ for w in widths]; need=max(widths)+1.5
            if not xf['wrap'] and (r,cc) not in merges and need>x1-x0:
                k=cc
                if al in('left','center'):
                    while lx1-lx0<need and k+1<=C1 and (r,k+1) not in cells or (lx1-lx0<need and k+1<=C1 and cells.get((r,k+1),(0,None))[1] is None and (r,k+1) not in covered):
                        k+=1; lx1=X[k+1]-X[C0]
                        if k>=C1: break
                k=cc
                if al in('right','center'):
                    while lx1-lx0<need and k-1>=C0 and (cells.get((r,k-1),(0,None))[1] is None) and (r,k-1) not in covered:
                        k-=1; lx0=X[k]-X[C0]
            hclip=need>(lx1-lx0)+0.5 and max(widths)>0
            v=xf['v']
            if blockh+1.5>y1-y0: v='top'
            if v=='top': base=y0+0.75+asc*szmax
            elif v=='center': base=(y0+y1)/2-blockh/2+asc*szmax
            else: base=y1-0.75-desc*szmax-lineh*(len(lines)-1)
            top_ink=base-0.72*szmax; bot_ink=base+lineh*(len(lines)-1)+desc*szmax*0.85
            vclip=top_ink<y0-0.15 or bot_ink>y1+0.15
            if vclip or hclip:
                issues.append(('clipped %s text in %s: %r'%('vertically' if vclip else 'horizontally',sheets[si]+'!'+chr(65+cc)+str(r+1),text[:40])))
            c.saveState()
            p=c.beginPath(); p.rect(lx0,y0,lx1-lx0,y1-y0); c.clipPath(p,stroke=0,fill=0)
            for i,ln in enumerate(lines):
                wdt=widths[i]; bl=base+i*lineh
                if al=='right': xx=x1-1.5-wdt
                elif al=='center': xx=(x0+x1)/2-wdt/2
                else: xx=x0+1.5
                for p_,fn,sz,col in ln:
                    c.saveState(); c.translate(xx,bl); c.scale(1,-1)
                    c.setFillColorRGB(*col); c.setFont(fn,sz); c.drawString(0,0,p_); c.restoreState()
                    xx+=stringWidth(p_,fn,sz)
            c.restoreState()
        c.restoreState(); c.showPage()
        rep.append({'sheet':sheets[si],'scale':sc,'content_w':round(W,1),'content_h':round(H,1),'issues':issues})
    c.save()
    if report: json.dump(rep,open(report,'w'),indent=0)
    return rep
if __name__=='__main__':
    a=sys.argv
    p0=int(a[3]) if len(a)>3 else None; p1=int(a[4]) if len(a)>4 else None
    rep=main(a[1],a[2],p0,p1,a[5] if len(a)>5 else None)
    n=sum(1 for r in rep if r['issues'])
    print('pages',len(rep),'pages with issues',n,'scales',sorted(set(r['scale'] for r in rep)))
    for r in rep[:3]: print(r)
