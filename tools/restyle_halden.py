"""Recreate templates/Halden CV template (sample).pptx from templates/halden-original/.
Only shapes change; every text placeholder keeps its place, so the CV builder fills it the same way.
Run from the repository root: python3 tools/restyle_halden.py"""
import os, shutil, tempfile, zipfile
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'templates', 'halden-original', 'Halden CV template (original).pptx')
WORK = tempfile.mkdtemp()
zipfile.ZipFile(SRC).extractall(WORK)
import re,glob,os,zipfile
P=os.path.join(WORK,'ppt/')
def rd(f): return open(P+f,encoding='utf-8').read()
def wr(f,s): open(P+f,'w',encoding='utf-8').write(s)
def fill(c): return f'<a:solidFill><a:schemeClr val="{c}"/></a:solidFill>' if not c.startswith('#') else f'<a:solidFill><a:srgbClr val="{c[1:]}"/></a:solidFill>'
def shapes(s):
    return list(re.finditer(r'<p:sp>(?:(?!<p:sp>).)*?</p:sp>',s,re.S))
def restyle(s,pred,prst,color,xfrm=None):
    out=s;n=0
    for m in shapes(s):
        t=m.group(0)
        if not pred(t): continue
        sp=re.search(r'<p:spPr>.*?</p:spPr>',t,re.S).group(0)
        xf=re.search(r'<a:xfrm.*?</a:xfrm>',sp,re.S).group(0)
        if xfrm: xf=f'<a:xfrm><a:off x="{xfrm[0]}" y="{xfrm[1]}"/><a:ext cx="{xfrm[2]}" cy="{xfrm[3]}"/></a:xfrm>'
        nsp=f'<p:spPr>{xf}<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill(color)}<a:ln><a:noFill/></a:ln></p:spPr>'
        t2=t.replace(sp,nsp)
        t2=re.sub(r'<p:style>.*?</p:style>','',t2,flags=re.S)
        out=out.replace(t,t2);n+=1
    assert n,'no match'
    return out
nid=[9000]
def newsp(prst,x,y,cx,cy,color,name='Deco'):
    nid[0]+=1
    return f'<p:sp><p:nvSpPr><p:cNvPr id="{nid[0]}" name="{name} {nid[0]}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill(color)}<a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>'
def insert_after(s,pred,xml):
    for m in shapes(s):
        if pred(m.group(0)): return s.replace(m.group(0),m.group(0)+xml,1)
    raise Exception('no anchor')
def remove_grp(s,name):
    m=re.search(r'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="\d+" name="'+re.escape(name)+r'".*?</p:grpSp>',s,re.S)
    # handle nested groups: count
    start=m.start(); depth=0; i=start
    while True:
        o=s.find('<p:grpSp>',i); c=s.find('</p:grpSp>',i)
        if o!=-1 and o<c: depth+=1; i=o+9
        else:
            depth-=1; i=c+10
            if depth==0: break
    return s[:start]+s[i:]
def phcolor(s,idx,color):
    for m in shapes(s):
        t=m.group(0)
        if f'idx="{idx}"' not in t: continue
        t2=re.sub(r'(<a:lvl1pPr[^>]*>)?(<a:defRPr[^>]*?)(/>|>(.*?)</a:defRPr>)',lambda mm: (mm.group(1) or '')+mm.group(2)+'>'+fill(color)+re.sub(r'<a:solidFill>.*?</a:solidFill>','',mm.group(4) or '')+'</a:defRPr>',t,count=1,flags=re.S)
        return s.replace(t,t2)
    raise Exception('ph')
name=lambda n:(lambda t:f'name="{n}"' in t)
off=lambda x,y:(lambda t:f'<a:off x="{x}" y="{y}"/>' in t and 'p:ph' not in t)
# master footer -> thin line
f='slideMasters/slideMaster1.xml'; s=rd(f)
s=restyle(s,name('Freeform 41'),'rect','dk2',(0,6300000,12192000,22860))
wr(f,s)
# title
f='slideLayouts/slideLayout33.xml'; s=rd(f)
s=restyle(s,name('Freeform 8'),'rect','dk2',(0,0,6962593,6300000))
s=insert_after(s,name('Freeform 8'),
  newsp('ellipse',5350000,-1150000,2900000,2900000,'accent2')+
  newsp('ellipse',5750000,4950000,1000000,1000000,'accent1')+
  newsp('ellipse',8300000,1350000,3500000,3500000,'lt2')+
  newsp('ellipse',10900000,4500000,520000,520000,'accent2'))
s=phcolor(s,11,'accent2'); s=phcolor(s,12,'lt2')
m=re.search(r'<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="TextBox 1".*?</p:sp>',s,re.S); s=s.replace(m.group(0),m.group(0).replace('1F3D36','EDE7DC'))
wr(f,s)
# bio
f='slideLayouts/slideLayout34.xml'; s=rd(f)
s=restyle(s,name('Freeform 17'),'roundRect','dk2')
s=restyle(s,name('Freeform 20'),'rect','#F4EFE6',(0,2400000,12192000,3900000))
s=remove_grp(s,'Group 8')
for mm in shapes(s):
    if 'idx="14"' in mm.group(0): s=s.replace(mm.group(0),mm.group(0).replace('<a:schemeClr val="tx2"/>','<a:schemeClr val="accent2"/>'))
s=insert_after(s,name('Freeform 20'),newsp('ellipse',150000,250000,1900000,1900000,'accent2')+newsp('ellipse',1150000,1450000,1000000,1000000,'accent1'))
wr(f,s)
for n in (36,37,38,39,40):
    f=f'slideLayouts/slideLayout{n}.xml'; s=rd(f)
    s=restyle(s,off(1074904,541053),'roundRect','dk2')
    s=restyle(s,off(1,1068224),'rect','#F4EFE6')
    s=insert_after(s,off(1074904,541053),newsp('ellipse',11480000,330000,460000,460000,'accent2')+newsp('ellipse',11880000,5300000,700000,700000,'accent1'))
    wr(f,s)
f='slideLayouts/slideLayout42.xml'; s=rd(f)
s=restyle(s,off(1074904,541053),'roundRect','accent1')
s=restyle(s,name('Rectangle 31'),'rect','dk2')
m=re.search(r'<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="Freeform 54".*?</p:sp>',s,re.S); s=s.replace(m.group(0),'')
for n in ('TextBox 34','TextBox 35','TextBox 37'):
    m=re.search(r'<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="'+n+r'".*?</p:sp>',s,re.S); t=m.group(0)
    t2=t.replace('1F3D36','EDE7DC').replace('D9734E','EBC27A')
    if n=='TextBox 37': t2=re.sub(r'<a:off x="8375901" y="3907891"/>','<a:off x="8375901" y="1300000"/>',t2)
    s=s.replace(t,t2)
m=re.search(r'<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="Freeform 11".*?</p:sp>',s,re.S); t=m.group(0)
s=s.replace(t,t.replace('<a:off x="7648110" y="1067644"/>','<a:off x="7650727" y="3841252"/>'))
s=insert_after(s,name('Rectangle 31'),newsp('ellipse',10950000,4300000,1700000,1700000,'#2A5248'))
wr(f,s)
out=os.path.join(ROOT,'templates','Halden CV template (sample).pptx')
z=zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED)
# [Content_Types].xml first
z.write(os.path.join(WORK,'[Content_Types].xml'),'[Content_Types].xml')
for root,_,files in os.walk(WORK):
    for fn in files:
        full=os.path.join(root,fn); arc=os.path.relpath(full,WORK)
        if arc=='[Content_Types].xml': continue
        z.write(full,arc)
z.close(); shutil.rmtree(WORK); print('wrote', out)
