# -*- coding: utf-8 -*-
"""Restore DOCX page geometry/typography from embedded source-PDF metrics."""
import base64,collections,json,os,zipfile,zlib
from lxml import etree
W="http://schemas.openxmlformats.org/wordprocessingml/2006/main"; NS={"w":W}
SKIP={"Title","Subtitle","Heading1","Heading2","Heading3","Heading4","Heading5","Heading6"}
CFG=json.loads(zlib.decompress(base64.b64decode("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")).decode("utf-8"))
def secs(root):
 out=[];cur=[];body=root.find("w:body",NS)
 for c in body:
  cur.append(c)
  if c.tag=="{%s}p"%W and c.find("./w:pPr/w:sectPr",NS) is not None: out.append(cur);cur=[]
 if cur: out.append(cur)
 return out
def apply(path,cfg):
 with zipfile.ZipFile(path) as z: files={n:z.read(n) for n in z.namelist()}
 root=etree.fromstring(files["word/document.xml"]); body=root.find("w:body",NS)
 m=cfg.get("metrics"); after=float(cfg.get("after",0)); base=None
 if m:
  font=m["body"]; pitch=m["pitch"]; base=round(pitch*20)
  for p in body.findall("w:p",NS):
   st=p.find("./w:pPr/w:pStyle",NS)
   if st is not None and st.get("{%s}val"%W) in SKIP: continue
   for r in p.findall("w:r",NS):
    if not "".join(x.text or "" for x in r.findall("w:t",NS)).strip(): continue
    rpr=r.find("w:rPr",NS)
    if rpr is None: rpr=etree.Element("{%s}rPr"%W); r.insert(0,rpr)
    for tag in ("sz","szCs"):
     e=rpr.find("w:"+tag,NS)
     if e is None: e=etree.SubElement(rpr,"{%s}%s"%(W,tag))
     e.set("{%s}val"%W,str(max(2,round(font*2))))
   sp=p.find("./w:pPr/w:spacing",NS)
   if sp is not None:
    line=sp.get("{%s}line"%W)
    if sp.get("{%s}lineRule"%W)=="exact" and line and int(line)>100:
     sp.set("{%s}line"%W,str(base)); sp.set("{%s}after"%W,str(round(after*20))); sp.set("{%s}before"%W,"0")
  for sp in body.findall(".//w:sectPr",NS):
   sz=sp.find("w:pgSz",NS)
   if sz is None: sz=etree.SubElement(sp,"{%s}pgSz"%W)
   sz.set("{%s}w"%W,str(round(m["W"]*20))); sz.set("{%s}h"%W,str(round(m["H"]*20)))
   pm=sp.find("w:pgMar",NS)
   if pm is None: pm=etree.SubElement(sp,"{%s}pgMar"%W)
   for k in ("top","right","bottom","left"):
    pm.set("{%s}%s"%(W,k),str(round(m[k]*20)))
   for k in ("header","footer","gutter"): pm.set("{%s}%s"%(W,k),"0")
 fac=cfg.get("factors")
 if fac:
  if base is None: base=220
  ss=secs(root)
  if len(ss)!=len(fac): raise RuntimeError(path+" section mismatch")
  for sec,f in zip(ss,fac):
   if f==1000: continue
   target=int(round(base*f/1000.0))
   for c in sec:
    for sp in c.findall(".//w:spacing",NS):
     line=sp.get("{%s}line"%W)
     if sp.get("{%s}lineRule"%W)=="exact" and line and int(line)>100: sp.set("{%s}line"%W,str(target))
 files["word/document.xml"]=etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)
 tmp=path+".tmp"
 with zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED) as z:
  for k,v in files.items(): z.writestr(k,v)
 os.replace(tmp,path)
def main():
 root=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
 for rel,cfg in CFG.items(): apply(os.path.join(root,rel),cfg)
 print("Restyled",len(CFG),"DOCX files")
if __name__=="__main__": main()
