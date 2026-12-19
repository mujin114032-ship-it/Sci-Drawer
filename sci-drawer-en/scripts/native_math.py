"""Add native editable PowerPoint equations (MathML input) to a one-page draft."""
from pathlib import Path
from lxml import etree as E
from xml.sax.saxutils import quoteattr
import sys,json,os,zipfile
P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
M='http://schemas.openxmlformats.org/officeDocument/2006/math'
A14='http://schemas.microsoft.com/office/drawing/2010/main'
def add(source,out,items,xsl=None):
    if not xsl:
        xsl=next((p for var in ('ProgramFiles','ProgramFiles(x86)') for sub in ['root/Office16','Office16','Office15']
                  if (p:=Path(os.getenv(var,'.'))/'Microsoft Office'/sub/'MML2OMML.XSL').is_file()),None)
    if not xsl: raise FileNotFoundError('Provide the path to the Office MML2OMML.XSL stylesheet.')
    conv=E.XSLT(E.parse(str(xsl)),access_control=E.XSLTAccessControl.DENY_ALL)
    with zipfile.ZipFile(source) as z:files={k:z.read(k) for k in z.namelist()}
    key='ppt/slides/slide1.xml'
    if 'ppt/slides/slide2.xml' in files:raise ValueError('This helper requires a one-slide draft.')
    tree=E.fromstring(files[key])
    shapes=tree.find('.//{*}spTree')
    idx=max(int(t.get('id')) for t in shapes.findall('.//{*}cNvPr'))
    for it in items:
        idx+=1
        mml=E.fromstring(it['mathml'].encode(),parser=E.XMLParser(resolve_entities=False,no_network=True))
        obj=conv(mml).getroot()
        if obj.tag!='{'+M+'}oMath':raise ValueError('Provide a single MathML math element.')
        pt=round(it['pt']*100)
        for r in obj.iter('{'+M+'}r'):
            t=r.find('{'+M+'}t')
            if t is None: continue
            pr=E.Element('{'+A+'}rPr',sz=str(pt))
            E.SubElement(pr,'{'+A+'}latin',typeface='Cambria Math')
            r.insert(r.index(t),pr)
        x,y,w,h=[round(it[k]*12700) for k in ['x','y','w','h']]
        sp=E.fromstring(f'''<p:sp xmlns:p="{P}" xmlns:a="{A}" xmlns:a14="{A14}" xmlns:m="{M}">
<p:nvSpPr><p:cNvPr id="{idx}" name={quoteattr(it['name'])}/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="{x-w//2}" y="{y-h//2}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
<p:txBody><a:bodyPr anchor="ctr" wrap="none" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="{pt}"/></a:pPr><a14:m><m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr></m:oMathPara></a14:m><a:endParaRPr sz="{pt}"/></a:p></p:txBody></p:sp>'''.encode())
        sp.find('.//{*}oMathPara').append(obj)
        shapes.append(sp)
    files[key]=E.tostring(tree,encoding='utf-8',xml_declaration=True)
    with zipfile.ZipFile(out,'x',zipfile.ZIP_DEFLATED) as z:
        for k,v in files.items():z.writestr(k,v)
if __name__=='__main__':
    add(sys.argv[1],sys.argv[2],json.loads(Path(sys.argv[3]).read_text(encoding='utf-8-sig')),*sys.argv[4:])
