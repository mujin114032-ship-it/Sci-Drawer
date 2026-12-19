"""Windows desktop PowerPoint figure utilities. Units: points, except word_mm."""
from pathlib import Path
import argparse, hashlib, json, math, os, shutil, uuid, zipfile, winreg
from contextlib import contextmanager
from lxml import etree as ET
from win32com.client import Dispatch, DispatchEx
from win32com.shell import shell, shellcon

DEFAULT = Path(shell.SHGetFolderPath(0,shellcon.CSIDL_DESKTOPDIRECTORY,None,0))/'Sci-Drawer.pptx'

def measure_word_mm():
    """Read the first text column in a new document in a separate Word instance."""
    word=DispatchEx('Word.Application')
    try:
        word.DisplayAlerts=0
        doc=word.Documents.Add()
        try:
            page=doc.Sections(1).PageSetup
            width=float(page.TextColumns.Item(1).Width)
            if not 0 < width <= float(page.PageWidth):
                raise ValueError('Word 栏宽无效')
            return width*25.4/72
        finally:
            doc.Close(0)
    finally:
        word.Quit(0)

def calibration(width_pt,word_mm=None):
    if word_mm is None:
        try:
            word_mm=measure_word_mm()
        except Exception as exc:
            raise RuntimeError('未能测得 Word 默认栏宽。请指定实际插图宽度 --word-mm（毫米）。') from exc
        method='word_default_column'
    else:
        method='specified_width'
    if not math.isfinite(word_mm) or word_mm<=0:
        raise ValueError('插图宽度须为正的有限毫米数')
    return dict(word_mm=round(word_mm,3),width_source=method,
                pt=round(width_pt*12*25.4/(72*word_mm),1))

def layout(target=DEFAULT):
    path=Path(target).resolve()
    w,h,sections,n=960.,540.,[],0
    if path.exists():
        with zipfile.ZipFile(path) as z:
            root=ET.fromstring(z.read('ppt/presentation.xml'))
            sz=root.find('{*}sldSz')
            w,h=[int(sz.get(k))/12700 for k in ('cx','cy')]
            sections=[s.get('name') for s in root.findall('.//{*}section')]
            n=len(root.findall('./{*}sldIdLst/{*}sldId'))
    try: mt=winreg.QueryValue(winreg.HKEY_CLASSES_ROOT,r'Equation.DSMT4\CLSID')
    except OSError: mt=None
    return dict(deck=str(path),width=w,height=h,pages=n,sections=sections,
                mathType_registered=bool(mt))

def inspect(target=DEFAULT,word_mm=None):
    info=layout(target)
    return {**info, **calibration(info['width'],word_mm)}

@contextmanager
def draft(out,target=DEFAULT,word_mm=None):
    """Creates a single blank figure. Yields (slide, settings)."""
    out=Path(out).resolve()
    if out.exists(): raise FileExistsError(out)
    cfg=inspect(target,word_mm)
    app=Dispatch('PowerPoint.Application')
    doc=app.Presentations.Add(0)
    try:
        doc.PageSetup.SlideWidth=cfg['width']
        doc.PageSetup.SlideHeight=cfg['height']
        slide=doc.Slides.Add(1,12)
        slide.FollowMasterBackground=0
        slide.Background.Fill.Solid()
        slide.Background.Fill.ForeColor.RGB=0xffffff
        yield slide,cfg
        doc.SaveAs(str(out),24)
    finally:
        doc.Saved=True
        doc.Close()

def label(shape,text,pt,name,bold=False):
    shape.Name=name
    frame=shape.TextFrame
    frame.AutoSize=0
    frame.WordWrap=0
    frame.MarginLeft=frame.MarginRight=frame.MarginBottom=frame.MarginTop=0
    frame.VerticalAnchor=3
    r=frame.TextRange
    r.Text=text
    r.ParagraphFormat.Alignment=2
    r.Font.Name='Times New Roman'
    r.Font.NameAscii='Times New Roman'
    r.Font.NameFarEast='宋体'
    r.Font.Size=float(pt)
    r.Font.Bold=-1 if bold else 0
    r.Font.Color.RGB=0x392A1B
    return shape

def digest(p):
    return hashlib.sha256(p.read_bytes()).hexdigest() if p.exists() else None

def signature(p,page):
    import posixpath
    with zipfile.ZipFile(p) as z:
        if z.testzip(): raise ValueError('压缩包损坏')
        root=ET.fromstring(z.read('ppt/presentation.xml'))
        rels=ET.fromstring(z.read('ppt/_rels/presentation.xml.rels'))
        rid=root.find('{*}sldIdLst')[page-1].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        part=next(x.get('Target') for x in rels if x.get('Id')==rid)
        s=ET.fromstring(z.read(posixpath.normpath(posixpath.join('ppt',part)).lstrip('/')))
        return (len(s.findall('.//{*}oMath')),
                len(s.xpath('//*[local-name()="graphicFrame"][.//*[@progId="Equation.DSMT4"]]')),
                len(s.findall('.//{*}chart')))

def archive(source,project,title,target=DEFAULT,commit=False):
    """Import a reviewed one-slide figure on a copy, validate it, optionally commit."""
    src=Path(source).resolve(); target=Path(target).resolve()
    project=project.strip();title=title.strip()
    if not project or not title or src==target or target.suffix.lower()!='.pptx':
        raise ValueError('需要项目名、图名和独立的 PPTX 草稿')
    original=digest(target)
    cfg=layout(target); new=layout(src)
    if new['pages']!=1 or any(abs(cfg[k]-new[k])>.2 for k in ['width','height']):
        raise ValueError('草稿应为一页，尺寸与目标文件一致')
    if cfg['sections'].count(project)>1: raise ValueError('存在同名节，请先确定目标节')
    temp=src.parent/('review-'+uuid.uuid4().hex[:10])
    temp.mkdir()
    candidate=temp/'candidate.pptx'
    app=Dispatch('PowerPoint.Application')
    def ensure_free():
        if (target.parent/('~$'+target.name)).exists() or any(Path(x.FullName)==target for x in app.Presentations):
            raise RuntimeError('目标文件已打开，请保留草稿，等待保存并关闭后再合并')
        if digest(target)!=original: raise RuntimeError('目标文件已变化，请基于新版本重新合并')
    if commit: ensure_free()
    if original:
        snapshot=temp/'original.pptx'
        shutil.copyfile(target,snapshot)
        if digest(snapshot)!=original: raise RuntimeError('读取期间源文件发生变化')
        doc=app.Presentations.Open(str(snapshot),-1,0,0)
    else:
        doc=app.Presentations.Add(0)
        doc.PageSetup.SlideWidth=cfg['width'];doc.PageSetup.SlideHeight=cfg['height']
    try:
        secs=doc.SectionProperties
        old=[s.SlideID for s in doc.Slides]
        old_names=[secs.Name(i) for i in range(1,secs.Count+1)]
        existing=old_names.index(project)+1 if project in old_names else None
        pos=sum(secs.SlidesCount(i) for i in range(1,existing+1)) if existing else len(old)
        added=doc.Slides.InsertFromFile(str(src),pos,1,1)
        if added!=1: raise RuntimeError('插入失败')
        slide=doc.Slides(pos+1)
        if not existing:
            if not secs.Count and old:
                secs.AddBeforeSlide(1,'原有页面' if project!='原有页面' else '原有页面（未分类）')
            secs.AddBeforeSlide(pos+1,project)
        elif slide.sectionIndex!=existing:
            slide.MoveToSectionStart(existing)
            if slide.SlideIndex!=pos+1: slide.MoveTo(pos+1)
        slide.Name=f'{project}｜{title} [{slide.SlideID}]'
        slide.Tags.Add('PROJECT',project);slide.Tags.Add('FIGURE',title)
        doc.SaveAs(str(candidate),24)
    finally:
        doc.Saved=True
        doc.Close()
    if signature(src,1)!=signature(candidate,pos+1):
        raise RuntimeError('合并前后的公式或图表数量不一致')
    doc=app.Presentations.Open(str(candidate),-1,0,0)
    try:
        ids=[s.SlideID for s in doc.Slides]
        s=doc.Slides(pos+1)
        sections=doc.SectionProperties
        names=[sections.Name(i) for i in range(1,sections.Count+1)]
        if (len(ids)!=len(old)+1 or ids[:pos]+ids[pos+1:]!=old or
                sections.Name(s.sectionIndex)!=project or names[:len(old_names)]!=old_names or
                sections.FirstSlide(s.sectionIndex)+sections.SlidesCount(s.sectionIndex)-1!=pos+1):
            raise RuntimeError('页序或分节验证失败，源文件保持原样')
        if s.Tags('PROJECT').casefold()!=project.casefold() or s.Tags('FIGURE').casefold()!=title.casefold():
            raise RuntimeError('页面标签未保留')
        s.Export(str(temp/'preview.png'),'PNG',2400)
    finally: doc.Close()
    if commit:
        ensure_free()
        staged=target.with_name('.'+uuid.uuid4().hex+'.pptx')
        with staged.open('xb') as f: f.write(candidate.read_bytes())
        ensure_free()
        if original: os.replace(staged,target)
        else: os.rename(staged,target)
        if digest(target)!=digest(candidate): raise RuntimeError('写入后校验失败，保留备份')
    return dict(saved=commit,deck=str(target if commit else candidate),page=pos+1,
                section=project,title=title,review=str(temp))

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('--target',type=Path,default=DEFAULT)
    parser.add_argument('--word-mm',type=float,help='Word 中预定图宽（毫米），默认实测新文档第一栏')
    parser.add_argument('--source',type=Path)
    parser.add_argument('--project')
    parser.add_argument('--title')
    parser.add_argument('--commit',action='store_true')
    args=parser.parse_args()
    if args.source:
        if not args.project or not args.title: parser.error('需提供 --project 和 --title')
        out=archive(args.source,args.project,args.title,args.target,args.commit)
    else: out=inspect(args.target,args.word_mm)
    print(json.dumps(out,ensure_ascii=False))
