"""OOXML editing on a copy. The input file is never written to."""
import re,os,io,subprocess,tempfile,zipfile,copy,uuid,contextlib
from pathlib import Path
from dataclasses import dataclass,field
from lxml import etree as E
from PIL import Image
import docx
from docx.shared import Pt,Mm
import mathtype as mt
from recognize import detect,normalize,omml
import vision

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
O='{urn:schemas-microsoft-com:office:office}'
V='{urn:schemas-microsoft-com:vml}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
REL='{http://schemas.openxmlformats.org/package/2006/relationships}'
CT='{http://schemas.openxmlformats.org/package/2006/content-types}'
D='word/document.xml'
RELS='word/_rels/document.xml.rels'
TYPES='[Content_Types].xml'
OFFICE=vision.ROOT/'office/program/soffice.com'
def xml(data):return E.fromstring(data,E.XMLParser(resolve_entities=False,no_network=True))
def dump(elem):return E.tostring(elem,encoding='utf-8',xml_declaration=True,standalone=True)
def office(source,dest,fmt):
    # Each run receives its own user profile with macros disabled and no shared instance.
    if not OFFICE.exists():raise RuntimeError('Không tìm thấy bộ chuyển đổi Writer')
    with tempfile.TemporaryDirectory(prefix='SmartMathLO-') as tmp:
        user=Path(tmp)/'user';user.mkdir()
        (user/'registrymodifications.xcu').write_text('<oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item><item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="UseOpenCL" oor:op="fuse"><value>false</value></prop></item></oor:items>')
        a=[str(OFFICE),'-env:UserInstallation='+Path(tmp).as_uri(),'--headless','--nologo','--norestore','--nodefault','--convert-to',fmt,'--outdir',str(dest),str(Path(source).resolve())]
        env=dict(os.environ,SAL_DISABLE_OPENCL='1',SAL_DISABLESKIA='1',PATH=str(vision.ROOT/'runtime')+';'+os.environ['PATH'])
        p=subprocess.run(a,env=env,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW,timeout=170)
        out=Path(dest)/(Path(source).stem+'.'+fmt)
        if p.returncode or not out.exists() or out.stat().st_size<100:
            raise ValueError('Writer không chuyển được tệp. Kiểm tra tệp có khóa hoặc hỏng. '+p.stdout.decode('utf8','replace')[-190:])
        return out
def source_bytes(path):
    if path.suffix.lower()=='.doc':
        with tempfile.TemporaryDirectory() as t:return office(path,t,'docx').read_bytes()
    return path.read_bytes()

def word_from_pages(texts,figures=None):
    d=docx.Document()
    section=d.sections[0];section.page_width=Mm(210);section.page_height=Mm(297)
    section.left_margin=section.right_margin=Mm(20);section.top_margin=section.bottom_margin=Mm(18)
    style=d.styles['Normal'];style.font.name='Times New Roman';style.font.size=Pt(13)
    style.paragraph_format.space_after=Pt(6)
    for i,text in enumerate(texts):
        if i:d.add_page_break()
        for line in text.splitlines():
            line=line.strip()
            if not line:continue
            if figures and line in figures:
                from docx.shared import Inches
                data,ratio=figures[line]
                d.add_picture(io.BytesIO(data),width=Inches(min(6.4,max(.45,ratio*8.27))))
                d.paragraphs[-1].alignment=1
                continue
            labels=list(re.finditer(r'(?<!\w)([A-D])\.\s*',line))
            if len(labels)==4 and ''.join(m[1] for m in labels)=='ABCD' and labels[0].start()==0:
                row=d.add_table(rows=1,cols=4).rows[0]
                for n,m in enumerate(labels):row.cells[n].text=line[m.start():labels[n+1].start() if n<3 else None].strip()
            else:
                p=d.add_paragraph()
                m=re.match(r'^(Câu\s+\d+[.:])',line,re.I)
                if m:p.add_run(m[0]).bold=True
                p.add_run(line[m.end() if m else 0:])
    b=io.BytesIO();d.save(b);return b.getvalue()

def clean_page(text):
    # A PDF fraction may be returned as two separate, vertically ordered lines.
    return re.sub(r'\n(\d+[a-z]?)\n(\d+[a-z]?)\n(?=[a-zà-ỹ])',r' \1/\2 ',text.strip())
@dataclass
class Item:
    raw:str
    tex:str
    kind:str
    reason:str
    context:str
    start:int
    end:int
    source:bytes=b''
    accept:bool=False
    checked:bool=False
    error:str=''
    def __post_init__(self):
        self.checked=not self.reason
        self.accept=self.checked

@dataclass
class Block:
    paragraph:int
    nodes:list
    value:str=''
    items:list=field(default_factory=list)
    special:bool=False
    lengths:list=field(default_factory=list)

def append_run(p,txt,orig):
    r=E.SubElement(p,W+'r')
    rp=orig.find(W+'rPr')
    if rp is not None:r.append(copy.deepcopy(rp))
    t=E.SubElement(r,W+'t');t.set('{http://www.w3.org/XML/1998/namespace}space','preserve');t.text=txt
    return r

class Work:
    def __init__(self,path):
        self.path=Path(path).resolve()
        self.pages=[];self.figures={};self.blocks=[];self.items=[];self.warnings=[];self.kept=0
        self.ispdf=self.path.suffix.lower()=='.pdf'
        self.reviewed=False
    def load(self,notify=lambda s:None):
        if self.ispdf:
            for im,text,scan in vision.pages(self.path):
                notify('Đọc trang '+str(len(self.pages)+1))
                im.thumbnail((1600,2150));buf=io.BytesIO();im.save(buf,'JPEG',quality=89)
                self.pages.append([buf.getvalue(),clean_page(text),scan])
            if not self.pages:raise ValueError('PDF không có trang')
            self.rebuild(notify)
        else:self.analyse(source_bytes(self.path),notify)
        return self
    def rebuild(self,notify=lambda s:None):
        self.analyse(word_from_pages([p[1] for p in self.pages],self.figures),notify)
        self.warnings.append('PDF dựng lại theo nội dung đã duyệt. Hãy khoanh vùng để giữ hình cần thiết.')
    def analyse(self,blob,notify=lambda s:None):
        self.items=[];self.blocks=[];self.warnings=[];self.kept=0
        with zipfile.ZipFile(io.BytesIO(blob)) as z:
            if sum(p.file_size for p in z.infolist())>512*1024**2:raise ValueError('Gói DOCX sau giải nén vượt 512 MB')
            self.files={p:z.read(p) for p in z.namelist()}
        if any('vbaproject.bin' in s.lower() for s in self.files):raise ValueError('Hãy lưu thành .docx không chứa macro')
        root=xml(self.files[D]);rels=xml(self.files.get(RELS,('<Relationships xmlns="'+REL[1:-1]+'"/>').encode()))
        self.root=root;self.media={r.get('Id'):r.get('Target') for r in rels if r.get('TargetMode')!='External'}
        self.kept=sum(1 for o in root.iter(O+'OLEObject') if (o.get('ProgID') or '').startswith('Equation.DSMT'))
        skipped=0;auto=0
        for index,p in enumerate(root.iter(W+'p')):
            if p.find('./'+W+'pPr/'+W+'numPr') is not None:auto+=1
            context=''.join(t.text or '' for t in p.iter(W+'t'))
            runs=[];fields=0
            def flush():
                if not runs:return
                values=[''.join(t.text or '' for t in r.findall(W+'t')) for r in runs]
                kinds=[r.find('./'+W+'rPr/'+W+'vertAlign') for r in runs]
                lengths=[]
                for j,k in enumerate(kinds):
                    orig=values[j]
                    if k is not None and orig.isdigit() and k.get(W+'val') in ('superscript','subscript'):
                        values[j]=orig.translate(str.maketrans('0123456789','⁰¹²³⁴⁵⁶⁷⁸⁹' if k.get(W+'val')=='superscript' else '₀₁₂₃₄₅₆₇₈₉'))
                    lengths.append(len(orig))
                val=''.join(values);b=Block(index,list(runs),val,lengths=lengths)
                for a,end,tex,kind,reason in detect(val):
                    excerpt=val[max(a-58,0):end+74]
                    b.items.append(Item(val[a:end],tex,kind,reason,excerpt,a,end))
                runs.clear()
                if b.items:self.blocks.append(b)
            for r in p:
                fc=r.find(W+'fldChar')
                if fc is not None:
                    fields=max(0,fields+{'begin':1,'end':-1}.get(fc.get(W+'fldCharType'),0))
                if r.tag==W+'r' and not fields and all(x.tag in (W+'rPr',W+'t') for x in r) and r.find(W+'t') is not None:
                    runs.append(r);continue
                flush()
                if r.tag in (M+'oMath',M+'oMathPara'):
                    err=''
                    try:
                        if r.tag==M+'oMathPara' and len(r.findall(M+'oMath'))!=1:raise ValueError()
                        val=omml(r.find(M+'oMath') if r.tag==M+'oMathPara' else r)
                        tex=normalize(val)
                    except Exception:tex='';val='Equation';err='Cấu trúc phức tạp. Nhập TeX hoặc giữ nguyên.'
                    self.blocks.append(Block(index,[r],items=[Item(val,tex,'Equation',err,context,0,1)],special=True))
                elif r.tag==W+'r' and r.find(W+'drawing') is not None and r.find(W+'t') is None:
                    blip=r.find('.//'+A+'blip')
                    if blip is None:continue
                    target=self.media.get(blip.get(R+'embed'),'')
                    data=self.files.get('word/'+target) or self.files.get(target.lstrip('/'))
                    if not data or any(pic[0]==data for pic in self.figures.values()):continue
                    try:
                        img=Image.open(io.BytesIO(data))
                        if img.width*img.height>9000000 or img.height>img.width*1.7 or img.width<18:
                            skipped+=1;continue
                        notify('Đọc công thức từ ảnh trong Word…')
                        tex=vision.formula(img)
                    except Exception:tex=''
                    obj=Item('Ảnh trong Word',tex,'Ảnh','Đối chiếu ảnh. Giữ nguyên nếu là hình minh họa.',context,0,1,data)
                    self.blocks.append(Block(index,[r],items=[obj],special=True))
            flush()
        if skipped:self.warnings.append(f'Đã giữ {skipped} ảnh ngoài kích cỡ nhận diện.')
        if auto:self.warnings.append('Số thứ tự tự động của Word được giữ nguyên để không làm hỏng danh sách.')
        self.items=[i for b in self.blocks for i in b.items]
        for i in self.items:
            if not i.tex:continue
            try:mt.mtef(i.tex)
            except Exception:
                i.accept=False;i.checked=False;i.reason='Cần kiểm tra cấu trúc TeX.'
    def export(self,destination,mode='both',standard=False,pt=13,notify=lambda s:None):
        if self.ispdf and not self.reviewed:raise ValueError('Vui lòng duyệt các trang PDF trước khi xuất')
        if any(not i.checked for i in self.items):raise ValueError('Vẫn có mục chưa được duyệt')
        folder=Path(destination).resolve();folder.mkdir(parents=True,exist_ok=True)
        base=self.path.stem+' - SmartMath'
        suffix='';k=1
        while any((folder/(base+suffix+'.'+e)).exists() for e in ['docx','pdf','txt']):
            k+=1;suffix=' ('+str(k)+')'
        base+=suffix
        package=Output(self,standard,pt)
        generated=package.create(notify)
        with tempfile.TemporaryDirectory(prefix='SM-',dir=folder) as tmp:
            tmp=Path(tmp)
            name=tmp/(base+'.docx')
            name.write_bytes(generated)
            paths=[]
            if mode!='pdf':paths.append(name)
            if mode!='word':
                notify('Dàn trang bản in PDF…')
                printdir=tmp/'print';printdir.mkdir()
                printinput=printdir/name.name
                print_copy(name,printinput)
                pdf=office(printinput,tmp,'pdf')
                paths.append(pdf)
            log=tmp/(base+'.txt')
            lines=['SMART MATH  |  '+self.path.name,f'Tạo mới {len(package.created)} đối tượng OLE. Giữ {self.kept} đối tượng có sẵn.',
                   'Đã kiểm tra cấu trúc. Cần thử nhấp đúp với MathType Desktop.',*self.warnings,'']
            for j,i in enumerate(self.items):
                lines.append(f'{j+1:03}. '+('Đã chuyển' if i.accept else 'Giữ nguyên')+'   '+i.kind+'   '+i.raw+'   '+i.tex)
            log.write_text('\n'.join(lines),encoding='utf-8-sig')
            paths.append(log)
            for item in paths: os.rename(item,folder/item.name)
        return [folder/item.name for item in paths]

def print_copy(source,dest):
    """Keep the Word file intact. Render with the identical cached image as an inline DrawingML picture."""
    doc=docx.Document(str(source))
    for o in list(doc.element.iter(W+'object')):
        pic=o.find('.//'+V+'imagedata')
        ole=o.find(O+'OLEObject')
        if pic is None or ole is None or not ole.get('ProgID','').startswith('Equation.'):continue
        try:
            width=int(o.get(W+'dxaOrig'))/20
            height=int(o.get(W+'dyaOrig'))/20
            blob=doc.part.related_parts[pic.get(R+'id')].blob
            run=docx.text.run.Run(o.getparent(),doc)
            inline=run.add_picture(io.BytesIO(blob),width=Pt(width),height=Pt(height))._inline
            for att in ('distT','distB','distL','distR'):inline.set(att,'0')
            o.getparent().remove(o)
        except Exception:continue
    doc.save(str(dest))

class Output:
    def __init__(self,work,standard,pt):
        self.work=work;self.standard=standard;self.pt=int(pt)
        self.files=work.files.copy();self.root=xml(self.files[D])
        self.rels=xml(self.files.get(RELS,('<Relationships xmlns="'+REL[1:-1]+'"/>').encode()))
        self.types=xml(self.files[TYPES]);self.created={}
        self.prefix='sm'+uuid.uuid4().hex[:10]
        self.shapes={v.get('id') for v in self.root.iter(V+'shape')}
        self.nextid=4000
        for ext,mime in [('png','image/png'),('bin','application/vnd.openxmlformats-officedocument.oleObject')]:
            if not any(t.get('Extension')==ext for t in self.types):
                t=E.Element(CT+'Default',Extension=ext,ContentType=mime);self.types.insert(0,t)
    def attach(self,rid,path,kind,data):
        E.SubElement(self.rels,REL+'Relationship',Id=rid,Type=R[1:-1]+'/'+kind,Target=path)
        self.files['word/'+path]=data
    def place(self,p,item,original):
        rp=original.find(W+'rPr')
        def prop(tag):
            e=None if rp is None else rp.find(W+tag)
            return None if e is None else e.get(W+'val','1')
        bold=prop('b') not in (None,'0','false','off')
        color=prop('color') or ''
        if self.standard or not re.fullmatch('[0-9a-fA-F]{6}',color):color='000000'
        pt=self.pt
        if not self.standard and (prop('sz') or '').isdigit():pt=max(6,min(60,round(int(prop('sz'))/2)))
        try:blob,png,width,height,depth=mt.build(item.tex,pt,bold,color)
        except Exception as e:
            item.error='Không tạo được công thức. Chỉnh TeX hoặc giữ nguyên.'
            raise ValueError(f'Kiểm tra “{item.raw}” ({item.tex}) • '+str(e)[:130]) from e
        key=self.prefix+str(len(self.created)+1)
        self.nextid+=1
        while '_x0000_i'+str(self.nextid) in self.shapes:self.nextid+=1
        sid='_x0000_i'+str(self.nextid)
        target='embeddings/'+key+'.bin'
        self.attach(key+'O',target,'oleObject',blob)
        self.attach(key+'I','media/'+key+'.png','image',png)
        self.created['word/'+target]=mt.verify(blob)
        r=E.SubElement(p,W+'r');pr=E.SubElement(r,W+'rPr')
        E.SubElement(pr,W+'position',{W+'val':str(-round(depth*2))})
        obj=E.SubElement(r,W+'object',{W+'dxaOrig':str(round(width*20)),W+'dyaOrig':str(round(height*20))},nsmap={'o':O[1:-1],'v':V[1:-1],'r':R[1:-1]})
        if len(self.created)==1 and not any(t.get('id')=='_x0000_t75' for t in self.root.iter(V+'shapetype')):
            st=E.SubElement(obj,V+'shapetype',{'id':'_x0000_t75','coordsize':'21600,21600',O+'spt':'75',O+'preferrelative':'t','path':'m@4@5l@4@11@9@11@9@5xe','filled':'f','stroked':'f'})
            E.SubElement(st,V+'stroke',joinstyle='miter')
            fs=E.SubElement(st,V+'formulas')
            for eq in ('if lineDrawn pixelLineWidth 0','sum @0 1 0','sum 0 0 @1','prod @2 1 2','prod @3 21600 pixelWidth','prod @3 21600 pixelHeight','sum @0 0 1','prod @6 1 2','prod @7 21600 pixelWidth','sum @8 21600 0','prod @7 21600 pixelHeight','sum @10 21600 0'):
                E.SubElement(fs,V+'f',eqn=eq)
            E.SubElement(st,V+'path',{'gradientshapeok':'t',O+'connecttype':'rect',O+'extrusionok':'f'})
            E.SubElement(st,O+'lock', {V+'ext':'edit','aspectratio':'t'})
        shape=E.SubElement(obj,V+'shape',{'id':sid,'type':'#_x0000_t75','style':f'width:{width:.2f}pt;height:{height:.2f}pt',O+'ole':'','alt':item.tex})
        E.SubElement(shape,V+'imagedata',{R+'id':key+'I',O+'title':''})
        E.SubElement(obj,O+'OLEObject',{'Type':'Embed','ProgID':mt.PROGID,'ShapeID':sid,'DrawAspect':'Content','ObjectID':'_'+str(1000000000+uuid.uuid4().int%1000000000),R+'id':key+'O'})
    def create(self,notify):
        orig=list(self.work.root.iter(W+'p'));pars=list(self.root.iter(W+'p'))
        mapping={a:b for p,q in zip(orig,pars) for a,b in zip(p,q)}
        for j,b in enumerate(self.work.blocks):
            accepted=[i for i in b.items if i.accept]
            if not accepted:continue
            if j%10==0:notify(f'Tạo công thức • {j+1}/{len(self.work.blocks)} đoạn')
            p=pars[b.paragraph];first=mapping[b.nodes[0]];tmp=E.Element('tmp')
            if b.special:self.place(tmp,accepted[0],first)
            else:
                boundaries=[];pos=0
                for n,ln in zip(b.nodes,b.lengths):
                    boundaries.append((pos,pos+ln,n));pos+=ln
                def keep(start,end):
                    for l,h,r in boundaries:
                        if h>start and l<end:
                            value=''.join(t.text or '' for t in r.findall(W+'t'))
                            append_run(tmp,value[max(l,start)-l:min(h,end)-l],r)
                pos=0
                for i in accepted:
                    keep(pos,i.start)
                    n=next(r for l,h,r in boundaries if l<=i.start<h)
                    self.place(tmp,i,n);pos=i.end
                keep(pos,len(b.value))
            idx=p.index(first)
            for r in b.nodes:p.remove(mapping[r])
            for n in list(tmp):p.insert(idx,n);idx+=1
        if self.standard:
            for r in self.root.iter(W+'r'):
                if r.find(W+'t') is None:continue
                pr=r.find(W+'rPr')
                if pr is None:pr=E.Element(W+'rPr');r.insert(0,pr)
                for t,att in [('rFonts',{'ascii':'Times New Roman','hAnsi':'Times New Roman'}),('sz',{'val':str(self.pt*2)}),('color',{'val':'000000'})]:
                    prior=pr.find(W+t)
                    if prior is not None:pr.remove(prior)
                    E.SubElement(pr,W+t,{W+k:v for k,v in att.items()})
            for sect in self.root.iter(W+'sectPr'):
                size=sect.find(W+'pgSz')
                if size is None:size=E.SubElement(sect,W+'pgSz')
                w,h=('16838','11906') if size.get(W+'orient')=='landscape' else ('11906','16838')
                size.set(W+'w',w);size.set(W+'h',h)
        self.files[D]=dump(self.root);self.files[TYPES]=dump(self.types);self.files[RELS]=dump(self.rels)
        out=io.BytesIO()
        with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
            for k,v in self.files.items():z.writestr(k,v)
        with zipfile.ZipFile(io.BytesIO(out.getvalue())) as z:
            links={r.get('Id'):'word/'+r.get('Target') for r in xml(z.read(RELS))}
            seen=set()
            for o in xml(z.read(D)).iter(O+'OLEObject'):
                target=links.get(o.get(R+'id'))
                if target in self.created:
                    mt.verify(z.read(target),self.created[target])
                    seen.add(target)
            if set(self.created)!=seen:raise ValueError('Thiếu liên kết công thức DOCX')
        return out.getvalue()
