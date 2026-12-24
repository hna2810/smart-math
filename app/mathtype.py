"""Write MTEF v5 records to a Windows structured storage, plus a separate print preview.
References: https://rtf2latex2e.sourceforge.net/MTEF5.html and MS-OLEDS.
Only representable formula trees may be emitted. Never activate an input object.
"""
from functools import lru_cache
import io,struct,re,uuid,os,tempfile
from pathlib import Path
from lxml import etree as ET
from PIL import Image
import olefile
import pythoncom as com
from latex2mathml.converter import convert

CLSID="0002CE03-0000-0000-C000-000000000046"
PROGID="Equation.DSMT4"
def dimensions(arr):
    digits=''.join(x+'f' for x in arr)
    return bytes([len(arr)])+bytes.fromhex(digits+'0'*(len(digits)%2))

def prefs(pt,bold):
    definitions=b'\x13WinAllBasicCodePages\0\x11\x05Times New Roman\0\x11\x03Symbol\0\x11\x05Courier New\0\x11\x04MT Extra\0'
    sizes=dimensions(['2'+str(pt),'458','442','4150','4100','475','4150','21'])
    spaces=dimensions(['4'+n for n in '150 150 100 45 25 8 25 10 100 35 10 8 5 2a5 8 8 100 100 0 8 17 8 100 12a5 45 5 5 5 5 10 20 20 20'.split()])
    styles=[(1,0),(1,0),(1,2),(2,2),(2,0),(2,0),(1,1),(1,0),(3,0),(1,0),(4,0)]
    return definitions+b'\x12\0'+sizes+spaces+bytes([12])+b''.join(bytes([f,s|int(bold)]) for f,s in styles)+b'\0'

def line(content):
    return b'\1\0'+content+b'\0' if content else b'\1\1'
def tmpl(kind,variant,body):
    return bytes((3,0,kind,variant,0))+body+b'\0'
symbols={'−':45,'×':180,'÷':184,'±':177,'≤':163,'≥':179,'≠':185,'∈':206,'∞':165,'∑':229,'∫':242,'∏':213,'→':174,'⋅':215,'≈':187}
greek=dict(zip('αβγδεζηθικλμνξοπρστυφχψω','abgdezhqiklmnxoprstufcyw'))
def char(c,face):
    if ord(c)>65535: raise ValueError('Ký hiệu ngoài phạm vi MathType')
    code=None
    if c in symbols: code=symbols[c]; face=6
    elif c in '=+<>': code=ord(c);face=6
    elif c.lower() in greek:
        code=ord(greek[c.lower()].upper() if c.isupper() else greek[c]);face=5 if c.isupper() else 4
    elif c.isdecimal():face=8
    elif c in '.,;:!%()[]{}|°/':face=1
    return struct.pack('<BBBH',2,4 if code else 0,128+face,ord(c))+(bytes([code]) if code else b'')

def encode(node,depth=0):
    tag=ET.QName(node).localname
    if tag=='mtable':
        rows=len(node);cols=max(map(len,node),default=0)
        if not(0<rows<=40 and 0<cols<=30):raise ValueError('Kích thước ma trận')
        align=1 if node[0][0].get('columnalign')=='left' else 2
        header=bytes((5,0,4,align,3,rows,cols))+bytes((rows+4)//4+(cols+4)//4)
        return header+b''.join(line(encode(row[c],depth) if c<len(row) else b'') for row in node for c in range(cols))+b'\0'
    if tag=='mrow' and len(node) in (2,3) and ET.QName(node[1]).localname=='mtable' and node[0].text in ('(','{','[','|'):
        left=node[0].text;right=node[-1].text if len(node)==3 else ''
        return tmpl({'(':1,'{':2,'[':3,'|':4}[left],3 if right else 1,line(encode(node[1],depth))+char(left,1)+(char(right,1) if right else b''))
    if tag in ('math','mrow','mstyle','mpadded','mtd'):
        return b''.join(encode(e,depth) for e in node)
    if tag in ('mi','mo','mn','mtext','ms'):
        s=(node.text or '').replace('-','−')
        if '\\' in s:raise ValueError('Chưa hỗ trợ lệnh '+s)
        face={'mi':3 if len(s)==1 else 2,'mo':6,'mn':8}.get(tag,1)
        if tag=='mo' and s.isalpha() and len(s)>1:face=2
        if node.get('mathvariant')=='normal':face=1
        return b''.join(char(c,face) for c in s if c not in '\u2061\u2062')
    if tag=='mspace':return char(' ',1)
    sz=bytes([10+min(2,depth)]);small=bytes([10+min(2,depth+1)])
    if tag=='mfrac':
        return tmpl(11,0,line(encode(node[0],depth))+line(encode(node[1],depth)))
    if tag in ('msqrt','mroot'):
        root=tag=='mroot'
        body=encode(node[0],depth) if root else b''.join(encode(e,depth) for e in node)
        return tmpl(10,int(root),line(body)+small+line(encode(node[1],depth+1) if root else b''))+sz
    if tag in ('msub','msup','msubsup'):
        sub=encode(node[1],depth+1) if tag!='msup' else b''
        sup=encode(node[-1],depth+1) if tag!='msub' else b''
        return encode(node[0],depth)+tmpl({'msub':27,'msup':28,'msubsup':29}[tag],0,small+line(sub)+line(sup))+sz
    if tag=='mover' and (node[-1].text or '') in ('→','⃗','⟶'):
        return tmpl(31,2,line(encode(node[0],depth)))
    if tag=='mover' and (node[-1].text or '') in ('^','ˆ','̂'):
        return tmpl(33,0,line(encode(node[0],depth)))
    if tag=='mover' and (node[-1].text or '') in ('¯','‾'):
        return tmpl(13,0,line(encode(node[0],depth)))
    raise ValueError('Dạng toán cần xem lại: '+tag)

def mtef(tex,pt=13,bold=False):
    if len(tex)>800 or not tex.strip() or tex.count('{')>100 or re.search(r'\\(def|newcommand|renewcommand|input|include|href|url|class|require|color|html|csname|catcode)',tex):
        raise ValueError('Nội dung không được hỗ trợ')
    root=ET.fromstring(convert(tex).encode(),ET.XMLParser(resolve_entities=False,no_network=True))
    if re.fullmatch(r'\\mathrm\{[A-Za-z]\}',tex):
        for mi in root.iter('{*}mi'):mi.set('mathvariant','normal')
    data=encode(root)
    if not data: raise ValueError('Công thức trống')
    return b'\x05\x01\x00\x06\x09DSMT6\0\x01'+prefs(pt,bold)+b'\x0a'+line(data)+b'\0'

def ole(data):
    # Native IStorage provides sector allocation, stream directory and class ID.
    mem=com.CreateILockBytesOnHGlobal()
    doc=com.StgCreateDocfileOnILockBytes(mem,0x1012,0)
    doc.SetClass(com.MakeIID('{'+CLSID+'}'))
    comp=struct.pack('<III',0xfffe0001,0x00010002,0xffffffff)+uuid.UUID(CLSID).bytes_le
    comp+=struct.pack('<I',9)+b'Equation\0'+struct.pack('<I',0xfffffffe)+b'DNQE'+struct.pack('<I',15)+PROGID.encode()+bytes(5)
    native=struct.pack('<7I',28,2,len(data),0,0,0,0)+data
    for name,value in [('\1CompObj',comp),('\1Ole',struct.pack('<5I',0x02000001,0,0,0,0)),('\3ObjInfo',struct.pack('<3H',0,3,1)),('Equation Native',native)]:
        stream=doc.CreateStream(name,0x1012,0,0)
        stream.Write(value)
        del stream
    doc.Commit(0); del doc
    result=mem.ReadAt(0,mem.Stat(1)[2])
    verify(result,data)
    return result

def verify(blob,expected=None):
    with olefile.OleFileIO(io.BytesIO(blob)) as stg:
        if stg.root.clsid.upper()!=CLSID: raise ValueError('Sai lớp OLE')
        native=stg.openstream('Equation Native').read()
        size,version,n=struct.unpack_from('<III',native)
        if size!=28 or version!=2 or len(native)-size!=n or native[28]!=5 or native[-2:]!=b'\0\0':
            raise ValueError('Dữ liệu MTEF hỏng')
        if expected is not None and expected!=native[size:]:raise ValueError('Dữ liệu nhúng thay đổi')
        return native[size:]

@lru_cache(1)
def renderer():
    os.environ.setdefault('MPLCONFIGDIR',str(Path(os.getenv('LOCALAPPDATA',tempfile.gettempdir()))/'SmartMath'/'fontcache'))
    import matplotlib
    matplotlib.use('Agg')
    matplotlib.rcParams.update({'mathtext.fontset':'stix','mathtext.default':'it'})
    from matplotlib.mathtext import MathTextParser
    return MathTextParser('agg')

def array_image(env,body,pt,bold,color):
    rows=[row.split('&') for row in body.strip().split(r'\\') if row.strip()]
    if not rows:raise ValueError('Ma trận trống')
    m=max(map(len,rows));gap=int(pt*1.9);widths=[0]*m;heights=[];imgs=[]
    for row in rows:
        cells=[]
        for j,t in enumerate(row):
            part=Image.open(io.BytesIO(preview(t.strip() or r'\,',pt,bold,color)[0]))
            widths[j]=max(widths[j],part.width);cells.append(part)
        imgs.append(cells);heights.append(max(c.height for c in cells))
    h=sum(heights)+gap*(len(rows)-1)+8;w=sum(widths)+gap*(m-1)
    if h*w>18000000:raise ValueError('Ma trận quá lớn')
    marks={'matrix':('',''),'pmatrix':('(',')'),'bmatrix':('[',']'),'vmatrix':('|','|'),'cases':(r'\{','')}[env]
    extra=int(pt*2.6);w+=extra*sum(bool(c) for c in marks)
    result=Image.new('RGBA',(w,h));y=4
    for i,row in enumerate(imgs):
        x=extra if marks[0] else 0
        for j,part in enumerate(row):
            result.alpha_composite(part,(x+(0 if env=='cases' else (widths[j]-part.width)//2),y+(heights[i]-part.height)//2));x+=widths[j]+gap
        y+=heights[i]+gap
    for j,c in enumerate(marks):
        if not c:continue
        glyph=Image.open(io.BytesIO(preview(c,pt,bold,color)[0]))
        result.alpha_composite(glyph.resize((extra,h)),(0 if j==0 else w-extra,0))
    out=io.BytesIO();result.save(out,'PNG');return out.getvalue(),w/5,h/5,max(0,h/10-pt*.25)

@lru_cache(600)
def preview(tex,pt=13,bold=False,color='000000'):
    mat=re.fullmatch(r'\\begin\{(cases|[pbv]?matrix)\}(.*?)\\end\{\1\}',tex.strip(),re.S)
    if mat:return array_image(mat[1],mat[2],pt,bold,color)
    import numpy as np
    from matplotlib.font_manager import FontProperties
    from PIL import ImageFilter
    dpi=360
    parsed=renderer().parse('$'+tex+'$',dpi=dpi,prop=FontProperties(size=pt,math_fontfamily='stix'))
    alpha=Image.fromarray(np.asarray(parsed.image))
    if bold: alpha=alpha.filter(ImageFilter.MaxFilter(3))
    ink=Image.new('RGB',alpha.size,'#'+color)
    ink.putalpha(alpha)
    out=io.BytesIO();ink.save(out,format='PNG',dpi=(dpi,dpi))
    return out.getvalue(),ink.width/5,ink.height/5,parsed.depth/5

@lru_cache(600)
def build(tex,pt=13,bold=False,color='000000'):
    return ole(mtef(tex,pt,bold)),*preview(tex,pt,bold,color)
