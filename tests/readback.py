"""Read the generated, supported MTEF subset without importing the writer.
Check actual binary symbols/template slot order against an independent test key."""
import zipfile,io,struct
from lxml import etree as E
import olefile
from PIL import Image

def readback(blob):
    with olefile.OleFileIO(io.BytesIO(blob)) as c:
        assert c.root.clsid=='0002CE03-0000-0000-C000-000000000046'
        assert b'Equation.DSMT4\0' in c.openstream('\1CompObj').read()
        x=c.openstream('Equation Native').read()
    start,version,n=struct.unpack_from('<III',x)
    assert start==28 and version==2 and n==len(x)-start
    f=io.BytesIO(x[start:])
    def byte():return f.read(1)[0]
    def string():
        while byte():pass
    assert byte()==5
    f.read(4);string();byte()
    def seq():
        result=''
        while True:
            kind=byte()
            if kind==0:return result
            if kind in (10,11,12,13,14):continue
            if kind==19:string();continue
            if kind==17:byte();string();continue
            opt=byte()
            if kind==18:
                for _ in range(2):
                    count=byte()
                    while count:
                        v=byte()
                        count-=(v>>4)==15
                        count-=(v&15)==15
                for i in range(byte()):
                    if byte():byte()
            elif kind==1:
                result+='{'+('' if opt&1 else seq())+'}'
            elif kind==2:
                face=byte()
                assert 129<=face<=152
                result+=chr(int.from_bytes(f.read(2),'little'))
                if opt&4:byte()
            elif kind==3:
                cls=byte();var=byte();byte()
                result+={10:'root',11:'frac',27:'sub',28:'sup',29:'both',31:'vector',33:'hat'}.get(cls,'T'+str(cls))+'('+seq()+')'
            elif kind==5:
                f.read(3);r=byte();c=byte();f.read((r+4)//4+(c+4)//4);result+='matrix('+seq()+')'
            else:raise AssertionError((kind,f.tell()))
    value=seq();assert f.tell()==n
    return value[1:-1]

EXPECTED=['12','y=xsup({}{2})−3x+2','y','x=2','A','0','B','1','C','2','D','3',
'13','35','20%','14','ABC','A','AB=3 cm','AC=4 cm','BC','ABC','15','15 cmsup({}{2})',
'−3,25','16','frac({x+1}{x−2})','x=3','17','frac({3}{5})','18','root({x+1}{})','19']

def check(path):
    with zipfile.ZipFile(path) as z:
        assert not z.testzip()
        r='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
        rel={v.get('Id'):'word/'+v.get('Target') for v in E.fromstring(z.read('word/_rels/document.xml.rels'))}
        d=E.fromstring(z.read('word/document.xml'))
        names=set();vals=[]
        for obj in d.iter('{urn:schemas-microsoft-com:office:office}OLEObject'):
            assert obj.get('ProgID')=='Equation.DSMT4' and obj.get('Type')=='Embed'
            assert obj.get(r) not in names;names.add(obj.get(r))
            pic=obj.getparent().find('.//{urn:schemas-microsoft-com:vml}imagedata')
            Image.open(io.BytesIO(z.read(rel[pic.get(r)]))).verify()
            vals.append(readback(z.read(rel[obj.get(r)])))
        print(path.name,len(vals),'OLE + PNG')
        if vals!=EXPECTED:print(vals)
        assert vals==EXPECTED
        assert len(d.findall('.//{*}tc'))==4
        visible=''.join(n.text or '' for n in d.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t'))
        assert all(x in visible for x in ('101','2025','90 phút','2,0 điểm','1/1','1/2x','x2'))
        return vals
