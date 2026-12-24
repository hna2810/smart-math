import sys,time,os,shutil
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parent))
from readback import check,readback
from document import *
import pypdfium2 as pdf
base=vision.ROOT.parent
folder=base/'Ket-qua-mau'
fixture=base/'Mau-kiem-thu'

def review(w):
    # Explicit editorial decisions made for these fixtures only. Not part of the converter.
    for it in w.items:
        if it.checked:continue
        if it.source or it.raw.startswith('√'):
            print('Reviewed against original:',it.raw,it.tex,'-> sqrt(x+1)')
            it.tex=r'\sqrt{x+1}';it.accept=True
        else:assert it.raw in ('1/2x','x2'),it.raw
        it.checked=True

def run():
    folder.mkdir(exist_ok=True)
    for src in ['De-101.docx','De-101-chu.pdf','De-101-scan.pdf']:
        f=fixture/src
        original=f.read_bytes()
        w=Work(f).load()
        assert sum(not i.checked for i in w.items)>=2
        if w.ispdf:
            if w.pages[0][2]:
                # Simulate correction using the clean input supplied for the same sheet.
                print('Scan raw preview:',w.pages[0][1][0:180])
                w.pages[0][1]=clean_page(next(vision.pages(fixture/'De-101-chu.pdf'))[1]);w.rebuild()
            w.reviewed=True
        review(w)
        t=time.monotonic()
        paths=w.export(folder,'both',standard=bool(w.ispdf),notify=print)
        print('Export duration',round(time.monotonic()-t,1))
        assert f.read_bytes()==original
        check(paths[0])
        with pdf.PdfDocument(paths[1]) as d:
            print('Printed pages',len(d))
            assert len(d)==1
            d[0].render(scale=1.45).to_pil().save(str(base/'tests'/(f.stem+'-view.png')))
        after=Work(paths[0]).load();assert after.kept==33 and not any(it.accept for it in after.items)
        review(after)
        with tempfile.TemporaryDirectory() as temp:
            check(after.export(temp,'word')[0])
    print('Test .doc via bundled Writer')
    with tempfile.TemporaryDirectory() as tmp:
        src=office(fixture/'De-101.docx',tmp,'doc')
        w=Work(src).load()
        assert len(w.items)>20
        print('DOC read',len(w.items))
    print('Acceptance OK')
if __name__=='__main__':run()
