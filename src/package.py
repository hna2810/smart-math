"""Build a personal, portable package. No dependency downloads at runtime."""
import zipfile
from pathlib import Path
base=Path(__file__).resolve().parent.parent
target=base/'SmartMath-0.9-Windows-x64.zip'
names=['app','src','Mau-kiem-thu','Ket-qua-mau','dev/requirements.txt','SmartMath.exe','SmartMath.Word.dll','TabWord.exe','Huong-dan.html','Thanh-phan.txt','Ke-hoach-SmartMath.html','Ke-hoach-SmartMath.pdf']
names+=['tests/'+p.name for p in (base/'tests').glob('*.py')]
def write(z,p):
    if not p.is_file() or '__pycache__' in p.parts or p.name=='writer.msi' or p.suffix=='.pyc':return
    z.write(p,'SmartMath/'+p.relative_to(base).as_posix())
with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED,compresslevel=2) as z:
    for name in names:
        p=base/name
        if not p.exists():raise FileNotFoundError(p)
        if p.is_dir():
            for f in p.rglob('*'):write(z,f)
        else:write(z,p)
        print('OK',name,flush=True)
with zipfile.ZipFile(target) as z:
    assert not z.testzip()
    print('Archive verified',len(z.namelist()),target.stat().st_size)
