import sys,os,time,tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parent))
from readback import check
from main import *
import docx
app=QApplication([]);app.setStyle('Fusion');app.setStyleSheet((ROOT/'style.qss').read_text(encoding='utf8'))
ui=Main();ui.setAttribute(Qt.WA_DontShowOnScreen);ui.show()
def fail(p,t,s):
    print('ERROR',s,flush=True);os._exit(3)
QMessageBox.warning=fail
def wait():
    start=time.monotonic()
    while ui.worker and time.monotonic()-start<220:
        app.processEvents();time.sleep(.04)
    assert not ui.worker
    print('Duration',round(time.monotonic()-start,2),flush=True)
ui.sample();wait()
ui.filter.setCurrentIndex(1)
ui.tex.setText(r'\sqrt{x+1}');ui.decide(True);ui.decide(False);ui.decide(False)
assert ui.save.isEnabled()
with tempfile.TemporaryDirectory() as td:
    ui.outpath=td;ui.mode.setCurrentIndex(0);ui.export();wait()
    check(next(Path(td).glob('*.docx')))
    assert next(Path(td).glob('*.pdf')).stat().st_size>20000
    # Stress test for a long file and distinct object IDs.
    d=docx.Document()
    for n in range(1,101):
        p=d.add_paragraph('Câu '+str(n)+'. Cho ')
        p.add_run('x').italic=True;p.add_run('^2 + 2x = '+str(n)+'. Tính x.')
    q=Path(td)/'100.docx';d.save(q)
    w=Work(q).load();print('Stress count',len(w.items));assert len(w.items)==300
    out=w.export(td,'word')[0]
    assert Work(out).load().kept==300
print('Worker PDF, DOCX, 300 objects OK')
