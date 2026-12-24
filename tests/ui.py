from main import *
app=QApplication([])
from PySide6.QtGui import QFontDatabase
for f in ('segoeui','segoeuib','seguisb','consola','times','seguisym'):
    QFontDatabase.addApplicationFont('C:/Windows/Fonts/'+f+'.ttf')
print(app.platformName(),len(QFontDatabase.families()))
app.setStyle('Fusion')
app.setStyleSheet((ROOT/'style.qss').read_text(encoding='utf8'))
win=Main();win.setAttribute(Qt.WA_DontShowOnScreen);win.resize(1210,776);win.show()
def shot(name):
    for _ in range(4):app.processEvents()
    assert win.grab().save(str(APP/'tests'/(name+'.png')))
shot('home')
w=Work(APP/'Mau-kiem-thu/De-101.docx').load()
win.loaded(([w],[]));win.filter.setCurrentIndex(1);win.table.selectRow(0);win.render();shot('review')
assert win.table.rowCount()==3
win.tex.setText(r'\sqrt{x+1}');win.decide(True)
win.decide(False);win.decide(False)
assert win.save.isEnabled() and sum(i.accept for i in w.items)==33
win.filter.setCurrentIndex(0);win.table.selectRow(1);win.render();shot('list')
win.resize(1024,690);shot('small')
p=Work(APP/'Mau-kiem-thu/De-101-chu.pdf').load()
win.loaded(([p],[]));win.render();shot('pdf-list')
dlg=PageDialog(p,win);dlg.setAttribute(Qt.WA_DontShowOnScreen);dlg.show();app.processEvents();dlg.paintpage()
app.processEvents();dlg.grab().save(str(APP/'tests/compare.png'))
dlg.approve();assert p.reviewed
dlg.close()
win.resize(1200,790);win.select_file(0)
win.table.selectRow(4);win.render();shot('multiple')
print('Qt OK')
