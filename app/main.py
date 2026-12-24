"""Desktop interface. All recognition and file generation runs in a local worker."""
import os,sys,traceback,winreg,logging,html,ctypes,json
from pathlib import Path
from PySide6.QtWidgets import *
from PySide6.QtCore import Qt,QThread,Signal,QTimer,QSettings,QSize,QCoreApplication
from PySide6.QtGui import QIcon,QPixmap,QColor,QFont
import pythoncom
from document import Work,vision,mt,OFFICE,clean_page
from recognize import normalize
ROOT=vision.ROOT
APP=ROOT.parent
SETTINGS=QSettings('SmartMathVN','SmartMath')
def panel(name='panel'):
    w=QFrame();w.setObjectName(name);return w
def box(parent=None,h=False,margin=0,space=10):
    b=(QHBoxLayout if h else QVBoxLayout)(parent)
    b.setContentsMargins(margin,margin,margin,margin);b.setSpacing(space);return b
def row(*controls):
    layout=box(h=True,space=8)
    for c in controls:
        if c is None:layout.addStretch()
        elif isinstance(c,tuple):layout.addWidget(*c)
        else:layout.addWidget(c)
    return layout
def label(s,name='',wrap=False):
    w=QLabel(s);w.setTextFormat(Qt.PlainText);w.setObjectName(name);w.setWordWrap(wrap);return w
def button(text,fn,style=''):
    b=QPushButton(text);b.clicked.connect(lambda _checked=False:fn());b.setObjectName(style)
    b.setCursor(Qt.PointingHandCursor);b.setAutoDefault(False);return b
def combo(items):
    b=QComboBox();b.addItems(items);return b
def warn(parent,e):
    QMessageBox.warning(parent,'Smart Math',str(e))
def show_image(lbl,data,width,height=160,up=False):
    pix=QPixmap()
    if not pix.loadFromData(data):lbl.setText('Không có ảnh xem trước');return
    if up or pix.width()>width or pix.height()>height:
        pix=pix.scaled(max(20,width),height,Qt.KeepAspectRatio,Qt.SmoothTransformation)
    lbl.setPixmap(pix)
def pending(w):return sum(not i.checked for i in w.items)+(w.ispdf and not w.reviewed)
def reg(key,name=''):
    for view in [winreg.KEY_WOW64_64KEY,winreg.KEY_WOW64_32KEY]:
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,key,0,winreg.KEY_READ|view) as k:
                return str(winreg.QueryValueEx(k,name)[0])
        except OSError:pass
    return ''
def program_info(clsid):
    import re,struct
    s=reg('CLSID\\'+clsid+'\\LocalServer32') if clsid else ''
    if not s:return ''
    m=re.search(r'(?i)([^"]+?\.exe)(?:\s|$|")',s)
    if not m:return s
    path=Path(os.path.expandvars(m[1].strip()))
    try:
        import win32api
        d=win32api.GetFileVersionInfo(str(path),'\\')
        v=d['FileVersionMS'];b=d['FileVersionLS']
        build=f'{v>>16}.{v&65535}.{b>>16}.{b&65535}'
        with path.open('rb') as f:
            f.seek(60);pos=struct.unpack('<I',f.read(4))[0];f.seek(pos+4)
            arch={0x8664:'64-bit',0x14c:'32-bit',0xaa64:'ARM64'}.get(struct.unpack('<H',f.read(2))[0],'')
        return path.name+' '+build+' '+arch
    except Exception:return s

def system_info():
    word=program_info(reg('Word.Application\\CLSID')) or reg('Word.Application\\CurVer') or reg('Word.Application\\CLSID')
    cls=reg('Equation.DSMT4\\CLSID')
    engine=program_info(cls)
    return word,engine or cls

class Worker(QThread):
    note=Signal(str)
    def __init__(self,job):
        super().__init__();self.job=job;self.result=None;self.error=None
    def run(self):
        pythoncom.CoInitialize()
        try:self.result=self.job(self.note.emit)
        except Exception as e:
            self.error=str(e) or type(e).__name__;logging.exception('Tác vụ')
        finally:pythoncom.CoUninitialize()

class CropLabel(QLabel):
    def __init__(self):
        super().__init__()
        self.setCursor(Qt.CrossCursor)
        self.band=QRubberBand(QRubberBand.Rectangle,self)
        self.origin=None
    def mousePressEvent(self,event):
        from PySide6.QtCore import QRect
        self.origin=event.position().toPoint()
        self.band.setGeometry(QRect(self.origin,QSize()))
        self.band.show()
    def mouseMoveEvent(self,event):
        from PySide6.QtCore import QRect
        if self.origin is not None:
            self.band.setGeometry(QRect(self.origin,event.position().toPoint()).normalized().intersected(self.rect()))
    def mouseReleaseEvent(self,event):
        self.origin=None
    def crop(self,data):
        import io
        from PIL import Image
        a=self.band.geometry()
        if self.band.isHidden() or min(a.width(),a.height())<5:raise ValueError('Kéo chuột khoanh vùng trên ảnh trang bên trái trước.')
        img=Image.open(io.BytesIO(data))
        sx=img.width/self.width();sy=img.height/self.height()
        return img.crop((a.left()*sx,a.top()*sy,(a.right()+1)*sx,(a.bottom()+1)*sy))

class PageDialog(QDialog):
    def __init__(self,w,parent):
        super().__init__(parent);self.w=w;self.setWindowTitle('Đối chiếu PDF • '+w.path.name)
        self.resize(1140,760);self.idx=-1;self.edits=[p[1] for p in w.pages];self.seen=set()
        l=box(self,margin=18)
        self.page=combo([f'Trang {n+1}   •   '+('Scan' if p[2] else 'Có chữ') for n,p in enumerate(w.pages)])
        self.page.currentIndexChanged.connect(self.change)
        self.next=button('Trang sau  →',lambda:self.page.setCurrentIndex(min(len(w.pages)-1,self.idx+1)))
        self.prev=button('←  Trước',lambda:self.page.setCurrentIndex(max(0,self.idx-1)))
        l.addLayout(row(label('Đối chiếu với bản gốc','big'),None,self.prev,self.page,self.next))
        l.addWidget(label('Kiểm tra số mũ, dấu âm, phân số, căn và tiếng Việt. Sửa chữ ở bên phải trước khi duyệt. Khoanh vùng hình vẽ muốn giữ, sau đó chọn Chèn hình vào đề.','note',True))
        self.scroll=QScrollArea();self.scroll.setAlignment(Qt.AlignHCenter);self.img=CropLabel();self.scroll.setWidget(self.img)
        self.editor=QPlainTextEdit();self.editor.setStyleSheet('font:16px "Times New Roman";padding:12px')
        self.zoom=combo(['Vừa chiều rộng','125%','175%']);self.zoom.currentIndexChanged.connect(self.paintpage)
        splitter=QSplitter();splitter.addWidget(self.scroll);splitter.addWidget(self.editor);splitter.setSizes([650,430]);l.addWidget(splitter,1)
        l.addLayout(row(label('Kéo khoanh vùng bên trái. Chọn chữ cần thay ở bên phải.','dim'),None,button('Đọc công thức',self.read_area),button('Chèn hình vào đề',self.insert_picture)))
        self.status=label('','dim')
        l.addLayout(row(self.zoom,self.status,None,button('Quay lại',self.reject),button('Duyệt văn bản',self.approve,'go')))
        self.change(0)
    def change(self,n):
        if self.idx>=0:self.edits[self.idx]=self.editor.toPlainText()
        self.idx=n;self.editor.setPlainText(self.edits[n]);self.seen.add(n)
        self.status.setText(f'Đã xem {len(self.seen)}/{len(self.edits)} trang')
        self.prev.setEnabled(n>0);self.next.setEnabled(n<len(self.edits)-1)
        QTimer.singleShot(30,self.paintpage)
    def paintpage(self):
        self.img.band.hide()
        width=int(max(420,self.scroll.viewport().width()-16)*[1,1.25,1.75][self.zoom.currentIndex()])
        show_image(self.img,self.w.pages[self.idx][0],width,5000,True);self.img.adjustSize()
        self.scroll.verticalScrollBar().setValue(0)
    def read_area(self):
        try:
            im=self.img.crop(self.w.pages[self.idx][0])
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:s=vision.formula(im)
            finally:QApplication.restoreOverrideCursor()
            s,accepted=QInputDialog.getText(self,'Công thức từ vùng chọn','So với ảnh gốc rồi sửa TeX nếu cần',text=s)
            if accepted and s.strip():
                self.editor.insertPlainText('$'+s.strip().strip('$')+'$')
        except Exception as e:warn(self,e)
    def insert_picture(self):
        import io
        from PIL import Image
        try:
            data=self.w.pages[self.idx][0]
            im=self.img.crop(data)
            buf=io.BytesIO();im.save(buf,'PNG')
            k='[[Hình '+str(len(self.w.figures)+1)+']]'
            self.w.figures[k]=(buf.getvalue(),im.width/Image.open(io.BytesIO(data)).width)
            self.editor.insertPlainText('\n'+k+'\n')
        except Exception as e:warn(self,e)
    def approve(self):
        self.edits[self.idx]=self.editor.toPlainText()
        for n,s in enumerate(self.edits):
            if n not in self.seen or not s.strip():
                self.page.setCurrentIndex(n);warn(self,'Hãy kiểm tra và nhập nội dung trang '+str(n+1));return
        changed=self.edits!=[p[1] for p in self.w.pages]
        if changed:
            if QMessageBox.question(self,'Phân tích lại','Sửa văn bản sẽ phân tích lại toàn bộ công thức của PDF này. Tiếp tục?')!=QMessageBox.Yes:return
            try:
                for p,t in zip(self.w.pages,self.edits):p[1]=t
                self.w.rebuild()
            except Exception as e:warn(self,e);return
        self.w.reviewed=True;self.accept()

class Main(QMainWindow):
    def __init__(self):
        super().__init__();self.setWindowTitle('Smart Math   •   Chuẩn hóa đề Toán')
        self.setWindowIcon(QIcon(str(ROOT/'smart.ico')))
        self.resize(1260,810);self.setMinimumSize(992,675);self.setAcceptDrops(True)
        self.jobs=[];self.current=None;self.selected=None;self.worker=None;self.last=None;self.visible_items=[]
        self.central=QWidget();self.setCentralWidget(self.central);outer=box(self.central,True,0,0)
        rail=panel('rail');rail.setFixedWidth(225);left=box(rail,margin=17,space=13);outer.addWidget(rail)
        mark=label('');mark.setPixmap(self.windowIcon().pixmap(34,34))
        left.addLayout(row(mark,label('Smart Math','brand'),None))
        left.addSpacing(8)
        left.addWidget(button('＋   Thêm đề thi',self.choose,'go'))
        left.addWidget(button('Thêm thư mục',self.folder,'side'))
        left.addSpacing(8);self.counter=label('DANH SÁCH TỆP','cap');left.addWidget(self.counter)
        self.files=QListWidget();self.files.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff);self.files.setTextElideMode(Qt.ElideMiddle);self.files.currentRowChanged.connect(self.select_file);left.addWidget(self.files,1)
        self.remove=button('Bỏ tệp đã chọn',self.forget,'side');left.addWidget(self.remove)
        left.addWidget(button('Hướng dẫn',lambda:os.startfile(str(APP/'Huong-dan.html')),'side'))
        left.addWidget(button('Kiểm tra hệ thống',self.diagnose,'side'))
        left.addWidget(label('BẢN THỬ   /   0.9    •    X64','cap'))
        content=QWidget();outer.addWidget(content,1);main=box(content,margin=21,space=14)
        self.title=label('Chuẩn hóa đề Toán','big');self.title.setMinimumWidth(120);self.title.setSizePolicy(QSizePolicy.Ignored,QSizePolicy.Preferred)
        self.pages=button('Đối chiếu PDF',self.pdf)
        main.addLayout(row((self.title,1),self.pages,label('●  Ngoại tuyến','mint')))
        self.stack=QStackedWidget();main.addWidget(self.stack,1)
        empty=panel();s=box(empty,margin=28,space=14);s.addStretch()
        logo=label('');logo.setPixmap(self.windowIcon().pixmap(74,74));s.addWidget(logo,0,Qt.AlignHCenter)
        s.addWidget(label('Kéo thả đề Word hoặc PDF vào đây','big'),0,Qt.AlignHCenter)
        s.addWidget(label('Chọn một hoặc nhiều tệp DOCX, DOC, PDF có chữ hoặc bản scan.','dim'),0,Qt.AlignHCenter)
        s.addSpacing(6)
        s.addLayout(row(None,button('Chọn tệp từ máy',self.choose,'go'),button('Thử đề mẫu',self.sample),None))
        s.addSpacing(22)
        expl=label('01   Nhận diện tại máy      →      02   Duyệt công thức      →      03   Xuất Word và PDF','dim')
        s.addWidget(expl,0,Qt.AlignHCenter);s.addStretch()
        s.addWidget(label('Có thể tạo tệp Word ngay. Để mở và sửa công thức, cần Word và MathType Desktop tương thích.','dim',True))
        self.stack.addWidget(empty)
        review=panel();r=box(review,margin=14,space=9)
        self.summary=label('','md');self.filter=combo(['Tất cả','Cần duyệt','Sẽ chuyển','Giữ nguyên'])
        self.filter.currentIndexChanged.connect(self.refresh)
        self.skip=button('Giữ mục chưa rõ',self.skip_pending)
        r.addLayout(row(self.summary,None,self.filter,self.skip))
        self.alert=label('','note',True);r.addWidget(self.alert)
        split=QSplitter();split.setHandleWidth(14);r.addWidget(split,1)
        self.table=QTableWidget(0,3)
        self.table.setHorizontalHeaderLabels(['Nội dung gốc','Nhóm','Xử lý'])
        self.table.verticalHeader().hide();self.table.setShowGrid(False);self.table.verticalHeader().setDefaultSectionSize(36)
        self.table.horizontalHeader().setDefaultAlignment(Qt.AlignLeft|Qt.AlignVCenter)
        self.table.horizontalHeader().setSectionResizeMode(0,QHeaderView.Stretch)
        self.table.setColumnWidth(1,104);self.table.setColumnWidth(2,104)
        self.table.setSelectionBehavior(QTableWidget.SelectRows);self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.currentCellChanged.connect(self.pick);split.addWidget(self.table)
        pane=QWidget();e=box(pane,space=8);self.pane=pane
        e.addWidget(label('Đối chiếu công thức','md'))
        self.context=label('','dim',True);self.context.setMaximumHeight(62);self.context.setTextInteractionFlags(Qt.TextSelectableByMouse)
        e.addWidget(self.context);self.orig=label('');self.orig.setAlignment(Qt.AlignCenter);e.addWidget(self.orig)
        self.reason=label('','note',True);e.addWidget(self.reason)
        self.tex=QLineEdit();self.tex.setPlaceholderText('Gõ công thức TeX…');self.tex.returnPressed.connect(lambda:self.decide(True))
        self.tex.setStyleSheet('font:15px Consolas');e.addLayout(row(label('Công thức TeX','dim'),None,button('Từ chữ gốc',self.fromraw)));e.addWidget(self.tex)
        self.timer=QTimer(self);self.timer.setSingleShot(True);self.timer.setInterval(220);self.timer.timeout.connect(self.render)
        self.tex.textChanged.connect(lambda:self.timer.start())
        self.pic=label('','dim',True);self.pic.setMinimumHeight(56);self.pic.setAlignment(Qt.AlignCenter)
        self.pic.setStyleSheet('background:#f3f7fa;border-radius:8px;padding:4px')
        e.addWidget(self.pic,1);e.addLayout(row(button('Giữ nguyên',lambda:self.decide(False)),(button('Áp dụng  ↵',lambda:self.decide(True),'go'),1)))
        sc=QScrollArea();sc.setWidgetResizable(True);sc.setWidget(pane);sc.setStyleSheet('QScrollArea,QWidget#editor {background:white;}');pane.setObjectName('editor')
        split.addWidget(sc);split.setSizes([570,360]);split.setChildrenCollapsible(False)
        self.stack.addWidget(review)
        output=panel();o=box(output,margin=14,space=9);main.addWidget(output)
        self.mode=combo(['Word + PDF','Chỉ Word','Chỉ PDF'])
        self.style=combo(['Giữ bố cục','Chuẩn hóa • A4'])
        self.size=QSpinBox();self.size.setRange(8,32);self.size.setValue(13);self.size.setSuffix(' pt')
        self.place=QLineEdit();self.place.setReadOnly(True);self.place.setPlaceholderText('Thư mục Kết quả bên cạnh tệp gốc')
        self.outpath=SETTINGS.value('folder','');self.place.setText(self.outpath)
        self.style.setCurrentIndex(int(SETTINGS.value('style','0')));self.size.setValue(int(SETTINGS.value('size','13')))
        self.mode.setCurrentIndex(int(SETTINGS.value('format','0')))
        self.templates=button('Mẫu',self.choose_template)
        self.save=button('Xuất tất cả',self.export,'go')
        self.one=button('Xuất tệp này',lambda:self.export(True))
        self.openfolder=button('Mở kết quả',self.open)
        o.addLayout(row(label('Đầu ra','md'),self.mode,self.style,self.size,self.templates,None,self.one,self.save))
        o.addLayout(row((self.place,1),button('Chọn nơi lưu',self.where),self.openfolder))
        self.progress=QProgressBar();self.progress.setRange(0,0);self.progress.hide();main.addWidget(self.progress)
        self.status=label('Tài liệu được xử lý ngay trên máy. Tệp gốc luôn được giữ riêng.','dim',True)
        main.addWidget(self.status)
        self.select_file(-1)
    def choose(self):
        paths,_=QFileDialog.getOpenFileNames(self,'Chọn đề thi','','Đề thi (*.docx *.doc *.pdf)')
        if paths:self.add(paths)
    def folder(self):
        f=QFileDialog.getExistingDirectory(self,'Chọn thư mục đề thi')
        if f:self.add(sorted(Path(f).iterdir()))
    def sample(self):
        path=APP/'Mau-kiem-thu/De-101.docx'
        if path.exists():self.add([path])
        else:warn(self,'Không tìm thấy thư mục Mau-kiem-thu cạnh ứng dụng.')
    def choose_template(self):
        presets=json.loads(SETTINGS.value('presets','{}'))
        dialog=QDialog(self);dialog.setWindowTitle('Mẫu định dạng');dialog.setMinimumWidth(440)
        layout=box(dialog,margin=20)
        layout.addWidget(label('Cấu hình đang chọn','md'))
        layout.addWidget(label(self.style.currentText()+'   •   '+self.size.text()+'   •   '+self.mode.currentText()))
        layout.addWidget(label('Chế độ chuẩn hóa sử dụng khổ A4 và Times New Roman. Giữ bố cục sẽ ưu tiên cỡ chữ đặt trực tiếp trong Word.','dim',True))
        field=QLineEdit();field.setPlaceholderText('Tên mẫu mới…')
        select=combo(list(presets))
        def save():
            name=field.text().strip()
            if not name:return
            if name in presets and QMessageBox.question(dialog,'Trùng tên','Thay thế cấu hình này?')!=QMessageBox.Yes:return
            presets[name]=[self.style.currentIndex(),self.size.value(),self.mode.currentIndex()]
            SETTINGS.setValue('presets',json.dumps(presets));dialog.accept()
        def apply():
            if select.currentText() in presets:
                a,b,c=presets[select.currentText()];self.style.setCurrentIndex(a);self.size.setValue(b);self.mode.setCurrentIndex(c);dialog.accept()
        layout.addLayout(row((field,1),button('Lưu mẫu',save,'go')))
        if presets:layout.addLayout(row((select,1),button('Dùng mẫu',apply)))
        dialog.exec()
    def where(self):
        p=QFileDialog.getExistingDirectory(self,'Chọn nơi lưu',self.outpath)
        if p:self.outpath=p;self.place.setText(p);SETTINGS.setValue('folder',p)
    def open(self):
        if self.last and self.last.is_dir():os.startfile(str(self.last))
    def dragEnterEvent(self,event):
        if not self.worker and event.mimeData().hasUrls():event.acceptProposedAction()
    def dropEvent(self,event):
        if not self.worker:self.add([u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()])
    def closeEvent(self,event):
        if self.worker:event.ignore();return
        for key,val in [('style',self.style.currentIndex()),('size',self.size.value()),('format',self.mode.currentIndex())]:SETTINGS.setValue(key,val)
        event.accept()
    def launch(self,job,cb):
        if self.worker:return
        self.progress.show();self.central.setEnabled(False);self.status.setText('Đang xử lý…')
        self.timer.stop()
        self.worker=Worker(job);self.worker.note.connect(self.status.setText)
        self.done_cb=cb;self.worker.finished.connect(self.done);self.worker.start()
    def done(self):
        w=self.worker;self.worker=None;self.central.setEnabled(True);self.progress.hide()
        if w.error:self.status.setText('Chưa hoàn thành.');warn(self,w.error)
        else:self.done_cb(w.result)
        w.deleteLater()
    def add(self,paths):
        accepted=[]
        for p in map(Path,paths):
            if p.is_file() and not p.name.startswith('~$') and p.suffix.lower() in ('.docx','.doc','.pdf') and p.resolve() not in [w.path for w in self.jobs] and p not in accepted:accepted.append(p)
        if not accepted:
            self.status.setText('Tệp đã được thêm hoặc không thuộc định dạng hỗ trợ.');return
        def load(note):
            ok=[];bad=[]
            for p in accepted:
                try:note('Đang đọc '+p.name);ok.append(Work(p).load(note))
                except Exception as ex:logging.exception('Đọc tệp');bad.append(p.name+' • '+str(ex))
            return ok,bad
        self.launch(load,self.loaded)
    def loaded(self,result):
        ok,bad=result;idx=len(self.jobs)
        for w in ok:
            self.jobs.append(w);it=QListWidgetItem(w.path.name);it.setToolTip(str(w.path));self.files.addItem(it)
        if ok:self.files.setCurrentRow(idx)
        if bad:warn(self,'\n'.join(bad))
    def forget(self):
        n=self.files.currentRow()
        if n>=0:
            self.files.blockSignals(True);self.files.takeItem(n);self.jobs.pop(n)
            self.files.setCurrentRow(min(n,len(self.jobs)-1));self.files.blockSignals(False);self.select_file(self.files.currentRow())
    def select_file(self,n):
        self.current=w=self.jobs[n] if 0<=n<len(self.jobs) else None
        self.counter.setText('TỆP ĐÃ THÊM   •   '+str(len(self.jobs)))
        self.pages.setVisible(bool(w and w.ispdf))
        self.stack.setCurrentIndex(1 if w else 0)
        self.title.setText(w.path.name if w else 'Chuẩn hóa đề Toán')
        self.remove.setVisible(bool(w));self.openfolder.setEnabled(bool(self.last))
        self.filter.blockSignals(True);self.filter.setCurrentIndex(0);self.filter.blockSignals(False)
        if w:self.status.setText('Chọn từng dòng để xem và sửa. Bấm Áp dụng để lưu thay đổi cho dòng đó.')
        self.refresh()
    def refresh(self,*args,idx=0):
        w=self.current
        self.save.setEnabled(bool(self.jobs) and not any(pending(a) for a in self.jobs))
        self.one.setEnabled(bool(w) and not pending(w))
        self.one.setVisible(len(self.jobs)>1)
        self.save.setText('Xuất tất cả' if len(self.jobs)>1 else 'Xuất tệp')
        for n,j in enumerate(self.jobs):
            self.files.item(n).setText(('•  ' if pending(j) else '✓  ')+j.path.name)
        if not w:return
        count=sum(not i.checked for i in w.items);total=sum(i.accept for i in w.items)
        self.summary.setText(f'{total} sẽ chuyển   ·   {count} cần duyệt')
        self.skip.setVisible(count>0)
        notices=list(w.warnings)
        if w.kept:notices.append(f'Giữ {w.kept} công thức MathType có sẵn.')
        if w.ispdf and not w.reviewed:notices.insert(0,'Bấm “Đối chiếu PDF” để duyệt nội dung từng trang.')
        self.alert.setText(' '.join(notices));self.alert.setVisible(bool(notices))
        self.table.blockSignals(True);self.table.clearContents();self.table.setRowCount(0)
        self.visible_items=[it for it in w.items if [True,not it.checked,it.accept,it.checked and not it.accept][self.filter.currentIndex()]]
        self.table.setRowCount(len(self.visible_items))
        for j,it in enumerate(self.visible_items):
            for k,txt in enumerate([it.raw,it.kind,'Cần duyệt' if not it.checked else ('Chuyển' if it.accept else 'Giữ gốc')]):
                cell=QTableWidgetItem(txt);cell.setToolTip(it.context or txt)
                if k==2:cell.setForeground(QColor('#9e5400' if not it.checked else '#067360' if it.accept else '#62798b'))
                self.table.setItem(j,k,cell)
        self.table.blockSignals(False);self.table.selectRow(min(idx,len(self.visible_items)-1))
        self.pick(self.table.currentRow())
    def pick(self,n,*args):
        self.selected=it=self.visible_items[n] if 0<=n<len(self.visible_items) else None
        self.pane.setEnabled(bool(it))
        self.tex.setText(it.tex if it else '')
        self.context.setText(((it.context or it.raw)[:220]) if it else 'Không có mục trong danh sách này.')
        self.orig.setVisible(bool(it and it.source))
        if it and it.source:show_image(self.orig,it.source,295,82)
        problem=it.error or it.reason if it else ''
        self.reason.setText(problem);self.reason.setVisible(bool(problem))
        self.pic.clear();self.timer.start()
    def render(self):
        text=self.tex.text().strip()
        if not text or self.worker:self.pic.clear();return
        try:
            mt.mtef(text)
            data,w,h,_=mt.preview(text)
            show_image(self.pic,data,min(self.pane.width()-16,int(w*2.2)+4),100)
        except Exception:self.pic.setText('Chưa đọc được. Kiểm tra cú pháp TeX hoặc giữ nguyên.')
    def decide(self,convert):
        it=self.selected
        if not it:return
        if convert:
            tex=self.tex.text().strip()
            try:mt.build(tex)
            except Exception as e:warn(self,'Không thể chuyển công thức này. '+str(e)[:180]);return
            it.tex=tex
        it.accept=convert;it.checked=True;it.error='';self.tex.setModified(False)
        index=self.table.currentRow()
        left=[j for j,t in enumerate(self.visible_items) if not t.checked]
        if self.filter.currentIndex()==0:index=next((j for j in left if j>index),left[0] if left else index+1)
        self.refresh(idx=index)
    def fromraw(self):
        if self.selected and not self.selected.source:self.tex.setText(normalize(self.selected.raw,self.selected.kind))
    def skip_pending(self):
        if QMessageBox.question(self,'Giữ nguyên','Giữ nguyên tất cả mục chưa duyệt của tệp này, kể cả ảnh?')!=QMessageBox.Yes:return
        for i in self.current.items:
            if not i.checked:i.checked=True;i.accept=False
        self.refresh()
    def pdf(self):
        if self.current and self.current.ispdf:
            PageDialog(self.current,self).exec();self.refresh()
    def export(self,one=False):
        jobs=[self.current] if one else list(self.jobs)
        mode=['both','word','pdf'][self.mode.currentIndex()]
        standard=bool(self.style.currentIndex());pt=self.size.value()
        out=self.outpath
        if self.selected and self.tex.isModified() and self.tex.text().strip()!=self.selected.tex:
            warn(self,'Bấm Áp dụng hoặc Giữ nguyên cho phần đang sửa trước khi xuất.');return
        def run(note):
            ok=[];bad=[]
            for w in jobs:
                try:
                    note('Đang xuất '+w.path.name)
                    paths=w.export(out or w.path.parent/'Kết quả',mode,standard,pt,note)
                    ok.append((w.path,paths))
                except Exception as ex:logging.exception('Xuất tệp');bad.append(w.path.name+' • '+str(ex))
            return ok,bad
        self.launch(run,self.exported)
    def exported(self,result):
        ok,bad=result
        if ok:
            self.last=ok[-1][1][0].parent;self.openfolder.setEnabled(True)
            self.status.setText(f'Đã xuất {len(ok)} đề  •  '+str(self.last))
            if '--word-result' in sys.argv and len(ok)==1:
                dest=Path(sys.argv[sys.argv.index('--word-result')+1])
                if dest.name=='reply.txt' and dest.parent==ok[0][0].parent and dest.parent.name.startswith('SmartMathWord-') and ok[0][1][0].suffix=='.docx':
                    dest.write_text(str(ok[0][1][0]),encoding='utf8')
        else:self.status.setText('Xuất tệp chưa thành công.')
        if bad:warn(self,'\n'.join(bad))
    def diagnose(self):
        word,engine=system_info()
        try:
            for t in ('25','x',r'\sqrt{x+1}',r'\frac{3}{5}'):
                mt.verify(mt.build(t)[0])
            status='Đã tạo và đọc lại 4 mẫu OLE'
        except Exception as e:status='Lỗi • '+str(e)
        parts=['Word Desktop     '+(word or 'Chưa tìm thấy đăng ký'),
               'MathType Desktop     '+(engine or 'Chưa tìm thấy đăng ký'),
               'Bộ xuất PDF     '+('Có sẵn' if OFFICE.exists() else 'Thiếu Writer'),
               'Nhận diện tại máy     '+('Có dữ liệu' if all((vision.OCR/s).exists() for s in ['vie.traineddata','decoder_model.onnx','encoder_model.onnx']) else 'Thiếu dữ liệu'),
               'Kiểm tra nội bộ     '+status,'',
               'Việc đọc lại cấu trúc không xác nhận khả năng sửa trong MathType.',
               'Trên máy có đủ phần mềm, hãy mở DOCX, nhấp đúp, sửa một công thức, lưu và mở lại.']
        QMessageBox.information(self,'Smart Math   /   Kiểm tra hệ thống','\n\n'.join(parts))

def main():
    cfg=Path(os.getenv('LOCALAPPDATA',APP))/'SmartMath';cfg.mkdir(exist_ok=True)
    logging.basicConfig(filename=str(cfg/'nhatky.log'),encoding='utf8',level=logging.WARNING)
    app=QApplication(sys.argv[:1]);app.setStyle('Fusion')
    app.setStyleSheet((ROOT/'style.qss').read_text(encoding='utf8'))
    win=Main()
    if '--kiem-tra' in sys.argv:
        win.setAttribute(Qt.WA_DontShowOnScreen);win.show();app.processEvents()
        (cfg/'tu-kiem-tra.txt').write_text('Smart Math 0.9 • Khởi động thành công. '+str(len(mt.verify(mt.build(r'\frac{1}{2}')[0])))+' byte MTEF.',encoding='utf-8-sig')
        return 0
    avail=app.primaryScreen().availableGeometry()
    win.resize(min(avail.width()-24,1260),min(avail.height()-55,820))
    win.show()
    args=[s for s in sys.argv[1:] if Path(s).suffix.lower() in ('.docx','.pdf','.doc')]
    if args:QTimer.singleShot(160,lambda:win.add(args))
    return app.exec()
if __name__=='__main__':
    try:sys.exit(main())
    except Exception as e:
        logging.exception('Khởi động')
        ctypes.windll.user32.MessageBoxW(0,str(e),'Smart Math',16)
        sys.exit(1)
