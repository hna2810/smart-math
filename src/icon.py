from PySide6.QtSvg import QSvgRenderer
from PySide6.QtGui import QImage,QPainter
from PIL import Image
from io import BytesIO
from PySide6.QtCore import QBuffer,QIODevice
svg=b'''<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="0 0 256 256"><rect x="2" y="2" width="252" height="252" rx="61" fill="#008672"/><path fill="#13a48a" d="M2 61 Q2 2 61 2 H195 Q254 2 254 61 V94 L2 190 Z"/><path d="M38 135 L67 135 L96 197 L139 58 L215 58" fill="none" stroke="white" stroke-width="17" stroke-linecap="round" stroke-linejoin="round"/><path d="M147 154 H212 M179 122 V186" stroke="#cbfff2" stroke-width="16" stroke-linecap="round"/></svg>'''
im=QImage(256,256,QImage.Format_ARGB32);im.fill(0)
p=QPainter(im);QSvgRenderer(svg).render(p);p.end()
b=QBuffer();b.open(QIODevice.WriteOnly);im.save(b,'PNG')
Image.open(BytesIO(bytes(b.data()))).save('app/smart.ico',sizes=[(n,n) for n in (16,24,32,48,64,128,256)])
