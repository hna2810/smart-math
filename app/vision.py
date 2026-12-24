"""Offline text and formula recognition. No network calls or dynamic models."""
import os, io, re, ctypes as C
from pathlib import Path
from functools import lru_cache
from PIL import Image,ImageOps
ROOT=Path(__file__).resolve().parent
OCR=ROOT/'ocr'
@lru_cache(1)
def get_mfr():
    import onnxruntime as ort
    import json
    cfg=ort.SessionOptions()
    cfg.intra_op_num_threads=min(4,os.cpu_count() or 2)
    cfg.inter_op_num_threads=1
    cfg.add_session_config_entry("session.intra_op.allow_spinning","0")
    enc,dec=[ort.InferenceSession(str(OCR/(m+'_model.onnx')),sess_options=cfg,providers=['CPUExecutionProvider']) for m in ('encoder','decoder')]
    vocab=json.loads((OCR/'tokenizer.json').read_text(encoding='utf8'))['model']['vocab']
    direct=list(range(33,127))+list(range(161,173))+list(range(174,256))
    chars={chr(i):i for i in direct}
    chars.update({chr(256+i):b for i,b in enumerate(x for x in range(256) if x not in direct)})
    return enc,dec,{idx:bytes(chars[c] for c in word) for word,idx in vocab.items()}

def formula(image):
    import numpy as np
    enc,dec,token=get_mfr()
    img=image.convert('RGBA')
    bg=Image.new('RGB',img.size,'white')
    bg.paste(img,mask=img.getchannel(3))
    im=ImageOps.expand(bg, max(3,min(bg.size)//12),'white').resize((384,384),Image.Resampling.BICUBIC)
    inp=(np.asarray(im,dtype='float32')/127.5-1).transpose(2,0,1)[None]
    out=enc.run(None,{'pixel_values':inp})[0]
    ids=[1]
    for i in range(140):
        logits=dec.run(None,{'input_ids':np.array([ids],dtype=np.int64),'encoder_hidden_states':out})[0]
        n=int(logits[0,-1].argmax())
        if n==2: break
        ids.append(n)
    else: return ''
    s=b''.join(token[i] for i in ids[1:]).decode('utf8').strip()
    return re.sub(r'(?<=[\d{}]) +(?=[\d{}])','',s).replace(r'\left','').replace(r'\right','').strip()

@lru_cache(1)
def tess():
    path=OCR/'x64'
    directory=os.add_dll_directory(str(path))
    lib=C.CDLL(str(path/'tesseract50.dll'))
    ptr,integer,chars=C.c_void_p,C.c_int,C.c_char_p
    def fn(name,res,*args):
        f=getattr(lib,'Tess'+name); f.restype=res; f.argtypes=args
        return f
    api=fn('BaseAPICreate',ptr)()
    if fn('BaseAPIInit3',integer,ptr,chars,chars)(api,str(OCR).encode(),b'vie+eng')!=0:
        raise RuntimeError('Không nạp được OCR tiếng Việt')
    import atexit
    atexit.register(fn('BaseAPIDelete',None,ptr),api)
    fn('BaseAPISetPageSegMode',None,ptr,integer)(api,6)
    return api,fn('BaseAPISetImage',None,ptr,chars,integer,integer,integer,integer),fn('BaseAPIGetUTF8Text',ptr,ptr),fn('DeleteText',None,ptr),fn('BaseAPIClear',None,ptr),directory

def read_page(image):
    api,setimg,get,free,clear,_=tess()
    im=image.convert('L')
    raw=im.tobytes()
    setimg(api,raw,im.width,im.height,1,im.width)
    p=get(api)
    if not p: raise ValueError('OCR không đọc được trang')
    try: return C.string_at(p).decode('utf-8').strip()
    finally: free(p); clear(api)

def pages(path):
    import pypdfium2 as pdf
    doc=pdf.PdfDocument(path)
    try:
        for i in range(len(doc)):
            page=doc[i]
            text=page.get_textpage().get_text_bounded().replace('\r','').strip()
            scan=len(re.findall(r'\w',text))<15
            im=page.render(scale=min(3.3,3300/max(page.get_size()))).to_pil().copy()
            if scan: text=read_page(im)
            if not text: text=''
            yield im,text,scan
            page.close()
    finally: doc.close()
