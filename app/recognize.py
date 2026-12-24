"""Conservative recognition and TeX normalisation for Vietnamese school maths."""
import re,unicodedata
from lxml import etree as ET
META=re.compile(r'(?i)\b(?:mã\s*đề(?:\s*thi)?\s*[:\-]?\s*\w+|năm\s*học\s*:? *\d{4}\s*[–—\-\/]\s*\d{4}|(?:thời\s*gian(?:\s*làm\s*bài)?|làm\s*bài)\s*:?\s*\d+\s*(?:phút|giờ)(?:\s*\d+\s*phút)?|\d+(?:[.,]\d+)?\s*(?:điểm|đ\b)|trang\s*\d+(?:\s*(?:/|trên)\s*\d+)?)\b')
UNITS='km/h|m/s|mm|cm|dm|km|mg|kg|ml|mL|ha|m|g|l|L'
FUNC='sqrt|cbrt|log|ln|sin|cos|tan|cot|lim|pi|alpha|beta|gamma|delta|theta|infty'
SUP='⁰¹²³⁴⁵⁶⁷⁸⁹⁻'
SUB='₀₁₂₃₄₅₆₇₈₉'
TRAN=str.maketrans(SUP+SUB,'0123456789-0123456789')
TEX=r'(?:\\[a-zA-Z]+(?:\s*\{(?:[^{}]|\{(?:[^{}]|\{[^{}]*\})*\})*\})*|\\[,;!%])'
TOKEN=re.compile(rf'(?P<whole>\\begin\{{(?:cases|[pbv]?matrix)\}}.*?\\end\{{(?:cases|[pbv]?matrix)\}}|\$\$[^$]+\$\$|\$[^$]+\$|\\\(.*?\\\)|\\\[.*?\\\])|(?P<cmd>{TEX})|(?P<number>\d+(?:[,.]\d+)?)|(?P<unit>(?:{UNITS})(?![a-zA-ZÀ-ɏẠ-ỹ]))|(?P<func>(?:{FUNC})(?![^\W\d_]))|(?P<letter>[a-zA-ZÀ-ÖØ-öø-ɏẠ-ỹα-ωΑ-Ωℝℤℕℚℂ]+)|(?P<power>[{SUP}{SUB}]+)|(?P<open>[\(\[\{{])|(?P<close>[\)\]\}}])|(?P<post>[%°!′])|(?P<op><=|>=|!=|->|[≠≤≥±×·÷*/^_+=−\-<>∈∉∩∪∥⊥→⇒⇔≈∼∝∑∫√∞∠∆△∂])|(?P<other>\S)')
OPS={'≤':r'\leq ','≥':r'\geq ','≠':r'\neq ','×':r'\times ','÷':r'\div ','·':r'\cdot ','±':r'\pm ','∈':r'\in ','∉':r'\notin ','∩':r'\cap ','∪':r'\cup ','∥':r'\parallel ','⊥':r'\perp ','→':r'\to ','⇒':r'\Rightarrow ','⇔':r'\Leftrightarrow ','≈':r'\approx ','∑':r'\sum ','∫':r'\int ','∞':r'\infty ','∠':r'\angle ','△':r'\triangle ','∆':r'\Delta ','−':'-','*':r'\cdot ','°':r'^{\circ}','%':r'\%'}
MATHLET=r'(?:[a-zA-Z]|[A-Z]{2,5}|ab|ac|bc|xy|yz|xz|mn|pq|uv|xyz|abc|[α-ωΑ-Ωℝℤℕℚℂ])'
def slash(s):
    # Convert a standalone slash, respecting surrounding groups. Leave complex cases for review.
    atom=r'(?:\([^()]+\)|[0-9]+(?:[,.][0-9]+)?|[a-zA-Z])(?:\^\{[^{}]+\})?'
    def repl(m):
        def inside(t):
            return t[1:-1] if t.startswith('(') and t.endswith(')') else t
        return r'\frac{'+inside(m[1])+'}{'+inside(m[2])+'}'
    return re.sub('('+atom+r')\s*/\s*('+atom+')',repl,s)
def normalize(raw,kind=''):
    x=raw.strip().strip('$')
    if (x.startswith('\\(') and x.endswith('\\)')) or (x.startswith('\\[') and x.endswith('\\]')):x=x[2:-2]
    x=x.replace(r'\dfrac',r'\frac').replace(r'\tfrac',r'\frac')
    x=re.sub(r'\\(sqrt|frac|mathrm|vec|widehat)\s+\{',r'\\\1{',x)
    if x.startswith(r'\begin{'):return x
    if kind=='Nhãn':return r'\mathrm{'+x+'}'
    x=re.sub(r'(['+SUP+']+)',lambda m:'^{'+m[1].translate(TRAN)+'}',x)
    x=re.sub(r'(['+SUB+']+)',lambda m:'_{'+m[1].translate(TRAN)+'}',x)
    x=re.sub(r'(?<![\\a-zA-Z])(sqrt|√|cbrt)\s*\(([^()]*)\)',lambda m:('\\sqrt[3]' if m[1]=='cbrt' else '\\sqrt')+'{'+m[2]+'}',x)
    x=re.sub(r'√\s*(\d+|[a-zA-Z])',r'\\sqrt{\1}',x)
    x=re.sub(r'(?<![a-zA-Z\\])('+FUNC+r')(?![a-zA-Z])',r'\\\1 ',x)
    x=re.sub(r'(?<=\d)\s*('+UNITS+r')(?![^\W\d_])',lambda m:r'\,\mathrm{'+m[1]+'}',x)
    for old,new in [('<=','≤'),('>=','≥'),('!=','≠'),('->','→')]:x=x.replace(old,new)
    x=re.sub(r'(?<!\\)['+re.escape(''.join(OPS))+r']',lambda m:OPS[m[0]],x)
    x=re.sub(r'([\^_])\s*(-?\d+|[A-Za-z])',r'\1{\2}',x)
    x=re.sub(r'(?<=\d),(?=\d)',r'{,}',x)
    if r'\mathrm{' not in x: x=slash(x)
    return x.strip()
def detect(s):
    masked=META.sub(lambda m:'|'*len(m[0]),s)
    ts=list(TOKEN.finditer(masked))
    groups=[];group=[];depth=0
    for t in ts:
        k=t.lastgroup;v=t[0]
        if k=='letter' and not re.fullmatch(MATHLET,v):k='other'
        if k=='unit' and not (group and group[-1][1]=='number'):
            k='letter' if len(v)==1 else 'other'
        if k=='open' and v=='(' and group and group[-1][1] in ('number','post') and t.start()!=group[-1][0].end(): k='other'
        if k=='close' and depth==0:k='other'
        if k=='post' and not group:k='other'
        if group and (k in ('whole','other') or group[-1][1]=='whole' or (
             t.start()>group[-1][0].end() and k in ('number','letter','func','cmd') and
             group[-1][1] in ('number','letter','post','power','unit','close') and
             not (group[-1][1]=='number' and k=='letter' and len(v)==1 and v.islower())
             and not (k=='cmd' and re.match(r'\\(?:le|ge|ne|times|div|in|to|perp|parallel|cdot|pm|approx)',v)))):
            groups.append(group);group=[];depth=0
        if k=='other': continue
        if k=='open':depth+=1
        if k=='close':depth-=1
        group.append((t,k))
    if group:groups.append(group)
    for g in groups:
        while g and g[-1][1] in ('op','open') and g[-1][0][0]!='∞':g.pop()
        while g and g[0][1]=='op' and g[0][0][0] not in '-−±∑∫√∞∠∆△':
            g.pop(0)
        if not g:continue
        a,b=g[0][0].start(),g[-1][0].end()
        raw=s[a:b]
        if not any(k in ('number','letter','cmd','whole','func') or t[0]=='∞' for t,k in g):continue
        if raw in ('giờ','phút','giây'):continue
        if len(g)==1 and raw in ('I','V','X') and re.search(r'(?i)(phần|chương)\s*$',s[:a]):continue
        if raw.startswith('(') and raw.endswith(')') and raw[1:-1].isdigit(): a+=1;b-=1;raw=s[a:b]
        kind='Biểu thức';reason=''
        if re.fullmatch('[A-D]',raw) and re.match(r'\s*[.)]',s[b:]) and (not s[:a].strip() or re.search(r'\s$',s[:a])):kind='Nhãn'
        elif re.fullmatch(r'\d+',raw) and re.search(r'(?i)(?:câu|bài)\s*$',s[:a]):kind='Số câu'
        elif re.fullmatch(r'[−-]?\d+([,.]\d+)?',raw):kind='Số'
        elif re.fullmatch(MATHLET,raw):kind='Ký hiệu'
        if re.search(r'[a-zA-Z]\d|/\s*\d+\s*[a-zA-Z]|[a-zA-Z]{2,}/|/\w{2,}[a-zA-Z]|[0-9][a-zA-Z]/',raw) and not re.match(r'^\d+ *(?:'+UNITS+r')',raw):
            reason='Kiểm tra số mũ, chỉ số hoặc phạm vi phân số'
        if re.search(r'(?i)\d\s*(?:cm|mm|dm|m|km)[23]\b',raw):reason='Đơn vị có thể thiếu số mũ'
        if raw.count('/')>1 or re.search(r'√\s*[^(\s].*[+\-]',raw):reason='Cần xác định phạm vi biểu thức'
        if len(raw)>=2 and raw.isupper() and s.isupper():reason='Có thể là chữ viết hoa trong tiêu đề'
        if re.search(r'\b\d+[a-z]/\d+|\d+/\d+[A-Za-z]',raw):reason='Kiểm tra phạm vi phân số'
        if any(raw.count(i)!=raw.count(j) for i,j in ['()','[]','{}']):reason='Kiểm tra dấu ngoặc'
        yield a,b,normalize(raw,kind),kind,reason

def omml(e):
    def get(n):return next((omml(x) for x in e if ET.QName(x).localname==n),'')
    t=ET.QName(e).localname
    if t=='t':return e.text or ''
    if t.endswith('Pr') or t in ('ctrlPr','argPr'):return ''
    if t=='f':return r'\frac{'+get('num')+'}{'+get('den')+'}'
    if t=='rad':return r'\sqrt'+('['+get('deg')+']' if get('deg') else '')+'{'+get('e')+'}'
    if t in ('sSup','sSub','sSubSup'):
        return '{'+get('e')+'}'+('_{'+get('sub')+'}' if get('sub') else '')+('^{'+get('sup')+'}' if get('sup') else '')
    if t=='d':
        def delim(name,default):
            values=e.xpath('./*[local-name()="dPr"]/*[local-name()="'+name+'"]/@*[local-name()="val"]')
            return values[0] if values else default
        return delim('begChr','(')+get('e')+delim('endChr',')')
    if t not in ('oMath','r','num','den','e','sup','sub','deg','func','fName'):
        raise ValueError('Cấu trúc Equation phức tạp')
    return ''.join(omml(x) for x in e)
