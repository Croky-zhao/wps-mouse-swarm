"""Read-only, dependency-free XLSX inventory and verification for local WPS jobs."""
import hashlib, math, posixpath, re, subprocess, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from runtime import check, ASSETS, RUNS, compile_layer

def active():
    from runtime import WINDOWS
    if WINDOWS:
        from win_wps import active_file
        return active_file()
    p=subprocess.run([str(compile_layer()),'--active'],capture_output=True,text=True,timeout=10)
    lines=p.stdout.splitlines()
    msg='无法唯一定位当前本地表格。请保存为本地 .xlsx 并提供文件或路径。'
    check(p.returncode==0 and len(lines)==2 and lines[0].isdecimal() and lines[1],msg)
    title=lines[1].strip()
    check(not title.startswith('*') and not title.endswith('*'),'当前表格似乎有未保存的更改，请先保存。')
    opened=subprocess.run(['/usr/sbin/lsof','-nP','-p',lines[0],'-Fn'],capture_output=True,timeout=10)
    files=set()
    for line in opened.stdout.decode('utf-8','replace').splitlines():
        if not line.startswith('n/'):continue
        f=Path(line[1:])
        if f.suffix.lower() not in ('.xlsx','.et','.xls') or f.name.startswith(('~','.')):continue
        if title not in (f.name, f.name+' - WPS Office', f.name+' - WPS 表格'):continue
        if f.is_file():files.add(f.resolve())
    check(len(files)==1,msg)
    return files.pop()

def resolve(name):
    f=active() if name=='@active' else ASSETS/'blank.xlsx' if name=='@new' else Path(name).expanduser().resolve()
    check(f.is_file(),'没有找到工作簿。'+str(f))
    check(f.suffix.lower() in ('.xlsx','.et','.xls'),'请提供本地 .xlsx 工作簿。宏文件、在线链接及加密文件不直接处理。')
    return f

def digest(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for block in iter(lambda:f.read(1024*1024),b''): h.update(block)
    return h.hexdigest()

def col(c):
    letters=''
    while c:
        c,q=divmod(c-1,26)
        letters=chr(q+65)+letters
    return letters

def coord(a):
    check(isinstance(a,str),'单元格地址应为 A1 格式。')
    m=re.fullmatch(r'([A-Z]{1,3})([1-9]\d{0,6})',a)
    check(m,'不能识别单元格 '+a[:50])
    c=0
    for x in m[1]:c=c*26+ord(x)-64
    r=int(m[2])
    check(c<=16384 and r<=1048576,'地址越界 '+a)
    return r,c

def area(a):
    check(isinstance(a,str),'缺少矩形范围。')
    x,sep,y=a.partition(':')
    r,c=coord(x); b,d=coord(y) if sep else (r,c)
    check(b>=r and d>=c,'范围应从左上角到右下角 '+a)
    return r,c,b,d

def inside(rect,r,c):
    return rect[0]<=r<=rect[2] and rect[1]<=c<=rect[3]

def sst(el):
    return ''.join(x.text or '' for x in el.findall('{*}t')+el.findall('{*}r/{*}t'))

def parse_cell(el,strings):
    t=el.get('t','n'); v=el.findtext('{*}v')
    if t=='inlineStr':v=sst(el.find('{*}is')) if el.find('{*}is') is not None else ''
    elif t=='s' and v is not None:v=strings[int(v)]
    elif t=='b':v=v in ('1','true')
    elif t=='n' and v not in (None,''):v=float(v)
    f=el.find('{*}f')
    return v,None if f is None else (f.text or ''), t=='e'

def sheet_info():
    return dict(cells={},styles={},merges=[],hidden=False,protected=False,hiddenRows=set(),hiddenCols=[],heights={},widths=[],bounds=None,arrays=[])

def normal_formula(s):
    # WPS removes redundant quotes around worksheet names. Keep text constants verbatim.
    return ''.join(token if i%2 else re.sub(r"'((?:[^']|'')+)'!",lambda m:m[1].replace("''","'")+'!',token).upper().replace(' ','')
            for i,token in enumerate(re.split(r'("(?:[^"]|"")*")',s)))

class Book:
    def __init__(self,path):
        self.path=path
        check(zipfile.is_zipfile(path),'该文件是二进制旧格式或加密文件。可信的普通 .xls 和 .et 可先用 convert 生成工作副本。')
        self.sha=digest(path);self.sheets={};self.charts=[]
        with zipfile.ZipFile(path) as z:
            names=z.namelist()
            check(len(names)==len(set(names)) and sum(x.file_size for x in z.infolist())<384*1024**2,'工作簿过大或压缩包异常，请拆分。')
            check('xl/workbook.xml' in names and not any(re.search(r'vbaproject|macrosheets/|activex/|/externallinks/|/connections\.xml|/querytables/|/embeddings/',n,re.I) for n in names),'只支持普通工作簿，请先另存为不含宏、外部数据连接或嵌入对象的 .xlsx。')
            def xml(n):
                b=z.read(n)
                check(b'<!DOCTYPE' not in b and b'<!ENTITY' not in b,'不支持此 XML 内容。')
                return ET.fromstring(b)
            wb=xml('xl/workbook.xml')
            self.style_xml=xml('xl/styles.xml') if 'xl/styles.xml' in names else None
            self.protected=wb.find('{*}workbookProtection') is not None
            rels={o.get('Id'):posixpath.normpath(posixpath.join('xl',o.get('Target'))).lstrip('/') for o in xml('xl/_rels/workbook.xml.rels')}
            strings=[sst(e) for e in xml('xl/sharedStrings.xml').findall('{*}si')] if 'xl/sharedStrings.xml' in names else []
            for n in names:
                if re.search(r'/charts/chart\d+\.xml$',n):
                    chart=xml(n)
                    self.charts.append([f.text or '' for f in chart.findall('.//{*}ser//{*}f')])
            for sh in wb.findall('{*}sheets/{*}sheet'):
                name=sh.get('name')
                target=rels[next(v for a,v in sh.attrib.items() if a.endswith("}id"))]
                check(target.startswith('xl/worksheets/'),'工作簿含非普通工作表，请单独另存所需的表格。')
                doc=xml(target);info=sheet_info();self.sheets[name]=info
                info['hidden']=sh.get('state','visible')!='visible'
                info['protected']=doc.find('{*}sheetProtection') is not None
                info['merges']=[area(e.get('ref')) for e in doc.findall('{*}mergeCells/{*}mergeCell')]
                info['hiddenRows']={int(e.get('r')) for e in doc.findall('{*}sheetData/{*}row') if e.get('hidden') in ('1','true')}
                info['hiddenCols']=[(int(e.get('min')),int(e.get('max'))) for e in doc.findall('{*}cols/{*}col') if e.get('hidden') in ('1','true')]
                info['heights']={int(e.get('r')):float(e.get('ht')) for e in doc.findall('{*}sheetData/{*}row') if e.get('ht')}
                info['widths']=[(int(e.get('min')),int(e.get('max')),float(e.get('width'))) for e in doc.findall('{*}cols/{*}col') if e.get('width')]
                lo=1048577;lc=16385;hi=hc=0
                for e in doc.iterfind('{*}sheetData/{*}row/{*}c'):
                    a=e.get('r')
                    if e.get('s'):info['styles'][a]=int(e.get('s'))
                    v,f,err=parse_cell(e,strings)
                    if v is None and f is None:continue
                    if f:
                        check(not re.search(r'\b(DDE|CALL|REGISTER|EXEC|WEBSERVICE|RTD)\s*\(|\|[^!]*!',f,re.I),'工作簿包含外部调用公式，已停止。')
                        fe=e.find('{*}f')
                        if fe.get('t')=='array' and fe.get('ref'):info['arrays'].append(area(fe.get('ref')))
                    info['cells'][a]=(v,f,err)
                    r,c=coord(a);lo=min(lo,r);lc=min(lc,c);hi=max(hi,r);hc=max(hc,c)
                if hi:info['bounds']=col(lc)+str(lo)+':'+col(hc)+str(hi)
                del doc
            check(bool(self.sheets),'没有可读工作表。')
            check(digest(path)==self.sha,'读表期间文件有变化，请重新检查。')

    def summary(self,select=None,region=None):
        check(not select or select in self.sheets,'未找到目标工作表。')
        check(not region or select,'读取范围时应指定工作表。')
        rect=area(region) if region else None
        if rect:check((rect[2]-rect[0]+1)*(rect[3]-rect[1]+1)<=10000,'请分段读取，每段不超过 10000 格。')
        data=dict(file=str(self.path),source_sha256=self.sha,charts=len(self.charts),structure_locked=self.protected,sheets=[])
        for name,s in self.sheets.items():
            if select and name!=select:continue
            sample={}; rownums=set();cells=s['cells']
            if not s['hidden']:
                for a,(v,f,err) in cells.items():
                    r,c=coord(a)
                    if rect and not inside(rect,r,c): continue
                    if not rect and (r in s['hiddenRows'] or any(l<=c<=h for l,h in s['hiddenCols'])):continue
                    if not rect:
                        if len(rownums)>=7 and r not in rownums:break
                        if len(sample)>=110:break
                        rownums.add(r)
                        if isinstance(v,str) and len(v)>100:v=v[:100]+'…'
                        if f and len(f)>150:f=f[:150]+'…'
                    sample[a]={'formula':'='+f,'value':v} if f is not None else v
            data['sheets'].append(dict(name=name,used=s['bounds'],nonempty=len(cells),protected=s['protected'],hidden=s['hidden'],
                merged=[col(b)+str(a)+':'+col(d)+str(c) for a,b,c,d in s['merges'][:40]],
                hidden_row_count=len(s['hiddenRows']),hidden_column_ranges=s['hiddenCols'][:20],sample=sample))
        return data

def same(a,b):
    if type(a) in (float,int) and type(b) in (float,int):
        return math.isclose(a,b,rel_tol=1e-12,abs_tol=1e-12)
    return a==b and type(a)==type(b)

def verify_styles(after,plan):
    # Check final styles only. Later formatting operations can intentionally
    # restyle a cell, an entire column, or an entire row.
    styles={}; widths={}; heights={}
    for name,_,lanes in plan.steps:
        for _,ops in lanes:
            for op in ops:
                if not op.get('style'):continue
                spec=dict(op['style']);a=op['a'];r,c=coord(a)
                if 'width' in spec:widths[name,c]=spec.pop('width')
                if 'height' in spec:heights[name,r]=spec.pop('height')
                if spec:styles.setdefault((name,a),{}).update(spec)
    for (name,c),value in widths.items():
        check(any(x<=c<=y and abs(value-w)<=1.25 for x,y,w in after.sheets[name]['widths']),'列宽未能确认 '+name+'!'+col(c))
    for (name,r),value in heights.items():
        check(abs(after.sheets[name]['heights'].get(r,-5)-value)<1.1,'行高未能确认 '+name+'!'+str(r))
    if not styles:return
    root=after.style_xml
    check(root is not None,'未找到工作簿格式。')
    formats={0:'General',1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',49:'@'}
    formats.update({int(e.get('numFmtId')):e.get('formatCode') for e in root.findall('{*}numFmts/{*}numFmt')})
    def flag(node):
        return node is not None and node.get('val','1') not in ('false','0')
    def rgb(el):
        return ('#'+el.get('rgb','')[-6:]).upper() if el is not None else None
    for (name,a),spec in styles.items():
        xf=root.find('{*}cellXfs')[after.sheets[name]['styles'].get(a,0)]
        font=root.find('{*}fonts')[int(xf.get('fontId','0'))]
        fill=root.find('{*}fills')[int(xf.get('fillId','0'))]
        align=xf.find('{*}alignment')
        fmt=int(xf.get('numFmtId','0'))
        for k,v in spec.items():
            if k=='bold':ok=flag(font.find('{*}b'))==v
            elif k=='color':ok=rgb(font.find('{*}color'))==v.upper()
            elif k=='fill':ok=rgb(fill.find('{*}patternFill/{*}fgColor'))==v.upper()
            elif k=='size':ok=font.find('{*}sz') is not None and abs(float(font.find('{*}sz').get('val'))-v)<.51
            elif k=='align':ok=align is not None and align.get('horizontal')==v
            elif k=='wrap':ok=(align is not None and align.get('wrapText') in ('true','1'))==v
            elif k=='format':ok=(formats.get(fmt)==v if v in ('0','0.00','#,##0','#,##0.00','0%','0.00%','@') else (fmt!=0 or v.lower()=='general'))
            else:ok=False
            check(ok,'未能确认格式 '+name+'!'+a+' '+k)

def verify(before,path,plan):
    after=Book(path)
    check(set(after.sheets)==plan.names,'工作表数量或名称不一致。')
    for name,s in before.sheets.items():
        dest=after.sheets[name]
        check(set(s['merges'])==set(dest['merges']),'合并区域变化 '+name)
        for a,(v,f,err) in s['cells'].items():
            if (name,a) in plan.writes:continue
            val,formula,error=dest['cells'].get(a,(None,None,False))
            ok=(formula is None and same(val,v)) if f is None else (formula is not None and (not f or not formula or normal_formula(f)==normal_formula(formula)) and (err or not error))
            check(ok,'非目标内容发生变化或出现错误 '+name+'!'+a)
    for (name,a),op in plan.writes.items():
        v,f,error=after.sheets[name]['cells'].get(a,(None,None,False))
        if 'f' in op:
            ok=not error and f is not None and normal_formula(f)==normal_formula(op['f'][1:]) and v is not None
        elif op.get('clear'):ok=f is None and v in ('',None)
        else:ok=f is None and not error and same(v,op['v'])
        check(ok,'结果或计算校验未通过 '+name+'!'+a)
    check(len(after.charts)==len(before.charts)+len(plan.charts),'图表数量校验失败。')
    for name,chart in plan.charts:
        start,end=chart['source'].split(':')
        r,c,b,d=area(chart['source'])
        def attached(f):
            f=f.replace('$','').replace("'","")
            if not f.startswith(name.replace("'","")+'!'):return False
            cells=re.findall(r'[A-Z]{1,3}[1-9]\d*',f.split('!')[-1])
            return cells and all(inside((r,c,b,d),*coord(a)) for a in cells)
        check(any(any(attached(f) for f in refs) for refs in after.charts),'图表没有关联目标区域 '+name+'!'+start+':'+end)
    verify_styles(after,plan)
    check(digest(before.path)==before.sha,'任务执行期间源文件发生变化，未发布结果。')
    return after
