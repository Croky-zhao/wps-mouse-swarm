"""Validate literal data, cell formulas, styling and chart plans before opening WPS."""
import json, math, re
from runtime import check
from workbook import area, col, coord, inside, sheet_info

FUNCTIONS=set("""IF IFERROR IFNA IFS AND OR NOT TRUE FALSE ISBLANK ISERROR ISNA ISNUMBER ISTEXT
SUM SUMIF SUMIFS SUMPRODUCT SUMSQ ROUND ROUNDUP ROUNDDOWN ABS MOD QUOTIENT POWER SQRT INT TRUNC CEILING FLOOR SIGN
MIN MAX LARGE SMALL AVERAGE AVERAGEIF AVERAGEIFS MEDIAN COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS SUBTOTAL
RANK STDEV STDEVP VAR VARP INDEX MATCH VLOOKUP HLOOKUP LOOKUP CHOOSE ROW ROWS COLUMN COLUMNS
DATE YEAR MONTH DAY TIME HOUR MINUTE SECOND TODAY NOW WEEKDAY WEEKNUM EDATE EOMONTH NETWORKDAYS DAYS
TEXT VALUE LEN TRIM CLEAN LEFT RIGHT MID FIND SEARCH SUBSTITUTE REPLACE CONCATENATE EXACT UPPER LOWER PROPER REPT
PMT NPV IRR EXP LN LOG LOG10 PI SIN COS TAN""".split())
TOKEN=re.compile(r"""(?:"(?:[^"]|"")*"|'(?:[^']|'')+'!|[\w\u0080-\uffff.]+!|[a-zA-Z_][a-zA-Z_0-9.]*\s*(?=\()|\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}|\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?|TRUE|FALSE|[()+*/^%&,:<> =-])""",re.I)
def formula(f,names):
    check(isinstance(f,str) and f.startswith('=') and 1<len(f)<=4096 and not re.search(r'[\x00-\x1f|\\\[\]{}]',f),'公式格式或引用不受支持。')
    p=1;depth=0
    while p<len(f):
        m=TOKEN.match(f,p)
        check(m,'只允许本工作簿中的普通单元格、常用函数和常量。')
        t=m[0];p=m.end()
        if t.startswith('"'):continue
        if t=='(':depth+=1
        elif t==')':depth-=1
        check(depth>=0,'公式括号不匹配。')
        if t.endswith('!'):
            name=t[1:-2].replace("''","'") if t.startswith("'") else t[:-1]
            check(name in names,'找不到被引用的工作表 '+name)
        elif t[0].isalpha() and f[p:p+1]=='(':
            check(t.strip().upper() in FUNCTIONS,'未支持此函数 '+t[:30])
    check(depth==0 and f.rstrip()[-1] not in "+-*/^&,:<>=!",'公式括号不匹配或缺少操作数。')
    return f

def fields(d,keys):
    check(isinstance(d,dict) and set(d)<=set(keys.split()),'任务字段不受支持。允许 '+keys)

def style(s):
    fields(s,'color fill size bold format align width height wrap')
    for k,v in s.items():
        if k in ('fill','color'):ok=isinstance(v,str) and re.fullmatch(r'#[a-fA-F0-9]{6}',v)
        elif k in ('bold','wrap'):ok=type(v)==bool
        elif k=='align':ok=v in ('left','center','right')
        elif k=='format':ok=isinstance(v,str) and 0<len(v)<=180 and v.isprintable()
        else:ok=type(v) in (int,float) and 1<=v<=({'size':72,'width':120,'height':300})[k]
        check(ok,'格式设置有误 '+k)
    return s

def check_value(v):
    if type(v) in (int,float):check(math.isfinite(v) and abs(v)<1e15,'数字过长，请改用文本以免丢失精度。')
    elif type(v)==str:check(0<len(v)<=32767 and not re.search(r'[\x00-\x08\x0b-\x1f]',v),'空值用 null 跳过，清除用 clear。')
    else: check(type(v)==bool,'仅可写入数字、文字和布尔值。')

def batches(lanes):
    # Group nearby independent writes. For a single range, fan out over adjacent
    # blocks so one request can visibly work in several places within a viewport.
    if len(lanes)==1 and len(lanes[0][1])>=2:
        label,ops=lanes[0]
        for start in range(0,len(ops),16):
            block=ops[start:start+16]
            n=min(4,max(2,math.ceil(len(block)/4)))
            width=math.ceil(len(block)/n)
            for i in range(width):
                yield [(label+str(j+1),block[q]) for j,q in enumerate(range(i,len(block),width))]
    else:
        for i in range(max(len(ops) for _,ops in lanes)):
            yield [(label,ops[i]) for label,ops in lanes if len(ops)>i]

def overlaps(a,b):
    return max(a[0],b[0])<=min(a[2],b[2]) and max(a[1],b[1])<=min(a[3],b[3])

def chart_data(src,name,s,writes):
    # Require a category and a numeric or formula series in a data row.
    labels=set();points=set()
    def add(a,v,f):
        y,x=coord(a)
        if not inside(src,y,x) or y==src[0]:return
        if x==src[1] and (f is not None or v not in (None,'')):labels.add(y)
        elif x>src[1] and (f is not None or type(v) in (int,float)):points.add(y)
    for a,(v,f,err) in s['cells'].items():
        if (name,a) not in writes and not err:add(a,v,f)
    for (sheet,a),op in writes.items():
        if name==sheet and not op.get('clear'):add(a,op.get('v'),op.get('f'))
    return bool(points&labels)

class Plan:
    def __init__(self,book,path):
        raw=json.loads(path.read_text('utf-8-sig'))
        fields(raw,'source_sha256 steps')
        check(raw.get('source_sha256')==book.sha,'源文件与读表时不同，请重新 inspect 并按新内容规划。')
        steps=raw.get('steps')
        check(isinstance(steps,list) and 1<=len(steps)<=500,'缺少任务步骤或步骤超过 500。')
        self.names=set(book.sheets); self.charts=[]; self.writes={};self.steps=[];self.total=0;self.formulas=0;self.touched=set()
        chart_boxes={}
        for st in steps:
            fields(st,'sheet create tasks')
            name=st.get('sheet');create=st.get('create',False)
            check(type(create)==bool and isinstance(name,str) and 1<=len(name)<=31 and not re.search(r'[:\\/?*\[\]\x00-\x1f]',name),'表名格式有误。')
            if create:
                check(not book.protected and name.casefold() not in {k.casefold() for k in self.names},'不能新建同名工作表或工作簿已受保护。')
                self.names.add(name)
            check(name in self.names,'请先新建工作表 '+name)
            s=book.sheets.get(name,sheet_info())
            check(not s['hidden'] and not s['protected'],'工作表隐藏或受保护，未修改。'+name)
            tasks=st.get('tasks')
            check(isinstance(tasks,list) and 1<=len(tasks)<=16,'每个步骤应包含 1 到 16 组并行任务。')
            lanes=[];seen_ops=set()
            for i,t in enumerate(tasks):
                fields(t,'label range values value formula style chart replace clear')
                a=t.get('range');r,c,b,d=area(a)
                label=t.get('label','任务'+str(i+1))
                check(isinstance(label,str) and 0<len(label)<=10 and label.isprintable(),'光标名称限制为 1 到 10 个可见字符。')
                mode=[k for k in ('values','value','formula','chart','clear') if k in t]
                form=style(t.get('style',{}))
                check(len(mode)==1 or (not mode and form),'每项限一种写入操作，或仅设置格式。')
                kind=mode[0] if mode else 'style'
                replace=t.get('replace',False)
                check(type(replace)==bool and (kind!='clear' or (t['clear'] is True and replace)),'清空内容需要显式授权。')
                ops=[]
                boxes=chart_boxes.setdefault(name,[])
                check(not any(overlaps((r,c,b,d),box) for box in boxes),'任务区域与计划内图表重叠，请移至空白区域。')
                if kind=='chart':
                    g=t['chart'];fields(g,'type source title')
                    check(not form and b>r and d>c and g.get('type') in ('column','bar','line','pie','doughnut','scatter','area'),'图表需指定类型和摆放区域。')
                    check(isinstance(g.get('title',''),str) and len(g.get('title',''))<=100,'图表标题过长。')
                    src=area(g.get('source'))
                    check(src[0]<src[2] and src[1]<src[3],'图表需至少两行两列。')
                    check(not any(inside((r,c,b,d),*coord(x)) for x in s['cells']) and not any(sheet==name and inside((r,c,b,d),*coord(x)) for sheet,x in self.writes),'图表会遮挡数据，请换到空白区域。')
                    check(chart_data(src,name,s,self.writes),'图表数据源中没有可用的分类和数值，请先完成数据步骤。')
                    check(not any(op.get('v') is not None or op.get('f') or op.get('clear') for _,ops0 in lanes for op in ops0),'图表请单独放在数据写完后的步骤。')
                    boxes.append((r,c,b,d))
                    ops=[dict(a=a,chart=g)]
                    self.charts.append((name,g))
                else:
                    check(not any('chart' in op for _,ops0 in lanes for op in ops0),'图表请单独放在数据写完后的步骤。')
                    check((b-r+1)*(d-c+1)<=50000,'每个任务最多 50000 格，请拆分。')
                    if kind=='values':
                        matrix=t[kind]
                        check(isinstance(matrix,list) and len(matrix)==b-r+1 and all(isinstance(row,list) and len(row)==d-c+1 for row in matrix),'二维数据与范围尺寸不符 '+a)
                    if kind=='formula':check(isinstance(t[kind],str),'公式须为字符串。')
                    for y in range(r,b+1):
                        for x in range(c,d+1):
                            address=col(x)+str(y);key=(name,address)
                            op=dict(a=address)
                            if kind in ('values','value'):
                                v=matrix[y-r][x-c] if kind=='values' else t[kind]
                                if v is None:continue
                                check_value(v);op['v']=v
                            elif kind=='formula':
                                op['f']=formula(t[kind].replace('{row}',str(y)).replace('{col}',col(x)),self.names)
                                self.formulas+=1
                            elif kind=='clear':op['clear']=True
                            check(not any(inside(rect,y,x) and rect[:2]!=(y,x) for rect in s['merges']),'请只写入合并区域的左上角 '+address)
                            check(y not in s['hiddenRows'] and not any(l<=x<=h for l,h in s['hiddenCols']),'目标被筛选或隐藏 '+address+'，请跳过。')
                            if kind!='style':
                                check(key not in self.writes,'重复写入 '+name+'!'+address)
                                check(not any(inside(rect,y,x) for rect in s['arrays']),'目标属于数组公式 '+address)
                                check(replace or address not in s['cells'],'目标已有内容 '+name+'!'+address+'。请按需求选择空白区域或明确替换。')
                                if replace:op['replace']=True
                                self.writes[key]=op
                            check(address not in seen_ops,'同一步骤存在重叠的写入或样式，请合并或分步处理。')
                            seen_ops.add(address)
                            if form:op['style']=form
                            ops.append(op)
                check(ops,'任务范围内没有可执行操作。')
                self.total+=len(ops)
                check(self.total<=50000,'一次任务上限 50000 个操作。')
                check(label not in [row[0] for row in lanes],'同一步骤请使用不同的光标名称。')
                lanes.append((label,ops))
            self.steps.append((name,create,lanes));self.touched.add(name)
    def summary(self):
        return dict(operations=self.total,writes=len(self.writes),formulas=self.formulas,charts=len(self.charts),sheets=sorted(self.touched),
                    replaced=sum(bool(v.get('replace')) for v in self.writes.values()))
