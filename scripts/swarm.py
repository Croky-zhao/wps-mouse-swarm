#!/usr/bin/env python3
"""Run checked tasks or the built-in demo on private WPS copies."""
import sys
sys.dont_write_bytecode=True
import argparse, contextlib, json, math, os, queue, re, secrets, shutil, subprocess, tempfile, threading, time, zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from xml.etree import ElementTree as ET
from pathlib import Path
from runtime import WINDOWS, ASSETS, RUNS, PLAN, registered_version, DATA, check, doctor, setup, configure, exclusive

class Request(BaseHTTPRequestHandler):
    def log_message(self,*args): pass
    def do_POST(self):
        self.connection.settimeout(3)
        if self.path!='/'+self.server.key or self.headers.get('Host')!='127.0.0.1:'+str(self.server.server_port):
            self.send_error(404);return
        try:
            size=int(self.headers.get('Content-Length','0'))
            if not 0<size<8192: raise ValueError()
            req=json.loads(self.rfile.read(size))
            if not isinstance(req,dict) or not isinstance(req.get('data'),dict): raise ValueError()
            reply=queue.Queue(1)
            self.server.events.put_nowait((req,reply))
            payload=json.dumps(reply.get(timeout=23)).encode()
        except (ValueError,queue.Full,queue.Empty,TimeoutError):
            self.send_error(400);return
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin','*')
        self.send_header('Cache-Control','no-store')
        self.send_header('Content-Type','application/json')
        self.send_header('Content-Length',str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

def open_link():
    if WINDOWS:
        from win_wps import WindowsLink
        return WindowsLink()
    return Link()


class Link:
    def __init__(self):
        self.s=ThreadingHTTPServer(('127.0.0.1',0),Request)
        self.key=self.s.key=secrets.token_hex(16)
        self.s.events=queue.Queue(2)
        self.name='WPS-Swarm-%s-%s.xlsx'%(self.s.server_port,self.s.key)
        self.seq=0
        self.reply=None
    def __enter__(self):
        threading.Thread(target=self.s.serve_forever,kwargs={'poll_interval':.05},daemon=True).start()
        return self
    def __exit__(self,*args):
        if self.reply: self.reply.put_nowait({'end':True})
        self.s.shutdown()
        self.s.server_close()
    def open(self,app,workbook):
        subprocess.run(['/usr/bin/open','-a',str(app),str(workbook)],check=True,timeout=15)
        hello=self.receive(45)
        check(hello.get('ready') and hello.get('version') and hello.get('version')==registered_version(),
              '加载项需要重新加载，请保存工作、正常退出 WPS 后重试。')
    def receive(self,timeout=6):
        try: request,self.reply=self.s.events.get(timeout=timeout)
        except queue.Empty:
            raise RuntimeError('未收到 WPS 回复。请确认已启用“多光标演示”加载项，保存文件并正常退出 WPS 后再试。')
        check(request.get('seq')==self.seq,'步骤不匹配，已停止。')
        data=request['data']
        check('error' not in data,'WPS 已停止。'+str(data.get('error','')))
        return data
    def call(self,op,**fields):
        self.reply.put_nowait(dict(seq=self.seq,op=op,**fields))
        self.reply=None
        self.seq+=1
        return self.receive(45 if op in ('finish','convert','save') else 15)

class Overlay:
    def __init__(self,binary,name,pos,video):
        cmd=[str(binary),name]+([str(video)] if video else [])
        env=dict(os.environ,SWARM_LEFT=str(pos['x']-40),SWARM_TOP=str(pos['y']-217))
        if WINDOWS:
            cmd=[sys.executable,'-B','-X','utf8','-u',*cmd]
        self.proc=subprocess.Popen(cmd,cwd=ASSETS,env=env,stdin=subprocess.PIPE,stdout=subprocess.PIPE,
                                   text=True,encoding='utf-8',bufsize=1,
                                   creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        self.lines=queue.Queue()
        def consume():
            for line in self.proc.stdout:self.lines.put(line.strip())
            self.lines.put(None)
        threading.Thread(target=consume,daemon=True).start()
    def ready(self):
        messages=[]
        while True:
            try: line=self.lines.get(timeout=12)
            except queue.Empty: raise RuntimeError('光标层启动超时。请确认 WPS 窗口可见。')
            check(line is not None,'光标层启动失败。请检查 WPS 窗口。'+' '.join(messages))
            if line.startswith('ready '):
                return [int(q) for q in line.split()[1:]]
            messages.append(line)
    def draw(self,points):
        check(self.proc.poll() is None,'窗口发生变化，已停止。')
        self.proc.stdin.write(json.dumps(points,allow_nan=False)+'\n')
        self.proc.stdin.flush()
    def finish(self):
        if self.proc.poll() is None:
            try:self.proc.stdin.close()
            except BrokenPipeError:pass
            try:self.proc.wait(timeout=15 if WINDOWS else 6)
            except subprocess.TimeoutExpired:
                self.proc.terminate()
                self.proc.wait(timeout=3)
        return self.proc.returncode

def column(a):
    c=0
    for ch in re.match('[A-Z]+',a).group():c=c*26+ord(ch)-64
    return c

def point(pg,item,geo):
    i,a,_=item
    c=column(a);r=int(re.search('[0-9]+',a).group())
    x,y,k,d=geo
    l=x+(.31 if c==2 else 2.05+c-3)*k
    if pg==0:
        y+=4.79*d
        w=(1.74 if c==2 else 6 if c>=12 else 2)*k
        h=(2 if c>=12 else r-5)*d
        if r==37:y+=31*d;h=d
    elif pg==1:
        y+=5.3*d; w=(1.74 if c==2 else 1 if c==12 else 2)*k;h=(r-46)*d
    else:
        h=round(d*1.4)
        y+=5.09*d+(r-87)*h
        if c==34:w=2*k
        else:l=x+2.05*k;w=(c-2)*k
    return [round(q) for q in (i,l+w-3,y+h-3,l,y,w,h)]

def verify(path):
    with zipfile.ZipFile(path) as z:
        check(z.testzip() is None,'工作簿校验失败。')
        sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        cells={el.get('r'):el for el in sheet.findall('.//{*}c')}
        strings=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            strings=[''.join(e.itertext()) for e in ET.fromstring(z.read('xl/sharedStrings.xml'))]
        def value(a):
            el=cells[a];v=el.findtext('{*}v')
            check(el.get('t')!='e',a+' 公式计算错误')
            if el.get('t')=='inlineStr':return ''.join(el.itertext())
            if el.get('t')=='s':return strings[int(v)]
            if el.get('t')=='str':return v
            return float(v)
        count=formulas=0
        for page in PLAN:
            for batch in page:
                for _,addr,v in batch:
                    count+=1
                    if isinstance(v,str) and v.startswith('='):
                        f=cells[addr].findtext('{*}f')
                        check(f==v[1:] and math.isfinite(value(addr)),addr+' 公式未保存。')
                        formulas+=1
                    else:check(value(addr)==v,addr+' 的值与演示不符。')
        for c,target in zip('CEGI',[171714,88101,24880,58733]):
            check(sum(value(c+str(r)) for r in range(6,37))==value(c+'37')==target,'月合计不符。')
        check(value('AH90')==58733 and abs(value('AH91')-58733/171714)<1e-7,'汇总校验失败。')
        charts=[n for n in z.namelist() if re.search(r'/charts/chart\d+\.xml$',n)]
        check(len(charts)==7 and all(ET.fromstring(z.read(n)).find('.//{*}ser/{*}val/{*}numRef/{*}f') is not None for n in charts),'图表缺失或未关联数据。')
        check((count,formulas)==(503,374),'演示模板版本不匹配。')
        return dict(cells=count,formulas=formulas,charts=len(charts),profit=58733)

def play(link,layer,options):
    left,top,width,height=layer.ready()
    zoom=100 if WINDOWS else min(100,math.floor((width-47)/16.4),math.floor((height-275)/6.95))
    check(zoom>=55,'WPS 窗口太小。请放大后重试。')
    p=link.call('measure',zoom=zoom)
    check(p['charts']==7,'无法读取演示图表。')
    if not WINDOWS:
        check(p['zoom']==zoom,'无法正确设置缩放。')
        geo=(p['x']-left,p['y']-top,round(46*zoom/100),round(18*zoom/100))
        check(0<geo[0]<130 and 10<geo[1]<490,'无法定位网格。请把窗口放在主屏幕并关闭全屏。')
    wait=lambda ms:time.sleep(ms/1000/options.speed)
    wait(400)
    for page,steps in enumerate(PLAN):
        if page:
            for j in (1,4,10,19,28,35,39,41):
                target=1+41*(page-1)+j
                check(link.call('scroll',to=target)['scroll']==target,'滚动位置不符。')
                wait(25)
            wait(120)
        print('演示中',page+1,'/ 3',flush=True)
        for j,batch in enumerate(steps):
            start=time.monotonic()
            check(layer.proc.poll() is None,'光标层已关闭，演示停止。')
            response=link.call('write',page=page,row=j)
            check(response['done']==[v[1] for v in batch],'WPS 写入确认不完整。')
            if WINDOWS:
                from jobs import draw
                draw(layer,response,(left,top,width,height),[v[0] for v in batch],p['zoom'])
            else:
                layer.draw([point(page,item,geo) for item in batch])
            time.sleep(max(0,(.098 if page==2 else .09)/options.speed-(time.monotonic()-start)))
        wait(260);layer.draw([]);wait(1400 if page==2 else 480)
    result=link.call('save')
    check(result['count']==503 and result['saved'],'WPS 没有确认保存。')

def copy_result(src,dst):
    with src.open('rb') as f, dst.open('xb') as out: shutil.copyfileobj(f,out)

def run(opts,app,binary):
    dest=opts.output_dir.expanduser().resolve()
    dest.mkdir(parents=True,exist_ok=True)
    check(dest!=RUNS.resolve(),'请选择演示缓存以外的输出目录。')
    with open_link() as link, tempfile.TemporaryDirectory(dir=DATA) as temp:
        workbook=RUNS/link.name
        copy_result(ASSETS/'template.xlsx',workbook)
        video=Path(temp)/'record.mp4' if opts.record else None
        print('已创建独立的 WPS 演示副本。运行时请保留该窗口，不要切换或缩放。',flush=True)
        link.open(app,workbook)
        pos=link.call('prepare')
        time.sleep(.4)
        layer=Overlay(binary,link.name,pos,video)
        try: play(link,layer,opts)
        finally: rc=layer.finish()
        check(rc==0,'窗口发生变化或录屏未完成。')
        info=verify(workbook)
        stem='WPS-Swarm-'+time.strftime('%Y%m%d-%H%M%S')+'-'+link.key[:6]
        final=dest/(stem+'.xlsx')
        copy_result(workbook,final)
        info['workbook']=str(final)
        if video:
            check(video.is_file() and video.stat().st_size>1024,'未生成有效的录屏。')
            final_movie=dest/(stem+'.mp4')
            copy_result(video,final_movie)
            info['recording']=str(final_movie)
        print(json.dumps(info,ensure_ascii=False))

def main():
    os.umask(0o077)
    parser=argparse.ArgumentParser(description='在 Windows 或 macOS 的 WPS 表格中使用彩色光标填表、计算和绘图')
    sub=parser.add_subparsers(dest='task',required=True)
    sub.add_parser('doctor',help='只读检查运行环境')
    sub.add_parser('setup',help='检查 Windows 运行环境或安装 macOS 加载项')
    sub.add_parser('remove',help='移除多光标加载项，保留报表和其他加载项')
    sub.add_parser('verify',help='校验已保存的演示工作簿').add_argument('file',type=Path)
    go=sub.add_parser('run',help='新建副本，运行并校验')
    go.add_argument('--output-dir',type=Path,default=Path.cwd()/'outputs')
    go.add_argument('--speed',type=float,default=1.0,help='0.5 到 2，仅调整步骤之间的等待')
    go.add_argument('--record',action='store_true',help='额外录制本次 WPS 窗口与光标层，无音频')
    import jobs
    jobs.arguments(sub)
    opts=parser.parse_args()
    if WINDOWS:
        if opts.task=='remove':
            return print('Windows 通过 COM 直接操作 WPS，无需移除加载项。')
        if opts.task not in ('inspect','validate','verify') or getattr(opts,'file',None)=='@active':
            from win_env import enter
            enter()
    if opts.task=='doctor':return doctor()
    if opts.task=='verify':return print(json.dumps(verify(opts.file)))
    if opts.task in ('inspect','validate'):return jobs.execute(sys.modules[__name__],opts)
    with exclusive():
        if opts.task in ('apply','convert'):return jobs.execute(sys.modules[__name__],opts)
        return perform(opts)

def perform(opts):
    if opts.task=='remove':
        print('已移除专用加载项。重启 WPS 后生效。' if configure(True) else '当前未安装。')
        return
    if opts.task=='run':check(.5<=opts.speed<=2,'速度须在 0.5 到 2 之间。')
    app,binary,needs_restart=setup(getattr(opts,'record',False))
    if opts.task=='setup':return
    if needs_restart:sys.exit(3)
    run(opts,app,binary)

if __name__=='__main__':
    if WINDOWS:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    try:main()
    except KeyboardInterrupt:sys.exit('任务已停止，当前副本由 WPS 保留。')
    except (OSError,RuntimeError,ValueError,KeyError,TypeError,IndexError,StopIteration,OverflowError,subprocess.SubprocessError,ET.ParseError,zipfile.BadZipFile) as e:
        sys.exit('WPS Mouse Swarm 已停止。'+str(e))
