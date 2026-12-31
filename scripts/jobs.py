"""Execute checked jobs on private copies. Call from swarm.py only."""
from pathlib import Path
import json, math, os, subprocess, sys, tempfile, time
from runtime import RUNS, registered_version, DATA, check, setup, auth
from workbook import Book, resolve, digest, area, verify
from planner import Plan, batches

def arguments(sub):
    for mode,about in [('inspect','读取本地表格结构和样例'),('convert','将可信旧格式副本转换为 XLSX'),('validate','离线预检任务'),('apply','在真实 WPS 副本执行任务')]:
        p=sub.add_parser(mode,help=about)
        p.add_argument('file',help='本地路径、@active（当前已保存文件）或 @new（空白 Sheet1）')
        if mode=='inspect':
            p.add_argument('--sheet')
            p.add_argument('--range',dest='region')
        if mode in ('apply','validate'):p.add_argument('--plan',type=Path,required=True)
        if mode=='apply':
            p.add_argument('--record',action='store_true')
            p.add_argument('--speed',type=float,default=1.0)
            p.add_argument('--output-dir',type=Path,default=Path.cwd()/'outputs')

def emit(x):print(json.dumps(x,ensure_ascii=False,allow_nan=False),flush=True)

def connect(api,link,app,src,sha,mode):
    link.name=link.name.replace('WPS-Swarm-','WPS-'+mode+'-')
    if mode=='Convert':link.name=link.name[:-5]+src.suffix.lower()
    workbook=RUNS/link.name
    api.copy_result(src,workbook)
    check(digest(workbook)==sha,'复制期间源文件有变化，请重新检查。')
    print('正在打开独立的 WPS 副本，请保留窗口位置和缩放。',flush=True)
    subprocess.run(['/usr/bin/open','-a',str(app),str(workbook)],check=True,timeout=15)
    hello=link.receive(45)
    check(hello.get('ready') and hello.get('version') and hello.get('version')==registered_version(),'请保存工作，正常退出 WPS 并重试。')
    return workbook

def convert(api,src):
    check(src.suffix.lower() in ('.xls','.et'),'仅将可信的 .xls 或 .et 另存为 .xlsx。')
    check(src.stat().st_size<100*1024**2,'旧版工作簿过大，请用 WPS 另存为 .xlsx。')
    sha=digest(src)
    raw=src.read_bytes().replace(b'\x00',b'').upper()
    check(raw.startswith(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1') and not any(t in raw for t in (b'VBA',b'MACROS',b'AUTO_OPEN',b'ENCRYPTEDPACKAGE',b'ENCRYPTIONINFO')),'只接受普通的可信旧版二进制工作簿，请先在 WPS 另存为无宏 .xlsx。')
    app,_,restart=setup()
    if restart:sys.exit(3)
    with api.Link() as link:
        f=connect(api,link,app,src,sha,'Convert')
        ok=link.call('convert',auth=auth())
        path=Path(str(f)+'.xlsx')
        check(ok.get('saved') and path.is_file() and digest(src)==sha,'未能确认副本另存成功。')
        emit(Book(path).summary())

def visible(view,r,c):
    top,left,h,w=view['visible']
    return top<=r<top+max(1,h-1) and left<=c<left+max(1,w-1)

def draw(layer,reply,frame,ids):
    left,top,width,height=frame
    check(len(reply['boxes'])==len(ids) and reply['z']==100,'无法确认网格位置。')
    points=[]
    for i,(x,y,w,h) in zip(ids,reply['boxes']):
        check(all(isinstance(q,(float,int)) and math.isfinite(q) for q in (x,y,w,h)),'网格的位置无效。')
        l=round(reply['x']-left+x*1.2);t=round(reply['y']-top+y*1.2)
        w=min(round(w*1.2),width-l-16);h=min(round(h*1.2),height-58-t)
        check(0<l<width and 80<t<height and w>0 and h>0,'目标超出可见网格，请放大 WPS 窗口或检查冻结窗格。')
        points.append([i,l+w-3,t+h-3,l,t,w,h])
    layer.draw(points)

def play(link,layer,plan,speed):
    frame=layer.ready()
    delay=lambda n:time.sleep(n/speed)
    delay(.35)
    last=None;count=0
    for name,create,lanes in plan.steps:
        if name!=last:
            if last is not None:layer.draw([]);delay(.25)
            view=link.call('sheet',sheet=name,create=create)
            last=name;delay(.3)
        print('WPS 正在处理',name,'·', '、'.join(label for label,_ in lanes),flush=True)
        groups=list(batches(lanes))
        labels=[]
        for batch in groups:
            for label,op in batch:
                if label not in labels:labels.append(label)
        layer.draw({'labels':labels})
        for batch in groups:
            pending=list(enumerate(batch))
            while pending:
                check(layer.proc.poll() is None,'光标层关闭，已停止。')
                group=[];rest=[]
                for index,(label,op) in pending:
                    r,c,b,d=area(op['a'])
                    if not group and not visible(view,r,c):
                        layer.draw([])
                        y,x,h,w=view['visible']
                        keep_row=y<=r<y+max(1,h-1)
                        keep_col=x<=c<x+max(1,w-1)
                        view=link.call('move',row=view['row'] if keep_row else max(1,r-2),col=view['col'] if keep_col else max(1,c-1))
                        if not visible(view,r,c):view=link.call('move',row=r,col=c)
                        check(visible(view,r,c),'无法滚动到目标 '+op['a'])
                        delay(.15)
                    if visible(view,r,c):group.append((index,label,op))
                    else:rest.append((index,(label,op)))
                start=time.monotonic()
                ops=[op for _,_,op in group]
                ids=[labels.index(label) for _,label,_ in group]
                view=link.call('batch',ops=ops)
                check(view.get('done')==[op['a'] for op in ops],'WPS 写入确认不完整。')
                draw(layer,view,frame,ids)
                count+=len(ops);pending=rest
                t=.45 if len(groups)<5 else .22 if len(groups)<25 else .118 if len(groups)<150 else .045
                time.sleep(max(0,t/speed-(time.monotonic()-start)))
        delay(.32)
    delay(.70)
    layer.draw([]);delay(.65)
    result=link.call('finish')
    check(result['saved'] and result['count']==count==plan.total,'WPS 未确认全部保存。')

def execute(api,opts):
    src=resolve(opts.file)
    if opts.task=='convert':return convert(api,src)
    book=Book(src)
    if opts.task=='inspect':
        inventory=book.summary(opts.sheet,opts.region)
        if opts.file=='@active':inventory['snapshot']='当前文件上次保存的版本，未保存改动不包含在内'
        return emit(inventory)
    plan=Plan(book,opts.plan)
    if opts.task=='validate':return emit(plan.summary())
    check(.5<=opts.speed<=2,'速度须在 0.5 到 2 之间。')
    dest=opts.output_dir.expanduser().resolve()
    check(not dest.is_relative_to(RUNS.resolve()),'请选择缓存以外的交付目录。')
    dest.mkdir(parents=True,exist_ok=True)
    app,binary,restart=setup(opts.record)
    if restart:sys.exit(3)
    with api.Link() as link,tempfile.TemporaryDirectory(dir=DATA) as tmp:
        f=connect(api,link,app,src,book.sha,'Job')
        pos=link.call('init',auth=auth(),total=plan.total)
        video=Path(tmp)/'job.mp4' if opts.record else None
        time.sleep(.35)
        layer=api.Overlay(binary,link.name,pos,video)
        try:play(link,layer,plan,opts.speed)
        finally:rc=layer.finish()
        check(rc==0,'窗口发生变化或录制失败。')
        result=verify(book,f,plan)
        base='新建表格' if opts.file=='@new' else '工作簿' if src.parent==RUNS else src.stem[:50]
        stem=base+'-多光标-'+time.strftime('%Y%m%d-%H%M%S')+'-'+link.s.key[:5]
        out=dest/(stem+'.xlsx')
        api.copy_result(f,out)
        check(digest(out)==result.sha,'交付副本与检查结果不一致。')
        info=plan.summary()
        info.update(workbook=str(out),verified=True,source_unchanged=True)
        if video:
            check(video.is_file() and video.stat().st_size>1024,'录制失败，工作簿已保存 '+str(out))
            movie=dest/(stem+'.mp4')
            api.copy_result(video,movie);info['recording']=str(movie)
        emit(info)
