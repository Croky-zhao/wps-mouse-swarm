"""Shared task lifecycle and macOS add-in registration. Windows uses win_env and COM."""
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.parsers import expat
import secrets, contextlib, hashlib, json, os, platform, plistlib, re, shutil, subprocess, sys, tempfile, time

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / 'assets'
HOME = Path.home()
WINDOWS = sys.platform == 'win32'
if WINDOWS:
    from win_env import DATA
else:
    import fcntl
    DATA = HOME / 'Library/Application Support/WPSMouseSwarm'
RUNS = DATA / 'Runs'
CACHE = HOME / 'Library/Caches/WPSMouseSwarm'
BUNDLE = 'com.kingsoft.wpsoffice.mac'
BASE = HOME / 'Library/Containers' / BUNDLE / 'Data/.kingsoft/wps/jsaddons'
ID = 'codex-wps-mouse-swarm'
ADDIN = BASE / (ID + '_')
XML = BASE / 'publish.xml'
TAG = '<jsplugin name="%s" type="et" url="%s_/" enable="enable_dev"/>' % (ID, ID)
ENTRY = ('  ' + TAG + '\n').encode()
EMPTY = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<jsplugins>\n</jsplugins>\n'
MARKER = '.swarm-owner.json'
PLAN = json.loads((ASSETS/'plan.json').read_text('utf-8'))
VERSION = hashlib.sha256(b''.join((ASSETS/path).read_bytes() for path in
    ['plan.json','addin/main.js','addin/index.html','addin/ribbon.xml','template.xlsx'])).hexdigest()[:16]

def check(ok, message):
    if not ok:
        raise RuntimeError(message)

def wps_app():
    check(sys.platform == 'darwin','需要 macOS 和支持 JS 加载项的 WPS 桌面版。')
    for folder in (Path('/Applications'), HOME/'Applications'):
        for app in sorted(folder.glob('*.app')):
            if 'wps' not in app.name.lower() and '金山' not in app.name: continue
            try:
                p=plistlib.loads((app/'Contents/Info.plist').read_bytes())
            except (OSError, ValueError, plistlib.InvalidFileException): continue
            if p.get('CFBundleIdentifier') == BUNDLE:
                return app, p.get('CFBundleShortVersionString','?')
    raise RuntimeError('未找到匹配的 WPS 桌面版。仅识别 /Applications 或 ~/Applications 中的 '+BUNDLE+'。')

def compiler():
    p=subprocess.run(['/usr/bin/xcrun','--find','swiftc'],text=True,capture_output=True)
    check(p.returncode==0,'需要 Apple 命令行工具。运行 xcode-select --install 并在系统窗口中完成安装。')
    return p.stdout.strip()

def compile_layer(record=False):
    tool=compiler()
    if record:
        check(int(platform.mac_ver()[0].split('.')[0])>=15,'录屏需要 macOS 15 或更新版本。')
    src=ROOT/'scripts/Swarm.swift'
    build=hashlib.sha256(src.read_bytes()+str((platform.machine(),record,platform.mac_ver()[0])).encode()).hexdigest()[:12]
    CACHE.mkdir(parents=True,exist_ok=True,mode=0o700)
    dest=CACHE/('overlay-'+build)
    if not dest.is_file():
        with tempfile.TemporaryDirectory(dir=CACHE) as t:
            tmp=Path(t)/'overlay'
            cmd=[tool,'-O']+(['-D','RECORD'] if record else [])+[str(src),'-o',str(tmp)]
            result=subprocess.run(cmd,capture_output=True,text=True,timeout=180)
            check(result.returncode==0,'编译失败。请检查 Apple 命令行工具版本。\n'+result.stderr[:1200])
            os.replace(tmp,dest)
    subprocess.run([str(dest),'--check'],capture_output=True,check=True,timeout=10)
    return dest

AUTH = DATA/'local-key'
def auth():
    if WINDOWS: return None  # No HTTP channel on Windows.
    value=AUTH.read_text('ascii') if AUTH.is_file() else ''
    check(not AUTH.is_symlink() and (not value or re.fullmatch('[0-9a-f]{64}',value)),'本机加载项密钥文件异常。')
    return value

def installed_files(version=VERSION):
    cfg=('var SWARM_ROOT = '+json.dumps(str(RUNS.resolve()))+';\nvar SWARM_VERSION = '+
         json.dumps(version)+';\nvar SWARM_AUTH = '+json.dumps(auth())+';\nvar SWARM_PLAN = '+json.dumps(PLAN,separators=(',',':'))+';\n')
    entries={n:(ASSETS/'addin'/n).read_bytes() for n in ['index.html','ribbon.xml','main.js']}
    entries.update({'plan.js':cfg.encode(),'NOTICE.txt':(ASSETS/'NOTICE.txt').read_bytes()})
    hashes={n:hashlib.sha256(v).hexdigest() for n,v in entries.items()}
    entries[MARKER]=json.dumps({'name':ID,'hashes':hashes,'version':version},sort_keys=True).encode()
    return entries

def owned():
    if not ADDIN.exists(): return False
    msg='发现同名目录或修改过的加载项，已保留原文件。请检查 '+str(ADDIN)
    check(ADDIN.is_dir() and not ADDIN.is_symlink() and (ADDIN/MARKER).is_file(),msg)
    data=json.loads((ADDIN/MARKER).read_text())
    check(data['name']==ID and set(data['hashes'])==set(installed_files())-{MARKER},msg)
    check({p.name for p in ADDIN.iterdir()}<=set(installed_files())|{'.DS_Store'},msg)
    for name,h in data['hashes'].items():
        f=ADDIN/name
        check(f.is_file() and not f.is_symlink() and hashlib.sha256(f.read_bytes()).hexdigest()==h,msg)
    return True

def registered_version():
    """Reuse the exact v2 add-in on Macs that already run the Codex skill."""
    if not owned():
        return None
    receipt = json.loads((ADDIN / MARKER).read_bytes())
    version = receipt.get('version')
    # Only the status dialog changed. Limit compatibility to this release pair
    # and still check the plan, local auth, paths and every other file.
    legacy = (VERSION, version) == ('5b65f9155f1ed4b8', '08b8526cda4dcd7a')
    if version != VERSION and not legacy:
        return None
    expected = json.loads(installed_files(version)[MARKER])['hashes']
    if legacy:
        expected['main.js'] = '48fe653d892b7ed8278cc9c61662da25751f56f03216db04281f339ea384f227'
    return version if receipt['hashes'] == expected else None

def current_install():
    return registered_version() is not None

@contextlib.contextmanager
def exclusive():
    DATA.mkdir(mode=0o700,parents=True,exist_ok=True)
    with (DATA/'session.lock').open('a+b') as lock:
        lock.seek(0)
        try:
            if WINDOWS:
                import msvcrt
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as e:
            raise RuntimeError('已有演示或配置操作正在运行，请等它结束。') from e
        yield  # Closing the handle releases the lock on both platforms.

def registry():
    check(not XML.is_symlink() and not ADDIN.is_symlink(),'检测到符号链接，未改动 WPS 配置。')
    raw=XML.read_bytes() if XML.exists() else EMPTY
    check(b'<!DOCTYPE' not in raw and b'\0' not in raw,'WPS 注册文件格式不受支持，已保留原配置。')
    dom=ET.fromstring(raw)
    check(dom.tag=='jsplugins','无法识别 WPS 加载项配置，已保留原文件。')
    found=[el for el in dom if el.get('name')==ID or el.get('url')==ID+'_/']
    if found:
        check(len(found)==1 and found[0].attrib==ET.fromstring(TAG).attrib and not list(found[0]) and not (found[0].text or '').strip(),
              '检测到其他版本或已手动停用的同名注册项，请检查 WPS 加载项。')
    return raw,bool(found)

def updated(raw,remove=False):
    if remove:
        # Match attributes semantically and splice the real element only. Comments,
        # namespaces, line endings and arbitrary spacing of other entries survive.
        reader=expat.ParserCreate()
        offsets=[]
        def visit(name,attrs):
            if name=='jsplugin' and attrs==ET.fromstring(TAG).attrib:
                offsets.append(reader.CurrentByteIndex)
        reader.StartElementHandler=visit
        reader.Parse(raw, True)
        check(len(offsets)==1,'无法唯一识别注册项。')
        i=offsets[0]
        match=re.match(rb'<jsplugin\s+[^<>]+?(?:/\s*>|>\s*</jsplugin\s*>)',raw[i:])
        check(match is not None,'无法安全移除注册项。')
        j=i+match.end()
        if i>=2 and raw[i-2:j+1]==ENTRY: i-=2; j+=1
        out=raw[:i]+raw[j:]
    else:
        if b'</jsplugins>' not in raw:
            raw,n=re.subn(rb'<jsplugins\s*/>',b'<jsplugins>\n</jsplugins>',raw,count=1)
            check(n==1,'无法识别注册文件。')
        i=raw.rfind(b'</jsplugins>')
        out=raw[:i]+ENTRY+raw[i:]
    a,b=ET.fromstring(raw),ET.fromstring(out)
    check(len(b)==len(a)+(-1 if remove else 1),'WPS 配置验证失败。')
    return out

def commit(raw,out):
    if XML.exists():
        check(XML.read_bytes()==raw,'WPS 注册文件刚刚发生变化，已取消写入。')
        backups=DATA/'RegistryBackups'
        backups.mkdir(mode=0o700,parents=True,exist_ok=True)
        backup=backups/('publish-'+hashlib.sha256(raw).hexdigest()[:12]+'.xml')
        if not backup.exists():
            with backup.open('xb') as f: f.write(raw)
    with tempfile.TemporaryDirectory(dir=BASE) as tmp:
        p=Path(tmp)/'publish.xml'
        p.write_bytes(out)
        if XML.exists(): p.chmod(XML.stat().st_mode & 0o777)
        os.replace(p,XML)

def configure(remove=False):
    check(not WINDOWS, 'Windows 直接使用 WPS COM，无需注册加载项。')
    raw,found=registry()
    ours=owned()
    if remove:
        check(ours or not found,'没有所有权标记，保留现有配置。')
        if found:
            # Restore the original formatting only if nobody else touched the registry.
            receipt=json.loads((ADDIN/MARKER).read_bytes()).get("registry", {})
            out=updated(raw,True)
            if receipt.get("after")==hashlib.sha256(raw).hexdigest():
                if receipt.get("missing") and out==EMPTY and XML.read_bytes()==raw:
                    XML.unlink()
                    out=None
                elif not receipt.get('missing') and receipt.get("before"):
                    old=receipt["before"]
                    if re.fullmatch('[0-9a-f]{64}',old):
                        saved=DATA/'RegistryBackups'/('publish-'+old[:12]+'.xml')
                        if saved.is_file():
                            saved_bytes=saved.read_bytes()
                            if hashlib.sha256(saved_bytes).hexdigest()==old and updated(saved_bytes)==raw:
                                out=saved_bytes
            if out is not None: commit(raw,out)
        if ours: shutil.rmtree(ADDIN)
        return found or ours
    check(not found or ours,'已有同名注册项，未覆盖。')
    if not AUTH.exists():
        DATA.mkdir(parents=True,exist_ok=True,mode=0o700)
        with AUTH.open('x') as key: key.write(secrets.token_hex(32))
        AUTH.chmod(0o600)
    check(auth(),'本机加载项密钥文件为空。')
    files=installed_files()
    if found and current_install(): return False
    out=raw if found else updated(raw)
    meta=json.loads(files[MARKER])
    if not found:
        meta['registry']={'before':hashlib.sha256(raw).hexdigest(),'after':hashlib.sha256(out).hexdigest(),'missing':not XML.exists()}
    elif ours:
        meta['registry']=json.loads((ADDIN/MARKER).read_bytes()).get('registry',{})
    files[MARKER]=json.dumps(meta,sort_keys=True).encode()
    BASE.mkdir(mode=0o700,parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=BASE) as temp:
        stage,prev=Path(temp)/'next',Path(temp)/'old'
        stage.mkdir()
        for name,content in files.items(): (stage/name).write_bytes(content)
        if ours: ADDIN.rename(prev)
        try:
            stage.rename(ADDIN)
            if not found: commit(raw,out)
        except BaseException:
            if ADDIN.exists(): ADDIN.rename(stage)
            if prev.exists(): prev.rename(ADDIN)
            raise
    return True

def running():
    return subprocess.run(['/usr/bin/pgrep','-x','wpsoffice'],capture_output=True).returncode==0

def setup(record=False):
    if WINDOWS:
        from win_env import doctor as windows_doctor
        windows_doctor(record)
        RUNS.mkdir(parents=True, exist_ok=True)
        return None, ROOT / 'scripts/win_overlay.py', False
    app,v=wps_app()
    check((HOME/'Library/Containers'/BUNDLE/'Data').is_dir(),'请先启动一次 WPS，完成首次使用设置并退出。')
    layer=compile_layer(record)
    RUNS.mkdir(parents=True,exist_ok=True,mode=0o700)
    was_open=running()
    changed=configure()
    print('WPS',v,'|',('多光标加载项已安装' if changed else '多光标加载项已就绪'))
    if changed and was_open:
        print('WPS 已在运行。请保存文档后正常退出一次 WPS，再重试原任务。',flush=True)
    return app,layer,changed and was_open

def doctor():
    if WINDOWS:
        from win_env import doctor as windows_doctor
        return windows_doctor()
    app,v=wps_app()
    print('macOS',platform.mac_ver()[0],platform.machine(),'Python',platform.python_version())
    print('WPS',v,app,'正在运行' if running() else '已退出')
    print('Swift',compiler())
    check((HOME/'Library/Containers'/BUNDLE/'Data').is_dir(),'请先启动一次 WPS，完成首次使用设置并退出。')
    raw,found=registry()
    current=found and current_install()
    print('多光标加载项', '已注册' if current else '待安装或更新')
    print('演示资源', VERSION, len(PLAN),'屏')
