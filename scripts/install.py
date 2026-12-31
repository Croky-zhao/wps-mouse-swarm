#!/usr/bin/env python3
"""Copy this skill into Codex. Does not start WPS, edit TOML or install an MCP."""
from pathlib import Path
import os, tempfile, shutil, sys, hashlib
sys.dont_write_bytecode=True

def install():
    source=Path(__file__).resolve().parents[1]
    codex=Path(os.environ.get('CODEX_HOME') or '~/.codex').expanduser().resolve()
    dst=codex/'skills/wps-mouse-swarm'
    whitelist=['SKILL.md','agents/openai.yaml','scripts/runtime.py','scripts/install.py',
               'scripts/swarm.py','scripts/Swarm.swift','assets/template.xlsx','assets/plan.json',
               'assets/NOTICE.txt','assets/overlay.html','assets/addin/main.js',
               'assets/addin/index.html','assets/addin/ribbon.xml','scripts/jobs.py','scripts/planner.py',
               'scripts/workbook.py','references/plan.md','assets/blank.xlsx']
    for item in whitelist:
        f=source/item
        if not f.is_file() or source not in f.resolve().parents or f.is_symlink():
            raise RuntimeError('缺少有效资源。'+item)
    dst.parent.mkdir(mode=0o700,parents=True,exist_ok=True)
    if dst.is_symlink():raise RuntimeError('目标是符号链接，未写入。')
    identical=dst.exists() and all((dst/n).is_file() and (source/n).read_bytes()==(dst/n).read_bytes() for n in whitelist)
    if not identical:
        backup=None
        if dst.exists():
            items=sorted(dst.rglob('*'))
            if any(f.is_symlink() for f in items) or not dst.is_dir():raise RuntimeError('目标有符号链接或不是目录，已保留。')
            # Only migrate the exact, unmodified release. Never merge unknown user files.
            files=[f for f in items if f.is_file() and f.name!='.DS_Store' and '__pycache__' not in f.parts]
            version=hashlib.sha256(b''.join(str(f.relative_to(dst)).encode()+b'\0'+f.read_bytes() for f in files)).hexdigest()
            if version!='b01f219cbde3d0fb550471152abffdc3dfa3b001d58b8907279e92301840497e':
                raise RuntimeError('已有不同或手动修改过的版本，已保留。'+str(dst))
            d=codex/'backups'
            d.mkdir(parents=True,exist_ok=True,mode=0o700)
            backup=Path(tempfile.mkdtemp(dir=d,prefix='wps-mouse-swarm-v1-'))/'wps-mouse-swarm'

        with tempfile.TemporaryDirectory(dir=dst.parent,prefix='.stage-') as tmp:
            stage=Path(tmp)/'wps-mouse-swarm'
            for item in whitelist:
                (stage/item).parent.mkdir(parents=True,exist_ok=True)
                shutil.copy2(source/item,stage/item)
            if backup:dst.rename(backup)
            try:stage.rename(dst)
            except BaseException:
                if backup:backup.rename(dst)
                raise
            if backup:print('原版已备份至',backup)
    print('已安装到',dst)
    print('下一轮在 Codex 输入「用 $wps-mouse-swarm 按我的要求处理当前 WPS 表格」。')

if __name__=='__main__':
    try:install()
    except (RuntimeError,OSError) as e:sys.exit(str(e))
