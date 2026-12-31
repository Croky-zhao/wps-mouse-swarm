#!/usr/bin/env python3
"""Install the skill bundle for one host without starting WPS or editing host settings."""
import argparse
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
import stat
import tempfile

sys.dont_write_bytecode = True

NAME = 'wps-mouse-swarm'
SOURCE = Path(__file__).resolve().parents[1]
FILES = (
    'SKILL.md', 'agents/openai.yaml', 'references/plan.md',
    'scripts/install.py', 'scripts/runtime.py', 'scripts/swarm.py',
    'scripts/Swarm.swift', 'scripts/jobs.py', 'scripts/planner.py', 'scripts/workbook.py',
    'scripts/win_env.py', 'scripts/win_wps.py', 'scripts/win_overlay.py',
    'assets/blank.xlsx', 'assets/template.xlsx', 'assets/plan.json', 'assets/NOTICE.txt',
    'assets/overlay.html', 'assets/addin/main.js', 'assets/addin/index.html', 'assets/addin/ribbon.xml',
)
# Fingerprints of the files shipped by previous installers. Leave local edits alone.
PREVIOUS = {
    '3074cdaa2313d903796a6fcae9de58a8637b8881e304e12576e95082ad5de3f9': 'v3',
    'b01f219cbde3d0fb550471152abffdc3dfa3b001d58b8907279e92301840497e': 'v1',
    'a6feca8e1621b841d133f29b90bca9c65f048dd1e3e42c89e463365349227c34': 'v2',
}


def redirected(path):
    if sys.platform == 'win32' and path.exists():
        attributes = getattr(path.lstat(), 'st_file_attributes', 0)
        if attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT:
            return True
    return path.is_symlink()


def destination(target, project):
    if project is not None:
        project = project.expanduser().resolve()
        if not project.is_dir():
            raise RuntimeError('请指定已存在的 DSH 项目根目录。')
        base = project / '.dsh'
        if redirected(base):
            raise RuntimeError('项目的 .dsh 是符号链接，未写入。')
    else:
        override = os.environ.get(target.upper() + '_HOME', '')
        base = (Path(override).expanduser() if override.strip() else Path.home() / ('.' + target)).resolve()
    if redirected(base / 'skills'):
        raise RuntimeError('技能目录是符号链接，未写入。')
    return base / 'skills' / NAME


def fingerprint(root):
    digest = hashlib.sha256()
    extra = False
    for p in sorted(root.rglob('*'), key=lambda item: item.relative_to(root).parts):
        if redirected(p):
            raise RuntimeError('已有技能含符号链接，已保留。')
        local = p.relative_to(root)
        if p.is_dir() or p.name == '.DS_Store' or '__pycache__' in local.parts:
            continue
        if local.as_posix() not in FILES or not p.is_file():
            extra = True
            continue
        content = p.read_bytes()
        if p.suffix != '.xlsx':
            content = content.replace(b'\r\n', b'\n')
        digest.update(local.as_posix().encode() + b'\0' + content)
    return None if extra else digest.hexdigest()


def install(dst):
    for name in FILES:
        f = SOURCE / name
        if not f.is_file() or SOURCE not in f.resolve().parents or f.is_symlink():
            raise RuntimeError('缺少有效资源。' + name)
    if redirected(dst) or (dst.exists() and not dst.is_dir()):
        raise RuntimeError('目标是符号链接或不是目录，未写入。')
    old = None
    if dst.exists():
        version = fingerprint(dst)
        if all((dst / n).is_file() and (SOURCE / n).read_bytes() == (dst / n).read_bytes() for n in FILES):
            return
        old = PREVIOUS.get(version)
        if not old:
            raise RuntimeError('已有不同或手动修改过的版本，已保留。' + str(dst))
    dst.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    # Never expose a partially copied bundle to the DSH skill watcher.
    with tempfile.TemporaryDirectory(dir=dst.parent, prefix='.stage-') as tmp:
        stage = Path(tmp) / NAME
        for item in FILES:
            (stage / item).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(SOURCE / item, stage / item)
        backup = None
        if old:
            folder = dst.parent.parent / 'backups'
            if redirected(folder):
                raise RuntimeError('备份目录是符号链接，已保留旧版。')
            folder.mkdir(parents=True, exist_ok=True, mode=0o700)
            backup = Path(tempfile.mkdtemp(dir=folder, prefix=f'{NAME}-{old}-')) / NAME
            dst.rename(backup)
        try:
            stage.rename(dst)
        except BaseException:
            if backup is not None:
                backup.rename(dst)
            raise
        if backup is not None:
            print('原版已备份至', backup)


def platform_name(offline=False):
    if sys.platform == 'win32':
        return 'Windows'
    if sys.platform == 'darwin':
        return 'macOS'
    if offline:
        return sys.platform + '（仅离线文件）'
    raise RuntimeError('请在 Windows 原生 Python 或 macOS 中安装。WSL 和 Linux 不支持实时操作。')


def main():
    parser = argparse.ArgumentParser(description='安装 WPS 多光标助手，不修改模型或 WPS 设置。')
    parser.add_argument('--target', choices=['codex', 'dsh'], default='codex',
                        help='安装到 Codex（默认）或 DeepSeek Harness（dsh）')
    parser.add_argument('--project', type=Path, metavar='DIR',
                        help='仅限 DSH，安装到指定项目的 .dsh/skills 目录')
    parser.add_argument('--with-recording', action='store_true',
                        help='Windows 额外准备 MP4 编码器，macOS 使用系统录屏')
    parser.add_argument('--offline', action='store_true', help='仅复制技能文件，跳过 Windows 依赖准备')
    args = parser.parse_args()
    system = platform_name(args.offline)
    print('已识别操作系统', system, flush=True)
    if args.offline and args.with_recording:
        parser.error('--offline 和 --with-recording 不能同时使用。')
    if args.project is not None and args.target != 'dsh':
        parser.error('--project 需要同时指定 --target dsh。')
    dst = destination(args.target, args.project)
    if system == 'Windows' and not args.offline:
        from win_env import bootstrap
        bootstrap(args.with_recording)
    install(dst)
    host, prefix = ('DSH', '/') if args.target == 'dsh' else ('Codex', '$')
    print(host, '技能已就绪', dst)
    if args.offline:
        print('已完成离线复制。实时操作需要在 Windows 或 macOS 上准备相应运行环境。')
    print(f'在 {host} 中输入「{prefix}{NAME} 运行一次 WPS 多光标演示」。')


if __name__ == '__main__':
    if sys.platform == 'win32':
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    try:
        main()
    except subprocess.CalledProcessError:
        sys.exit('Windows 依赖准备失败。请检查 Python、网络和上方的 pip 输出，然后重试。')
    except (RuntimeError, OSError) as exc:
        sys.exit(str(exc))
