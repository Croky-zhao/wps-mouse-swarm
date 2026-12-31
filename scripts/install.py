#!/usr/bin/env python3
"""Install the skill bundle for one host without starting WPS or editing host settings."""
import argparse
import hashlib
import os
from pathlib import Path
import shutil
import sys
import tempfile

NAME = 'wps-mouse-swarm'
SOURCE = Path(__file__).resolve().parents[1]
FILES = (
    'SKILL.md', 'agents/openai.yaml', 'references/plan.md',
    'scripts/install.py', 'scripts/runtime.py', 'scripts/swarm.py',
    'scripts/Swarm.swift', 'scripts/jobs.py', 'scripts/planner.py', 'scripts/workbook.py',
    'assets/blank.xlsx', 'assets/template.xlsx', 'assets/plan.json', 'assets/NOTICE.txt',
    'assets/overlay.html', 'assets/addin/main.js', 'assets/addin/index.html', 'assets/addin/ribbon.xml',
)
# Fingerprints of the files shipped by previous installers. Leave local edits alone.
PREVIOUS = {
    'b01f219cbde3d0fb550471152abffdc3dfa3b001d58b8907279e92301840497e': 'v1',
    'a6feca8e1621b841d133f29b90bca9c65f048dd1e3e42c89e463365349227c34': 'v2',
}


def destination(target, project):
    if project is not None:
        project = project.expanduser().resolve()
        if not project.is_dir():
            raise RuntimeError('请指定已存在的 DSH 项目根目录。')
        base = project / '.dsh'
        if base.is_symlink():
            raise RuntimeError('项目的 .dsh 是符号链接，未写入。')
    else:
        override = os.environ.get(target.upper() + '_HOME', '')
        base = (Path(override).expanduser() if override.strip() else Path.home() / ('.' + target)).resolve()
    if (base / 'skills').is_symlink():
        raise RuntimeError('技能目录是符号链接，未写入。')
    return base / 'skills' / NAME


def fingerprint(root):
    digest = hashlib.sha256()
    extra = False
    for p in sorted(root.rglob('*')):
        if p.is_symlink():
            raise RuntimeError('已有技能含符号链接，已保留。')
        local = p.relative_to(root)
        if p.is_dir() or p.name == '.DS_Store' or '__pycache__' in local.parts:
            continue
        if str(local) not in FILES or not p.is_file():
            extra = True
            continue
        digest.update(str(local).encode() + b'\0' + p.read_bytes())
    return None if extra else digest.hexdigest()


def install(dst):
    for name in FILES:
        f = SOURCE / name
        if not f.is_file() or SOURCE not in f.resolve().parents or f.is_symlink():
            raise RuntimeError('缺少有效资源。' + name)
    if dst.is_symlink() or (dst.exists() and not dst.is_dir()):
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
            if folder.is_symlink():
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


def main():
    parser = argparse.ArgumentParser(description='安装 WPS 多光标助手，不修改模型或 WPS 设置。')
    parser.add_argument('--target', choices=['codex', 'dsh'], default='codex',
                        help='安装到 Codex（默认）或 DeepSeek Harness（dsh）')
    parser.add_argument('--project', type=Path, metavar='DIR',
                        help='仅限 DSH，安装到指定项目的 .dsh/skills 目录')
    args = parser.parse_args()
    if args.project is not None and args.target != 'dsh':
        parser.error('--project 需要同时指定 --target dsh。')
    dst = destination(args.target, args.project)
    install(dst)
    host, prefix = ('DSH', '/') if args.target == 'dsh' else ('Codex', '$')
    print(host, '技能已就绪', dst)
    print(f'在 {host} 中输入「{prefix}{NAME} 运行一次 WPS 多光标演示」。')


if __name__ == '__main__':
    try:
        main()
    except (RuntimeError, OSError) as exc:
        sys.exit(str(exc))
