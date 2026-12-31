"""Windows-only dependency bootstrap. Never writes to the system Python."""
import os
from pathlib import Path
import subprocess
import sys

DATA = Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData/Local') / 'WPSMouseSwarm'
ENV = DATA / ('py%d%d-v1' % sys.version_info[:2])
PYTHON = ENV / 'Scripts/python.exe'
PROGID = 'KET.Application'
REQUIREMENTS = ['pywin32>=311,<314', 'Pillow>=12,<14']
VIDEO = 'imageio-ffmpeg>=0.6,<0.9'


def registered():
    import winreg
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, PROGID + r'\CLSID', 0,
                                winreg.KEY_READ | view) as key:
                if winreg.QueryValueEx(key, '')[0]:
                    return True
        except OSError:
            pass
    return False


def bootstrap(record=False):
    if sys.version_info < (3, 11):
        raise RuntimeError('Windows 需要 Python 3.11 或更高版本，推荐 64 位 Python 3.12。')
    if not registered():
        print('提示：未检测到 KET.Application。实时操作需要提供 COM 接口的 WPS 表格桌面版。')
    if not ENV.exists():
        print('创建独立 Python 环境', ENV, flush=True)
        subprocess.run([sys.executable, '-I', '-m', 'venv', str(ENV)], check=True)
    if not PYTHON.is_file() or not (ENV / 'pyvenv.cfg').is_file():
        raise RuntimeError('运行环境不完整，请检查 ' + str(ENV))
    packages = REQUIREMENTS + ([VIDEO] if record else [])
    print('正在检查 Windows 依赖', *packages, flush=True)
    subprocess.run([str(PYTHON), '-I', '-m', 'pip', 'install', '--disable-pip-version-check',
                    '--only-binary=:all:', '--no-input', *packages], check=True)
    imports = 'import win32com.client, win32gui, PIL.Image, PIL.ImageFont'
    if record:
        imports += ', imageio_ffmpeg'
    subprocess.run([str(PYTHON), '-I', '-c', imports], check=True)


def enter():
    # Reuse this interpreter for the COM client and its overlay subprocess.
    if PYTHON.is_file() and Path(sys.prefix).resolve() != ENV.resolve():
        cmd = [str(PYTHON), '-B', '-X', 'utf8', str(Path(sys.argv[0]).resolve()), *sys.argv[1:]]
        raise SystemExit(subprocess.call(cmd))
    try:
        import win32com.client, win32gui, PIL.Image, PIL.ImageFont
    except ImportError as e:
        raise RuntimeError('缺少 Windows 依赖，请用同一版本的 Python 重新运行安装器。' + str(e)) from e


def doctor(record=False):
    import platform
    print('Windows', platform.version(), platform.machine(), 'Python', platform.python_version())
    if not registered():
        raise RuntimeError('未注册 KET.Application。请先打开一次 WPS 表格，检查此版本是否支持 COM 自动化。')
    print('已检测到 WPS 表格 COM 注册信息。实时操作需要本机交互式桌面。')
    if record:
        try:
            import imageio_ffmpeg
            imageio_ffmpeg.get_ffmpeg_exe()
        except (ImportError, RuntimeError) as e:
            raise RuntimeError('Windows 录屏需要用原安装命令加 --with-recording 安装编码器。') from e
