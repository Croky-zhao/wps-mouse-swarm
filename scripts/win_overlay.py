"""Click-through Win32 overlay. Receives labels and verified cell rectangles on stdin."""
import ctypes as ct
import json
import math
import os
from pathlib import Path
import queue
import re
import struct
import subprocess
import sys
import threading
import time

from PIL import Image, ImageDraw, ImageFont

COLORS = ('#168973', '#3869cc', '#be4a72', '#9462c9', '#cb8723', '#358dba', '#cd633a', '#587b27',
          '#af5078', '#297c8c', '#596dc4', '#c57c33', '#328b6d', '#7451b0', '#d34d55', '#2387be')
LABELS = 'Ada Sky Mia Eli Ben Tom Ivy Finn Ava Leo Zoe Dan Sam Nora Jay Max'.split()


def font_path():
    fonts = Path(os.environ['WINDIR']) / 'Fonts'
    for name in ('msyhbd.ttc', 'msyh.ttc', 'simhei.ttf', 'simsun.ttc', 'segoeui.ttf'):
        if (fonts / name).is_file():
            return str(fonts / name)
    raise RuntimeError('未找到可用的 Windows 字体。')


class Canvas:
    """All positions are relative to the measured WPS window, in physical pixels."""
    def __init__(self, size, dpi, font):
        self.size = size
        self.scale = dpi / 96
        self.font = ImageFont.truetype(font, round(13 * self.scale))
        self.labels = LABELS
        self.last = {}
        self.points = []
        self.start = 0

    def position(self, i, x, y, now):
        a, b = self.last.get(i, (x, y))
        t = (1 - min(1, max(0, now-self.start)/.115)) ** 3
        return round(x+(a-x)*t), round(y+(b-y)*t)

    def update(self, payload, now):
        if isinstance(payload, dict):
            self.labels = payload['labels']
            return
        self.last = {i: self.position(i, x, y, now) for i, x, y, *_ in self.points}
        self.points = payload
        self.start = now

    def frame(self, now):
        image = Image.new('RGBA', self.size)
        draw = ImageDraw.Draw(image)
        k = self.scale
        pen = max(1, round(1.65*k))
        for i, _, _, x, y, w, h in self.points:
            c = COLORS[i]
            draw.rectangle((x, y, x+w-1, y+h-1), fill=c+'13', outline=c, width=pen)
        placed = []
        for i, x, y, *_ in self.points:
            x, y = self.position(i, x, y, now)
            c, label = COLORS[i], self.labels[i]
            age = (now-self.start)/.32
            if 0 <= age < 1:
                r = (4+10*age)*k
                draw.ellipse((x-r, y-r, x+r, y+r), outline=c+('%02x' % round(190*(1-age))), width=pen)
            vertices = [(x+round(a*k), y+round(b*k)) for a, b in
                        [(0, 0), (5, 21), (9, 15), (15, 22), (19, 19), (13, 12), (20, 10)]]
            draw.polygon(vertices, fill=c)
            draw.line(vertices+[vertices[0]], fill='white', width=pen, joint='curve')
            l, t, r, b = draw.textbbox((0, 0), label, font=self.font)
            width = r-l+round(15*k)
            height = max(round(21*k), b-t+round(6*k))
            left = x+round(12*k) if x+width+16*k < self.size[0] else max(0, x-width-round(5*k))
            for offset in (18, -25, 42, -49, 66, -73):
                top = max(0, min(self.size[1]-height-1, y+round(offset*k)))
                if not any(left < xx+ww and left+width > xx and top < yy+hh and top+height > yy
                           for xx, yy, ww, hh in placed):
                    break
            placed.append((left, top, width, height))
            draw.rounded_rectangle((left, top, left+width, top+height), radius=round(5*k),
                                   fill=c, outline='white', width=max(1, round(k)))
            draw.text((left+(width-r+l)//2-l, top+(height-b+t)//2-t), label, font=self.font, fill='white')
        return image


def pixels(frame):
    # UpdateLayeredWindow expects premultiplied BGRA in a top-down DIB.
    return frame.convert('RGBa').tobytes('raw', 'BGRa')


class DIB:
    def __init__(self, size):
        self.size = size
        self.gdi = g = ct.WinDLL('gdi32', use_last_error=True)
        self.user = u = ct.WinDLL('user32', use_last_error=True)
        ptr, uint = ct.c_void_p, ct.c_uint
        g.CreateCompatibleDC.argtypes, g.CreateCompatibleDC.restype = [ptr], ptr
        g.CreateDIBSection.argtypes, g.CreateDIBSection.restype = [ptr, ptr, uint, ptr, ptr, uint], ptr
        g.SelectObject.argtypes, g.SelectObject.restype = [ptr, ptr], ptr
        g.DeleteObject.argtypes = g.DeleteDC.argtypes = [ptr]
        u.PrintWindow.argtypes = [ptr, ptr, uint]
        u.UpdateLayeredWindow.argtypes = [ptr, ptr, ptr, ptr, ptr, ptr, uint, ptr, uint]
        self.dc = g.CreateCompatibleDC(None)
        self.bits = ptr()
        w, h = size
        header = struct.pack('<IiiHHIIiiII', 40, w, -h, 1, 32, 0, 0, 0, 0, 0, 0)
        self.bitmap = g.CreateDIBSection(self.dc, header, 0, ct.byref(self.bits), None, 0)
        if not self.dc or not self.bitmap or not self.bits.value:
            raise ct.WinError(ct.get_last_error())
        self.previous = g.SelectObject(self.dc, self.bitmap)
        if not self.previous:
            raise ct.WinError(ct.get_last_error())

    def close(self):
        self.gdi.SelectObject(self.dc, self.previous)
        self.gdi.DeleteObject(self.bitmap)
        self.gdi.DeleteDC(self.dc)

    def show(self, hwnd, xy, frame):
        pair = ct.c_long * 2
        blend = (ct.c_ubyte * 4)(0, 0, 255, 1)
        raw = pixels(frame)
        ct.memmove(self.bits, raw, len(raw))
        if not self.user.UpdateLayeredWindow(hwnd, None, pair(*xy), pair(*self.size),
                                             self.dc, pair(0, 0), 0, blend, 2):
            raise ct.WinError(ct.get_last_error())

    def capture(self, target):
        # Never fall back to desktop capture: unrelated windows must stay out of the video.
        length = math.prod(self.size)*4
        ct.memset(self.bits, 0, length)
        if not self.user.PrintWindow(target, self.dc, 2):
            raise RuntimeError('WPS 未提供可录制的窗口画面。')
        self.gdi.GdiFlush()
        image = Image.frombytes('RGB', self.size, ct.string_at(self.bits, length), 'raw', 'BGRX')
        if not any(high-low > 10 for low, high in image.getextrema()):
            raise RuntimeError('WPS 返回空画面，已停止录屏。')
        return image


class Movie:
    fps = 15

    def __init__(self, encoder, path, size):
        w, h = size
        self.proc = subprocess.Popen(
            [encoder, '-nostdin', '-v', 'error', '-f', 'rawvideo', '-pix_fmt', 'rgb24',
             '-s', f'{w}x{h}', '-framerate', str(self.fps), '-i', 'pipe:0', '-an',
             '-vf', 'pad=ceil(iw/2)*2:ceil(ih/2)*2', '-c:v', 'libx264', '-preset', 'ultrafast',
             '-crf', '18', '-pix_fmt', 'yuv420p', '-movflags', '+faststart', '-n', str(path)],
            stdin=subprocess.PIPE, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        self.start = None
        self.count = 0

    def write(self, background, frame, now):
        if self.start is None:
            self.start = now
        background.paste(frame, mask=frame.getchannel('A'))
        raw = background.tobytes()
        n = max(1, 1+round((now-self.start)*self.fps)-self.count)
        for _ in range(min(n, self.fps)):
            self.proc.stdin.write(raw)
            self.count += 1

    def close(self):
        try:
            self.proc.stdin.close()
            if self.proc.wait(timeout=10) or not self.count:
                raise RuntimeError('录屏编码失败。')
        finally:
            if self.proc.poll() is None:
                self.proc.kill()
                self.proc.wait()


def find_window(gui, title):
    deadline = time.monotonic()+6
    while time.monotonic() < deadline:
        choices = []

        def visit(hwnd, _):
            if gui.IsWindowVisible(hwnd) and not gui.IsIconic(hwnd) and title in gui.GetWindowText(hwnd):
                x, y, right, bottom = gui.GetWindowRect(hwnd)
                if right-x >= 500 and bottom-y >= 300:
                    choices.append(hwnd)
            return True

        gui.EnumWindows(visit, None)
        if len(choices) == 1:
            return choices[0]
        time.sleep(.12)
    raise RuntimeError('无法唯一识别 WPS 工作副本，请将目标表格放在可见的独立窗口。')


def read_input(messages):
    try:
        for line in sys.stdin:
            messages.put(json.loads(line))
    finally:
        messages.put(None)


def main(name, video=None):
    import win32con as con
    import win32gui as gui
    if not re.fullmatch(r'WPS-(Job|Swarm)-[0-9a-f]{32}\.xlsx', name):
        raise RuntimeError('只允许定位由本次任务创建的 WPS 窗口。')
    user = ct.windll.user32
    user.SetProcessDpiAwarenessContext(ct.c_void_p(-4))
    title = Path(name).stem
    target = find_window(gui, title)
    rect = gui.GetWindowRect(target)
    x, y, right, bottom = rect
    size = width, height = right-x, bottom-y
    dpi = user.GetDpiForWindow(ct.c_void_p(target)) or 96
    canvas = Canvas(size, dpi, font_path())
    # Owned popup stays above WPS but below unrelated foreground applications.
    flags = con.WS_EX_LAYERED | con.WS_EX_TRANSPARENT | con.WS_EX_TOOLWINDOW | 0x08000000
    hwnd = gui.CreateWindowEx(flags, 'STATIC', 'WPS Mouse Swarm', con.WS_POPUP,
                              x, y, width, height, target, 0, 0, None)
    surface = DIB(size)
    movie = capture = None
    try:
        if video:
            from imageio_ffmpeg import get_ffmpeg_exe
            capture = DIB(size)
            movie = Movie(get_ffmpeg_exe(), video, size)
        messages = queue.SimpleQueue()
        threading.Thread(target=read_input, args=(messages,), daemon=True).start()
        gui.ShowWindow(hwnd, con.SW_SHOWNOACTIVATE)
        frame = canvas.frame(0)
        surface.show(hwnd, (x, y), frame)
        print('ready', x, y, width, height, flush=True)
        next_capture = next_draw = 0
        dirty = True
        while True:
            if gui.PumpWaitingMessages():
                raise RuntimeError('光标窗口已关闭。')
            if (not gui.IsWindowVisible(target) or gui.IsIconic(target) or
                    gui.GetWindowRect(target) != rect or title not in gui.GetWindowText(target)):
                raise RuntimeError('WPS 工作簿或窗口已变化。')
            now = time.monotonic()
            while not messages.empty():
                item = messages.get()
                if item is None:
                    return
                canvas.update(item, now)
                dirty = True
            if dirty or (now < canvas.start+.36 and now >= next_draw):
                frame = canvas.frame(now)
                surface.show(hwnd, (x, y), frame)
                dirty = False
                next_draw = now+1/45
            if movie and now >= next_capture:
                background = capture.capture(target)
                if title not in gui.GetWindowText(target):
                    raise RuntimeError('WPS 工作簿已切换，停止录屏。')
                movie.write(background, frame, now)
                next_capture = now+1/movie.fps
            time.sleep(.007)
    finally:
        if gui.IsWindow(hwnd):
            gui.DestroyWindow(hwnd)
        surface.close()
        if capture:
            capture.close()
        if movie:
            movie.close()


if __name__ == '__main__':
    try:
        main(*sys.argv[1:])
    except Exception as error:
        print('Windows 光标层错误', error, file=sys.stderr, flush=True)
        sys.exit(1)
