"""Windows desktop WPS Spreadsheets. Direct COM calls, no HTTP listener or JS add-in."""
from contextlib import contextmanager
from pathlib import Path
import math
import re
import secrets
import time

from runtime import RUNS, PLAN, check
from win_env import PROGID
from workbook import col

CHARTS = {'column': 51, 'bar': 57, 'line': 4, 'pie': 5, 'area': 1, 'doughnut': -4120, 'scatter': -4169}


@contextmanager
def com_errors():
    from pywintypes import com_error
    try:
        yield
    except (com_error, AttributeError) as exc:
        raise RuntimeError('WPS 表格接口调用失败。请检查是否有对话框、保护或版本限制。' + str(exc)) from exc


def active_file():
    import win32com.client
    with com_errors():
        app = win32com.client.GetActiveObject(PROGID)
        book = app.ActiveWorkbook
        check(book is not None and book.Saved, '请先在 WPS 保存表格。')
        path = Path(book.FullName)
        check(path.is_absolute() and path.is_file() and path.name == book.Name,
              '请提供已保存的本地工作簿路径。')
        return path.resolve()


def color(hex_value):
    return int.from_bytes(bytes.fromhex(hex_value[1:]), 'little')


def apply_style(cell, style):
    for key, value in style.items():
        if key == 'fill':
            cell.Interior.Color = color(value)
        elif key == 'color':
            cell.Font.Color = color(value)
        elif key == 'bold':
            cell.Font.Bold = value
        elif key == 'size':
            cell.Font.Size = value
        elif key == 'format':
            cell.NumberFormat = value
        elif key == 'align':
            cell.HorizontalAlignment = {'left': -4131, 'center': -4108, 'right': -4152}[value]
        elif key == 'wrap':
            cell.WrapText = value
        elif key == 'width':
            cell.ColumnWidth = value
        elif key == 'height':
            cell.RowHeight = value


def perform(sheet, op):
    """Only consume planner.Plan operations or the bundled demo. Never evaluate cell text."""
    cell = sheet.Range(op['a'])
    if 'chart' in op:
        spec = op['chart']
        chart = sheet.ChartObjects().Add(cell.Left, cell.Top, cell.Width, cell.Height).Chart
        chart.SetSourceData(sheet.Range(spec['source']))
        chart.ChartType = CHARTS[spec['type']]
        if spec.get('title'):
            chart.HasTitle = True
            chart.ChartTitle.Text = spec['title']
    elif 'f' in op or 'v' in op or op.get('clear'):
        check(op.get('replace') or (cell.Value2 in (None, '') and not cell.HasFormula),
              op['a'] + ' 已有内容，未覆盖。')
        if 'f' in op:
            cell.Formula = op['f']
            check(cell.HasFormula, op['a'] + ' 公式写入失败。')
        elif op.get('clear'):
            check(op.get('replace'), '清空需要指定 replace。')
            cell.ClearContents()
        else:
            val = op['v']
            if isinstance(val, str) and re.match(r"^[=+@\-\d'\s]", val):
                val = "'" + val
            cell.Value2 = val
            check(not cell.HasFormula, '文字被识别为公式，已停止。')
    apply_style(cell, op.get('style', {}))


def bounds(sheet, address):
    cell = sheet.Range(address)
    if ':' not in address and cell.MergeCells:
        cell = cell.MergeArea
    return [cell.Left, cell.Top, cell.Width, cell.Height]


def grid(window):
    """Measure physical pixels per point instead of assuming 96 DPI."""
    x, y = window.PointsToScreenPixelsX(0), window.PointsToScreenPixelsY(0)
    sx = (window.PointsToScreenPixelsX(720) - x) / 720
    sy = (window.PointsToScreenPixelsY(720) - y) / 720
    check(all(math.isfinite(v) and 0.2 < v < 10 for v in (sx, sy)), '无法测量 WPS 网格。')
    return x, y, sx, sy


class WindowsLink:
    """The same synchronous batches as the Mac runner, bound to one private copy."""
    def __init__(self):
        self.key = secrets.token_hex(16)
        self.name = 'WPS-Swarm-' + self.key + '.xlsx'
        self.app = self.book = None
        self.state = None
        self.count = 0

    def __enter__(self):
        return self

    def __exit__(self, *args):
        # The user can continue working. Never close or quit an existing WPS session.
        self.book = self.app = None

    def open(self, _app, workbook):
        from win32com.client import dynamic
        import ctypes
        ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
        check(workbook.resolve() == RUNS.resolve() / self.name and not workbook.is_symlink(),
              '仅允许打开本次生成的工作副本。')
        self.path = workbook.resolve()
        with com_errors():
            app = self.app = dynamic.Dispatch(PROGID)
            app.Visible = True
            legacy = self.path.suffix.lower() in ('.et', '.xls')
            if legacy:
                # Decline legacy conversion if this WPS build cannot disable macros.
                old = app.AutomationSecurity
                app.AutomationSecurity = 3
            try:
                if legacy:
                    check(app.AutomationSecurity == 3, '请在 WPS 中手动转换为无宏 XLSX。')
                self.book = app.Workbooks.Open(str(self.path), 0, False)
            finally:
                if legacy:
                    app.AutomationSecurity = old
            check(self.book is not None and not self.book.ReadOnly, '工作副本无法写入。')
            self.book.Activate()
            self.guard()
            time.sleep(.25)

    def guard(self):
        current = self.app.ActiveWorkbook
        check(current is not None and Path(current.FullName).resolve() == self.path and
              Path(self.book.FullName).resolve() == self.path, '工作簿已切换或路径变化，已停止。')
        w, s = self.app.ActiveWindow, self.book.ActiveSheet
        if self.state is not None:
            check((s.Name, w.Zoom, w.ScrollRow, w.ScrollColumn) == self.state,
                  '工作表、滚动位置或缩放已变化，已停止。')
        return w, s

    def view(self, w, s, reset=False):
        self.state = s.Name, w.Zoom, w.ScrollRow, w.ScrollColumn
        _, z, row, column = self.state
        if reset:
            check(row == 1 and column == 1, '无法定位首格，请检查冻结、拆分或隐藏区域。')
            self.origin = grid(w)
        x, y, sx, sy = self.origin
        start = s.Range(col(int(column)) + str(int(row)))
        visible = w.VisibleRange
        return dict(x=x-start.Left*sx, y=y-start.Top*sy, scale=(sx, sy), z=z,
                    row=row, col=column, visible=[visible.Row, visible.Column,
                                                  visible.Rows.Count, visible.Columns.Count])

    def call(self, action, **data):
        with com_errors():
            return self.step(action, **data)

    def step(self, action, **data):
        w, s = self.guard()
        if action == 'convert':
            target = Path(str(self.path) + '.xlsx')
            check(not target.exists(), '转换目标已存在。')
            self.book.SaveAs(str(target), 51)
            return dict(saved=bool(self.book.Saved) and Path(self.book.FullName).resolve() == target)
        if action in ('init', 'prepare', 'sheet'):
            if action == 'sheet':
                if data['create']:
                    s = self.book.Worksheets.Add()
                    s.Name = data['sheet']
                else:
                    s = self.book.Worksheets.Item(data['sheet'])
                s.Activate()
                check(self.book.ActiveSheet.Name == data['sheet'], '无法切换工作表。')
                w = self.app.ActiveWindow
            else:
                self.expected = data.get('total', 503)
            w.Zoom = 100
            w.ScrollColumn = 1
            w.ScrollRow = 1
            return self.view(w, s, reset=True)
        if action == 'measure':
            # The built-in pages span A:AI and up to 37 rows at a time.
            for zoom in range(100, 24, -5):
                w.Zoom = zoom
                visible = w.VisibleRange
                if visible.Columns.Count >= 36 and visible.Rows.Count >= 39:
                    break
            else:
                raise RuntimeError('演示需要更大的 WPS 窗口，请最大化后再试。')
            result = self.view(w, s, reset=True)
            result.update(zoom=w.Zoom, charts=s.ChartObjects().Count)
            return result
        if action == 'scroll':
            w.ScrollRow = data['to']
            self.view(w, s)
            return dict(scroll=w.ScrollRow)
        if action == 'move':
            w.ScrollRow, w.ScrollColumn = int(data['row']), int(data['col'])
            return self.view(w, s)
        if action in ('batch', 'write'):
            if action == 'batch':
                ops = data['ops']
            else:
                ops = []
                for _, address, value in PLAN[data['page']][data['row']]:
                    key = 'f' if isinstance(value, str) and value.startswith('=') else 'v'
                    ops.append({'a': address, key: value})
            check(1 <= len(ops) <= 16 and self.count + len(ops) <= self.expected, '任务操作数异常。')
            for op in ops:
                perform(s, op)
            self.count += len(ops)
            self.guard()
            result = self.view(w, s)
            result.update(done=[op['a'] for op in ops], boxes=[bounds(s, op['a']) for op in ops])
            return result
        if action in ('finish', 'save'):
            check(self.count == self.expected, '未写完计划内操作。')
            for index in range(1, self.book.Worksheets.Count + 1):
                self.book.Worksheets.Item(index).Calculate()
            self.guard()
            self.book.Save()
            return dict(saved=bool(self.book.Saved), count=self.count)
        raise RuntimeError('不支持的表格操作。')
