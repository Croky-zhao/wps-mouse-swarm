"""Offline tests of the Windows controller. Uses fake WPS objects, never opens a desktop."""
from contextlib import nullcontext
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace as Obj
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
import install
import jobs
import swarm
import win_env
import win_wps
from planner import Plan
from workbook import area, Book


class Cell(Obj):
    @property
    def Formula(self):
        return self.formula

    @Formula.setter
    def Formula(self, value):
        self.formula = value
        self.HasFormula = True


class Sheet:
    def __init__(self, name):
        self.Name = name
        self.cells = {}
        self.ChartObjects = Mock()
        self.ChartObjects.return_value.Count = 7
        self.Activate = Mock()
        self.Calculate = Mock()

    def Range(self, address):
        if address not in self.cells:
            row, col, bottom, right = area(address)
            self.cells[address] = Cell(Left=(col-1)*36, Top=(row-1)*14, Width=(right-col+1)*36,
                                      Height=(bottom-row+1)*14, Value2=None, HasFormula=False,
                                      MergeCells=False, Font=Obj(), Interior=Obj())
        return self.cells[address]


class Window:
    Zoom = 100
    ScrollRow = ScrollColumn = 1

    def PointsToScreenPixelsX(self, points):
        return 50 + round(points*self.Zoom/50)

    def PointsToScreenPixelsY(self, points):
        return 200 + round(points*self.Zoom/50)

    @property
    def VisibleRange(self):
        return Obj(Row=self.ScrollRow, Column=self.ScrollColumn, Rows=Obj(Count=3000//self.Zoom),
                   Columns=Obj(Count=2400//self.Zoom))


class TestWindows(unittest.TestCase):
    def setUp(self):
        self.link = win_wps.WindowsLink()
        self.link.path = (ROOT / 'assets/blank.xlsx').resolve()
        self.sheet = Sheet('Sheet1')
        sheets = Obj(Item=lambda index: self.sheet, Count=1)
        self.book = Obj(FullName=str(self.link.path), ActiveSheet=self.sheet, Worksheets=sheets,
                        Saved=True, Save=Mock())
        self.link.book = self.book
        self.window = Window()
        self.link.app = Obj(ActiveWorkbook=self.book, ActiveWindow=self.window)
        self.panel = Mock()
        self.panel.ready.return_value = (0, 0, 1800, 1100)
        self.panel.proc.poll.return_value = None

    def test_registrations_and_command_selection(self):
        with patch.object(swarm, 'WINDOWS', True), patch.object(swarm, 'Link') as mac:
            self.assertIsInstance(swarm.open_link(), win_wps.WindowsLink)
            mac.assert_not_called()
        with patch.object(win_env, 'registered', return_value=False):
            with self.assertRaisesRegex(RuntimeError, 'KET.Application'):
                win_env.doctor()

    def test_offline_install_never_bootstraps(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(sys, 'platform', 'win32'), \
                patch.object(sys, 'argv', ['install.py', '--offline']), \
                patch.object(win_env, 'bootstrap') as setup, patch.dict('os.environ', {'CODEX_HOME': folder}):
            install.main()
            setup.assert_not_called()
            self.assertTrue((Path(folder) / 'skills/wps-mouse-swarm/scripts/win_overlay.py').is_file())

    def test_platform_and_private_dependencies(self):
        with patch.object(sys, 'platform', 'win32'):
            self.assertEqual(install.platform_name(), 'Windows')
        with patch.object(sys, 'platform', 'darwin'):
            self.assertEqual(install.platform_name(), 'macOS')
        with patch.object(sys, 'platform', 'linux'):
            self.assertRaises(RuntimeError, install.platform_name)
        with tempfile.TemporaryDirectory() as folder:
            with patch.object(sys, 'platform', 'win32'), patch.object(sys, 'argv', [
                    'install.py', '--target', 'dsh', '--with-recording']), \
                    patch.object(win_env, 'bootstrap') as setup, \
                    patch.dict('os.environ', {'DSH_HOME': folder}):
                install.main()
                setup.assert_called_once_with(True)
                self.assertTrue((Path(folder) / 'skills/wps-mouse-swarm/scripts/win_wps.py').is_file())

    def test_complete_demo(self):
        with patch.object(win_wps, 'com_errors', nullcontext), patch.object(swarm, 'WINDOWS', True), \
                patch('time.sleep'):
            self.link.call('prepare')
            swarm.play(self.link, self.panel, Obj(speed=1))
        self.assertEqual(self.link.count, 503)
        self.assertEqual(sum(c.HasFormula for c in self.sheet.cells.values()), 374)
        self.assertEqual(self.window.ScrollRow, 83)
        self.assertEqual(self.window.Zoom, 65)
        self.book.Save.assert_called_once()

    def test_plan_and_chart(self):
        book = Book(self.link.path)
        steps = [{'sheet': 'Sheet1', 'tasks': [
            {'range': 'A1:C1', 'label': '表头', 'values': [['地区', '订单', '总额']],
             'style': {'fill': '#112233', 'bold': True}},
        ]}, {'sheet': 'Sheet1', 'tasks': [
            {'range': 'A2:A4', 'label': '地区', 'values': [['北'], ['东'], ['南']]},
            {'range': 'B2:B4', 'label': '订单', 'values': [[2], [4], [5]]},
            {'range': 'C2:C4', 'label': '总额', 'formula': '=B{row}*10'},
        ]}, {'sheet': 'Sheet1', 'tasks': [
            {'range': 'D3:K14', 'chart': {'type': 'column', 'source': 'A1:C4', 'title': '分组'}},
        ]}]
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / '工作 计划.json'
            path.write_text(json.dumps(dict(steps=steps, source_sha256=book.sha)), encoding='utf-8-sig')
            plan = Plan(book, path)
        with patch.object(win_wps, 'com_errors', nullcontext), patch('time.sleep'):
            self.link.call('init', total=plan.total)
            jobs.play(self.link, self.panel, plan, 1)
        self.assertEqual(self.sheet.Range('A1').Interior.Color, 0x332211)
        self.assertEqual(self.sheet.Range('C4').Formula, '=B4*10')
        chart = self.sheet.ChartObjects().Add.return_value.Chart
        self.assertEqual(chart.ChartType, 51)
        chart.SetSourceData.assert_called_once_with(self.sheet.Range('A1:C4'))
        self.book.Save.assert_called_once()
        self.assertTrue(any(len(item.args[0]) == 3 for item in self.panel.draw.call_args_list))

    def test_scroll_and_dpi(self):
        self.link.step('init', total=1)
        self.link.step('move', row=202, col=51)
        response = self.link.step('batch', ops=[dict(a='AY202', v='=1+1')])
        self.assertEqual(self.sheet.Range('AY202').Value2, "'=1+1")
        jobs.draw(self.panel, response, self.panel.ready(), [0])
        self.panel.draw.assert_called_once_with([[0, 119, 225, 50, 200, 72, 28]])

    def test_protect_source_and_reject_switch(self):
        self.sheet.Range('A1').Value2 = 'existing'
        self.link.step('init', total=2)
        with self.assertRaises(RuntimeError):
            self.link.step('batch', ops=[dict(a='A1', v=5)])
        self.assertEqual(self.sheet.Range('A1').Value2, 'existing')
        with self.assertRaises(RuntimeError):
            self.link.step('finish')
        self.window.Zoom = 90
        with self.assertRaises(RuntimeError):
            self.link.step('batch', ops=[dict(a='B1', v=9)])
        self.window.Zoom = 100
        self.link.app.ActiveWorkbook = Obj(FullName=str(ROOT / 'assets/template.xlsx'))
        with self.assertRaises(RuntimeError):
            self.link.step('batch', ops=[dict(a='B1', v=9)])
        self.book.Save.assert_not_called()


if __name__ == '__main__':
    unittest.main()
