"""Offline installation checks. No running WPS, Codex or DSH session required."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
BUNDLE = Path('skills/wps-mouse-swarm')


class InstallTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.home = Path(temp.name).resolve()
        self.env = dict(os.environ, HOME=str(self.home), USERPROFILE=str(self.home),
                        LOCALAPPDATA=str(self.home / 'Local'), PYTHONUTF8='1')
        for key in ('CODEX_HOME', 'DSH_HOME'):
            self.env.pop(key, None)

    def install(self, *args, ok=True):
        result = subprocess.run([sys.executable, '-B', ROOT / 'scripts/install.py', '--offline', *args],
                                env=self.env, cwd=self.home, capture_output=True, text=True)
        self.assertEqual(result.returncode == 0, ok, result.stdout + result.stderr)
        return result.stdout

    def test_both_default_locations(self):
        self.assertIn('/wps-mouse-swarm ', self.install('--target', 'dsh'))
        self.assertFalse((self.home / '.codex').exists())
        self.assertIn('$wps-mouse-swarm ', self.install())
        for host in ('.dsh', '.codex'):
            dst = self.home / host / BUNDLE
            for item in ('SKILL.md', 'scripts/swarm.py', 'references/plan.md',
                         'assets/addin/main.js', 'scripts/Swarm.swift', 'scripts/win_wps.py',
                         'scripts/win_overlay.py', 'scripts/win_env.py'):
                self.assertEqual((dst / item).read_bytes(), (ROOT / item).read_bytes())
            for item in ('tests', 'docs', '.git'):
                self.assertFalse((dst / item).exists())
        self.assertFalse((self.home / 'Library').exists())

    def test_custom_homes_and_reinstall(self):
        for host in ('codex', 'dsh'):
            base = self.home / ('自定义 目录 ' + host)
            base.mkdir()
            self.env[host.upper() + '_HOME'] = str(base)
            config = base / 'config.toml'
            config.write_text('# keep')
            self.install('--target', host)
            skill = base / BUNDLE / 'SKILL.md'
            before = skill.stat().st_ino
            self.install('--target', host)
            self.assertEqual(before, skill.stat().st_ino)
            self.assertEqual(config.read_text(), '# keep')
            self.assertFalse((self.home / ('.' + host)).exists())
            self.assertFalse((base / 'backups').exists())

    def test_dsh_project_only(self):
        base = self.home / 'DSH 用户'
        self.env['DSH_HOME'] = str(base)
        project = self.home / '项目 目录'
        self.install('--target', 'dsh', '--project', project, ok=False)
        self.assertFalse(project.exists())
        project.mkdir()
        self.install('--project', project, ok=False)
        self.install('--target', 'dsh', '--project', project)
        self.assertTrue((project / '.dsh' / BUNDLE / 'SKILL.md').is_file())
        self.assertFalse(base.exists())
        self.assertFalse((self.home / '.codex').exists())

    def test_keep_local_changes(self):
        self.install('--target', 'dsh')
        skill = self.home / '.dsh' / BUNDLE / 'SKILL.md'
        skill.write_text('edited')
        self.install('--target', 'dsh', ok=False)
        self.assertEqual(skill.read_text(), 'edited')

    def test_no_redirect_through_project_symlinks(self):
        outside = self.home / 'other'
        outside.mkdir()
        for relative in ('.dsh', '.dsh/skills', '.dsh/skills/wps-mouse-swarm'):
            with self.subTest(relative=relative):
                link = self.home / 'project' / relative
                link.parent.mkdir(parents=True, exist_ok=True)
                try:
                    link.symlink_to(outside, target_is_directory=True)
                except OSError as exc:
                    if getattr(exc, 'winerror', None) != 1314:
                        raise
                    self.skipTest('This Windows user cannot create symbolic links.')
                self.install('--target', 'dsh', '--project', self.home / 'project', ok=False)
                self.assertEqual(list(outside.iterdir()), [])
                link.unlink()


if __name__ == '__main__':
    unittest.main()
