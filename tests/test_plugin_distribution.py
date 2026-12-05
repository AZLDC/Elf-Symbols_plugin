"""Verify the actual loader and release ZIP commands without launching the IME app."""
import ast
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock
import zipfile


ROOT = Path(__file__).resolve().parents[1]


class DistributionTests(unittest.TestCase):
    def test_frozen_loader_scans_beside_exe_not_extraction_directory(self):
        tree = ast.parse((ROOT / 'Elf-Symbols_plugin.pyw').read_text(encoding='utf-8'))
        nodes = [n for n in tree.body if (
            isinstance(n, ast.Assign)
            and any(isinstance(t, ast.Name) and t.id in ('PLUGIN_BASE_DIR', 'MODUEL_DIR')
                    for t in n.targets)
        ) or (isinstance(n, ast.FunctionDef) and n.name == '_load_moduel_plugins')]
        with tempfile.TemporaryDirectory() as temp:
            app_dir = Path(temp) / 'app'
            plugins = app_dir / 'moduel'
            (plugins / 'off').mkdir(parents=True)
            (plugins / '__init__.py').touch()
            (plugins / 'mouseLocator.py').touch()
            (plugins / 'off' / 'disabled.py').touch()
            import_module = Mock()
            fake_sys = SimpleNamespace(frozen=True, executable=str(app_dir / 'app.exe'), path=[])
            namespace = dict(sys=fake_sys, BASE_DIR=str(Path(temp) / '_MEI123'),
                             os=__import__('os'), importlib=SimpleNamespace(import_module=import_module))
            exec(compile(ast.Module(body=nodes, type_ignores=[]), '<loader>', 'exec'), namespace)
            namespace['_load_moduel_plugins']()
            self.assertEqual(Path(namespace['MODUEL_DIR']), plugins)
            self.assertEqual(fake_sys.path[0], str(app_dir))
            import_module.assert_called_once_with('moduel.mouseLocator')

    def test_both_release_zip_commands_include_active_and_disabled_plugins(self):
        commands = [line.split('py -3 -c "', 1)[1][:-1]
                    for line in (ROOT / 'build_release.bat').read_text().splitlines()
                    if line.startswith('py -3 -c "')]
        self.assertEqual(len(commands), 2)
        with tempfile.TemporaryDirectory() as temp:
            base = Path(temp)
            for directory in ('Release', 'dist', 'moduel/off', 'moduel/__pycache__'):
                (base / directory).mkdir(parents=True, exist_ok=True)
            for name in ('dist/Elf-Symbols_plugin.exe', 'Elf-Symbols_plugin.pyw',
                         'Cursors_FIX.py', 'moduel/__init__.py', 'moduel/mouseLocator.py',
                         'moduel/off/disabled.py', 'moduel/__pycache__/stale.py'):
                (base / name).touch()
            (base / 'Elf-Symbols_plugin.spec').write_text('', encoding='utf-8')
            for command in commands:
                subprocess.run([sys.executable, '-B', '-c', command], cwd=temp, check=True)
            for archive in (base / 'Release').glob('*.zip'):
                with zipfile.ZipFile(archive) as z:
                    names = z.namelist()
                    self.assertIn('moduel/mouseLocator.py', names)
                    self.assertIn('moduel/__init__.py', names)
                    self.assertIn('moduel/off/disabled.py', names)
                    self.assertFalse(any('__pycache__' in n for n in names))


if __name__ == '__main__':
    unittest.main()
