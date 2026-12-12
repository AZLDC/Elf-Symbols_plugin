"""Verify the actual loader and release ZIP commands without launching the IME app."""
import ast
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch
import zipfile
from ctypes import wintypes
import ctypes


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
            manager_type = Mock()
            fake_sys = SimpleNamespace(frozen=True, executable=str(app_dir / 'app.exe'), path=[])
            namespace = dict(sys=fake_sys, BASE_DIR=str(Path(temp) / '_MEI123'),
                             os=__import__('os'), _plugin_manager=None)
            exec(compile(ast.Module(body=nodes, type_ignores=[]), '<loader>', 'exec'), namespace)
            with patch.dict(sys.modules, plugin_runtime=SimpleNamespace(PluginManager=manager_type)):
                namespace['_load_moduel_plugins']()
                namespace['_load_moduel_plugins']()
            self.assertEqual(Path(namespace['MODUEL_DIR']), plugins)
            self.assertEqual(fake_sys.path[0], str(app_dir))
            manager_type.assert_called_once_with(str(plugins))
            manager_type.return_value.start.assert_called_once_with()

    def test_original_tray_menu_dispatches_individual_plugins_through_host_manager(self):
        tree = ast.parse((ROOT/'Elf-Symbols_plugin.pyw').read_text(encoding='utf-8'))
        names = {'_ensure_tray_menu', '_destroy_tray_menu', '_show_context_menu'}
        nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in names]
        user32 = Mock()
        user32.CreatePopupMenu.return_value = 100
        user32.TrackPopupMenu.return_value = 2000
        manager = Mock()
        manager.items.return_value = [('mouseLocator', '滑鼠定位', False), ('legacy', '背景插件', True)]
        namespace = dict(user32=user32, wintypes=wintypes, ctypes=ctypes,
                         _tray_menu=None, _plugin_menu_ids={}, _plugin_manager=manager,
                         MF_STRING=0, IDM_SETTINGS=1002, IDM_EXIT=1003,
                         TPM_LEFTALIGN=0, TPM_BOTTOMALIGN=0x20, TPM_RETURNCMD=0x100, WM_COMMAND=0x111)
        exec(compile(ast.Module(body=nodes, type_ignores=[]), '<tray>', 'exec'), namespace)
        namespace['_show_context_menu'](77)
        entries = {c.args[2]: c.args for c in user32.AppendMenuW.call_args_list}
        self.assertEqual(entries[2000], (100, 0, 2000, '插件：滑鼠定位'))
        self.assertEqual(entries[2001], (100, 8, 2001, '插件：背景插件'))
        manager.toggle.assert_called_once_with('mouseLocator')
        user32.PostMessageW.assert_not_called()
        # 下一次仍使用主程式同一入口，重建最新啟停狀態。
        namespace['_show_context_menu'](77)
        user32.DestroyMenu.assert_called_once_with(100)

    def test_both_release_zip_commands_include_active_and_disabled_plugins(self):
        commands = [line.split('py -3 -c "', 1)[1][:-1]
                    for line in (ROOT / 'build_release.bat').read_text().splitlines()
                    if line.startswith('py -3 -c "')]
        self.assertEqual(len(commands), 2)
        with tempfile.TemporaryDirectory() as temp:
            base = Path(temp)
            for directory in ('Release', 'dist', 'moduel/off', 'moduel/__pycache__'):
                (base / directory).mkdir(parents=True, exist_ok=True)
            for name in ('dist/Elf-Symbols_plugin.exe', 'Elf-Symbols_plugin.pyw', 'plugin_runtime.py',
                         'Cursors_FIX.py', 'moduel/__init__.py', 'moduel/mouseLocator.py',
                         'moduel/mouseLocator.plugin.json', 'moduel/off/disabled.py', 'moduel/__pycache__/stale.py'):
                (base / name).touch()
            (base / 'Elf-Symbols_plugin.spec').write_text('', encoding='utf-8')
            for command in commands:
                subprocess.run([sys.executable, '-B', '-c', command], cwd=temp, check=True)
            for archive in (base / 'Release').glob('*.zip'):
                with zipfile.ZipFile(archive) as z:
                    names = z.namelist()
                    self.assertIn('moduel/mouseLocator.py', names)
                    self.assertIn('moduel/mouseLocator.plugin.json', names)
                    if 'Script' in archive.name:
                        self.assertIn('plugin_runtime.py', names)
                    self.assertIn('moduel/__init__.py', names)
                    self.assertIn('moduel/off/disabled.py', names)
                    self.assertFalse(any('__pycache__' in n for n in names))


if __name__ == '__main__':
    unittest.main()
