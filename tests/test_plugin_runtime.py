"""Real-process tests: no desktop input or IME initialization."""
import json
import os
from pathlib import Path
from types import SimpleNamespace
import subprocess
import sys
import tempfile
import time
import unittest
from unittest.mock import patch

import plugin_runtime as runtime


FIXTURE = '''import json, os
from pathlib import Path
VERSION = "one"
STATE = Path(__file__ + ".state")
def record(kind, mode):
    STATE.write_text(json.dumps(dict(version=VERSION, pid=os.getpid(), kind=kind, mode=mode)))
class Controller:
    def set_mode(self, mode): record("mode", mode)
    def stop(self): record("stop", "")
def start_plugin(mode):
    record("start", mode)
    return Controller()
'''


class RuntimeTests(unittest.TestCase):
    def use_right_button_hold(self):
        self.manager.close()
        path = self.root/'one.plugin.json'
        data = json.loads(path.read_text())
        data['hotkeys'] = data['hotkeys'][:1]
        data['hold_mode'] = {'button': 'right', 'mode': 'center'}
        path.write_text(json.dumps(data))
        self.manager = runtime.PluginManager(self.root, listen_keyboard=False)
        self.manager.start()
        self.addCleanup(self.manager.close)

    def test_right_button_temporarily_centers_only_an_active_worker(self):
        with patch.object(runtime, '_right_button_down', return_value=True, create=True) as button:
            self.use_right_button_hold()
            time.sleep(.2)
            self.assertFalse(self.manager.is_running('one'))
            button.assert_not_called()
            button.return_value = False
            self.manager.toggle('one', 'follow')
            self.wait(lambda: self.manager.is_running('one'))
            pid = self.manager.pid('one')
            button.return_value = True
            self.wait(lambda: self.state().get('mode') == 'center')
            self.assertEqual(self.manager.get_mode('one'), 'follow')
            self.assertEqual(self.manager.pid('one'), pid)
            button.return_value = False
            self.wait(lambda: self.state().get('mode') == 'follow')
            self.assertEqual(self.manager.pid('one'), pid)
            button.return_value = True
            self.wait(lambda: self.state().get('mode') == 'center')
            self.manager.toggle('one', 'follow')  # 按住右鍵時Ctrl仍直接關閉
            self.wait(lambda: 'one' not in self.manager._workers)
            calls = button.call_count
            time.sleep(.2)
            self.assertFalse(self.manager.is_running('one'))
            self.assertEqual(button.call_count, calls)

    def test_removed_alt_shortcut_does_not_enable_or_change_modes(self):
        self.use_right_button_hold()
        for kind, name, code in (('down', 'scroll lock', 70), ('up', 'scroll lock', 70),
                                 ('down', 'scroll lock', 70), ('up', 'scroll lock', 70),
                                 ('down', 'alt', 56), ('up', 'alt', 56)):
            self.manager._on_key(SimpleNamespace(name=name, event_type=kind, scan_code=code))
        self.assertTrue(self.manager._commands.empty())
        self.assertEqual(self.manager.get_mode('one'), 'follow')
        self.assertFalse(self.manager.is_running('one'))

    def test_removing_old_center_binding_resets_selection_without_hiding(self):
        self.manager.toggle('one', 'center')
        self.wait(lambda: self.manager.get_mode('one') == 'center')
        self.manager.toggle('one', 'center')
        self.wait(lambda: self.manager.is_running('one'))
        pid = self.manager.pid('one')
        path = self.root/'one.plugin.json'
        data = json.loads(path.read_text())
        data['hotkeys'] = data['hotkeys'][:1]
        data['hold_mode'] = {'button': 'right', 'mode': 'center'}
        with patch.object(runtime, '_right_button_down', return_value=False):
            path.write_text(json.dumps(data))
            self.manager.refresh()
            self.wait(lambda: self.manager.get_mode('one') == 'follow'
                      and self.state().get('mode') == 'follow')
            self.assertEqual(self.manager.pid('one'), pid)
            self.manager.toggle('one', 'follow')
            self.wait(lambda: 'one' not in self.manager._workers)

    def test_removing_hold_setting_restores_active_worker_to_follow(self):
        with patch.object(runtime, '_right_button_down', return_value=True) as button:
            self.use_right_button_hold()
            self.manager.toggle('one', 'follow')
            self.wait(lambda: self.state().get('mode') == 'center')
            pid = self.manager.pid('one')
            path = self.root/'one.plugin.json'
            data = json.loads(path.read_text())
            data.pop('hold_mode')
            path.write_text(json.dumps(data))
            self.manager.refresh()
            self.wait(lambda: self.manager._specs['one']['hold_mode'] is None)
            button.return_value = False
            self.wait(lambda: self.state().get('mode') == 'follow')
            self.assertEqual(self.manager.pid('one'), pid)

    @staticmethod
    def cleanup_process(process):
        if process.poll() is None:
            process.kill()
        process.wait(timeout=5)
        for stream in (process.stdin, process.stdout):
            if stream:
                stream.close()

    def setUp(self):
        logger = patch.object(runtime, '_log')
        logger.start()
        self.addCleanup(logger.stop)
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.make_plugin('one')
        self.manager = runtime.PluginManager(self.root, listen_keyboard=False)
        self.manager.start()
        self.addCleanup(self.manager.close)

    def make_plugin(self, name):
        (self.root / (name+'.py')).write_text(FIXTURE, encoding='utf-8')
        (self.root / (name+'.plugin.json')).write_text(json.dumps({
            'name': name, 'managed': True, 'auto_start': False, 'default_mode': 'follow',
            'hotkeys': [
                {'keys': ['scroll lock', 'scroll lock', 'ctrl'], 'mode': 'follow'},
                {'keys': ['scroll lock', 'scroll lock', 'alt'], 'mode': 'center'},
            ],
        }), encoding='utf-8')

    def wait(self, predicate):
        deadline = time.monotonic()+8
        while time.monotonic() < deadline:
            if predicate():
                return
            time.sleep(.01)
        self.fail('Plugin lifecycle timed out: '+str(self.manager.last_error('one')))

    def state(self, name='one'):
        try:
            return json.loads((self.root / (name+'.py.state')).read_text())
        except (OSError, ValueError):
            return {}

    def test_close_releases_process_and_pipes_and_reopen_loads_same_mtime_new_source(self):
        self.manager.toggle('one', 'follow')
        self.wait(lambda: self.manager.is_running('one'))
        old_pid = self.manager.pid('one')
        worker = self.manager._workers['one']
        self.assertNotEqual(old_pid, os.getpid())
        self.manager.toggle('one', 'follow')
        self.wait(lambda: 'one' not in self.manager._workers)
        self.assertIsNotNone(worker.process.poll())
        self.assertFalse(worker.reader.is_alive())
        self.assertTrue(worker.process.stdin.closed)
        self.assertTrue(worker.process.stdout.closed)
        self.assertEqual(self.state()['kind'], 'stop')
        path = self.root / 'one.py'
        stamp = path.stat()
        path.write_text(FIXTURE.replace('VERSION = "one"', 'VERSION = "two"'), encoding='utf-8')
        os.utime(path, ns=(stamp.st_atime_ns, stamp.st_mtime_ns))
        self.manager.toggle('one', 'follow')
        self.wait(lambda: self.manager.is_running('one'))
        self.assertNotEqual(self.manager.pid('one'), old_pid)
        self.assertEqual(self.state()['version'], 'two')

    def test_mode_switch_keeps_active_process_and_hidden_switch_does_not_launch(self):
        self.manager.toggle('one', 'center')
        self.wait(lambda: self.manager.get_mode('one') == 'center')
        self.assertFalse(self.manager.is_running('one'))
        self.manager.toggle('one', 'center')
        self.wait(lambda: self.manager.is_running('one'))
        pid = self.manager.pid('one')
        self.assertEqual(self.state()['mode'], 'center')
        self.manager.toggle('one', 'follow')
        self.wait(lambda: self.state().get('mode') == 'follow')
        self.assertEqual(self.manager.pid('one'), pid)
        self.manager.toggle('one', 'follow')
        self.wait(lambda: 'one' not in self.manager._workers)

    def test_two_plugins_have_independent_processes(self):
        self.make_plugin('two')
        self.manager.refresh()
        self.wait(lambda: any(name == 'two' for name, _, _ in self.manager.items()))
        self.manager.toggle('one')
        self.manager.toggle('two')
        self.wait(lambda: self.manager.is_running('one') and self.manager.is_running('two'))
        other_pid = self.manager.pid('two')
        self.assertNotEqual(self.manager.pid('one'), other_pid)
        self.manager.toggle('one')
        self.wait(lambda: 'one' not in self.manager._workers)
        self.assertEqual(self.manager.pid('two'), other_pid)

    def test_manager_close_releases_every_active_worker(self):
        self.make_plugin('two')
        self.manager.refresh()
        self.wait(lambda: any(name == 'two' for name, _, _ in self.manager.items()))
        self.manager.toggle('one')
        self.manager.toggle('two')
        self.wait(lambda: self.manager.is_running('one') and self.manager.is_running('two'))
        workers = list(self.manager._workers.values())
        self.manager.close()
        self.assertEqual(self.manager._workers, {})
        self.assertFalse(self.manager._thread.is_alive())
        self.assertTrue(all(w.process.poll() is not None and not w.reader.is_alive() for w in workers))

    def test_rapid_commands_finish_closed_without_duplicate_process(self):
        for _ in range(4):
            self.manager.toggle('one', 'follow')
        self.wait(lambda: self.state().get('kind') == 'stop' and 'one' not in self.manager._workers)
        self.assertFalse(self.manager.is_running('one'))

    def test_bad_updated_source_does_not_reuse_old_version(self):
        (self.root / 'one.py').write_text('not valid python :', encoding='utf-8')
        self.manager.toggle('one')
        self.wait(lambda: bool(self.manager.last_error('one')))
        self.assertFalse(self.manager.is_running('one'))
        self.assertIsNone(self.manager.pid('one'))
        (self.root / 'one.py').write_text(FIXTURE, encoding='utf-8')
        self.manager.toggle('one')
        self.wait(lambda: self.manager.is_running('one'))
        self.assertEqual(self.state()['kind'], 'start')

    def test_legacy_plugin_runs_independently_and_closes_without_stop_contract(self):
        (self.root / 'legacy.py').write_text('import time\nwhile True: time.sleep(.1)\n')
        self.manager.refresh()
        self.wait(lambda: self.manager.is_running('legacy'))
        worker = self.manager._workers['legacy']
        self.manager.toggle('legacy')
        self.wait(lambda: 'legacy' not in self.manager._workers)
        self.assertIsNotNone(worker.process.poll())
        self.assertFalse(worker.reader.is_alive())
        self.manager.refresh()
        time.sleep(1.1)
        self.assertFalse(self.manager.is_running('legacy'))  # auto_start只觸發首次發現

    def test_host_shortcuts_remain_available_after_worker_is_closed(self):
        def sequence(suffix, code):
            for kind, name, scan in (('down', 'scroll lock', 70), ('up', 'scroll lock', 70),
                                     ('down', 'scroll lock', 70), ('up', 'scroll lock', 70),
                                     ('down', suffix, code), ('up', suffix, code)):
                self.manager._on_key(SimpleNamespace(name=name, event_type=kind, scan_code=scan))
        sequence('ctrl', 29)
        self.wait(lambda: self.manager.is_running('one'))
        pid = self.manager.pid('one')
        sequence('ctrl', 29)
        self.wait(lambda: 'one' not in self.manager._workers)
        sequence('ctrl', 29)
        self.wait(lambda: self.manager.is_running('one'))
        self.assertNotEqual(self.manager.pid('one'), pid)

    def test_legacy_external_child_does_not_hold_worker_output_pipe_open(self):
        import ctypes
        from ctypes import wintypes as wt
        path = self.root/'spawner.py'
        path.write_text(
            'import subprocess,sys,time\nfrom pathlib import Path\n'
            'child=subprocess.Popen([sys.executable,"-c","import time; time.sleep(60)"],'
            'close_fds=False,creationflags=subprocess.CREATE_NO_WINDOW)\n'
            'Path(__file__+".childpid").write_text(str(child.pid))\n'
            'while True: time.sleep(.1)\n')
        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.OpenProcess.argtypes, kernel.OpenProcess.restype = [wt.DWORD, wt.BOOL, wt.DWORD], wt.HANDLE
        kernel.WaitForSingleObject.argtypes = [wt.HANDLE, wt.DWORD]
        kernel.TerminateProcess.argtypes = [wt.HANDLE, wt.UINT]
        kernel.CloseHandle.argtypes = [wt.HANDLE]
        def track(pid):
            handle = kernel.OpenProcess(0x100001, False, pid)
            self.assertTrue(handle)
            def cleanup():
                if kernel.WaitForSingleObject(handle, 0) == 258:
                    kernel.TerminateProcess(handle, 0)
                    kernel.WaitForSingleObject(handle, 3000)
                kernel.CloseHandle(handle)
            self.addCleanup(cleanup)
            return handle
        pid_file = Path(str(path)+'.childpid')
        self.manager.refresh()
        self.wait(lambda: self.manager.is_running('spawner') and pid_file.exists())
        first_child_pid = int(pid_file.read_text())
        child_handle = track(first_child_pid)
        worker = self.manager._workers['spawner']
        self.manager.toggle('spawner')
        self.wait(lambda: 'spawner' not in self.manager._workers)
        self.assertFalse(worker.reader.is_alive())
        self.assertTrue(worker.process.stdout.closed)
        self.assertEqual(kernel.WaitForSingleObject(child_handle, 0), 258)  # 外部程式仍活著
        path.write_text(path.read_text().replace('close_fds=False,creationflags',
                                                'stdout=sys.stdout,close_fds=False,creationflags'))
        self.manager.toggle('spawner')
        self.wait(lambda: self.manager.is_running('spawner') and int(pid_file.read_text()) != first_child_pid)
        second_child = track(int(pid_file.read_text()))
        self.manager.toggle('spawner')
        self.wait(lambda: 'spawner' not in self.manager._workers)
        self.assertEqual(kernel.WaitForSingleObject(second_child, 0), 258)

    def test_stalled_stop_still_releases_worker(self):
        (self.root/'one.py').write_text(FIXTURE.replace(
            'def stop(self): record("stop", "")',
            'def stop(self):\n        record("stop", "")\n        import time\n        time.sleep(30)'), encoding='utf-8')
        self.manager.toggle('one')
        self.wait(lambda: self.manager.is_running('one'))
        worker = self.manager._workers['one']
        self.manager.toggle('one')
        self.wait(lambda: 'one' not in self.manager._workers)
        self.assertIsNotNone(worker.process.poll())
        self.assertFalse(worker.reader.is_alive())

    def test_stalled_start_is_cleaned_and_reports_timeout(self):
        (self.root/'one.py').write_text('import time\nwhile True: time.sleep(1)\n')
        with patch.object(runtime, 'START_TIMEOUT', .2):
            self.manager.toggle('one')
            self.wait(lambda: bool(self.manager.last_error('one')))
        self.assertIn('逾時', self.manager.last_error('one'))
        self.assertFalse(self.manager.is_running('one'))

    def test_pythonw_reconstructs_missing_standard_streams(self):
        pythonw = Path(sys.executable).with_name('pythonw.exe')
        if not pythonw.exists():
            self.skipTest('pythonw not installed')
        script = ('import sys; from plugin_runtime import worker_main; '
                  'sys.stdin=sys.stdout=sys.stderr=None; '
                  'worker_main(sys.argv[1],"follow",True)')
        process = subprocess.Popen([str(pythonw), '-B', '-c', script, str(self.root/'one.py')],
                                   stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                   text=True, encoding='utf-8', close_fds=True)
        self.addCleanup(self.cleanup_process, process)
        output, _ = process.communicate('', timeout=8)
        self.assertEqual(process.returncode, 0, output)
        self.assertIn('@ELF_PLUGIN@', output)
        self.assertEqual(self.state()['kind'], 'stop')

    def test_forced_parent_exit_stops_legacy_top_level_loop(self):
        import ctypes
        from ctypes import wintypes as wt
        path = self.root/'stubborn.py'
        path.write_text('import time\nwhile True: time.sleep(.1)\n')
        pid_file = self.root/'child.pid'
        script = ('import sys,time,subprocess; from pathlib import Path; '
                  'from plugin_runtime import worker_command; '
                  'p=subprocess.Popen(worker_command(sys.argv[1],"default",False),'
                  'stdin=subprocess.PIPE,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,close_fds=True); '
                  'Path(sys.argv[2]).write_text(str(p.pid)); time.sleep(60)')
        parent = subprocess.Popen([sys.executable, '-B', '-c', script, str(path), str(pid_file)],
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True)
        self.addCleanup(self.cleanup_process, parent)
        self.wait(pid_file.exists)
        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.OpenProcess.argtypes, kernel.OpenProcess.restype = [wt.DWORD, wt.BOOL, wt.DWORD], wt.HANDLE
        kernel.WaitForSingleObject.argtypes = [wt.HANDLE, wt.DWORD]
        kernel.TerminateProcess.argtypes = [wt.HANDLE, wt.UINT]
        kernel.CloseHandle.argtypes = [wt.HANDLE]
        handle = kernel.OpenProcess(0x100001, False, int(pid_file.read_text()))
        self.assertTrue(handle)
        def cleanup():
            if kernel.WaitForSingleObject(handle, 0) == 258:
                kernel.TerminateProcess(handle, 0)
                kernel.WaitForSingleObject(handle, 3000)
            kernel.CloseHandle(handle)
        self.addCleanup(cleanup)
        parent.kill()
        parent.wait(timeout=3)
        self.assertEqual(kernel.WaitForSingleObject(handle, 8000), 0)

    def test_worker_stops_when_parent_pipe_closes(self):
        process = subprocess.Popen(runtime.worker_command(self.root/'one.py', 'follow', True),
                                   stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                   text=True, encoding='utf-8')
        self.addCleanup(self.cleanup_process, process)
        output, _ = process.communicate('', timeout=8)
        self.assertEqual(process.returncode, 0, output)
        self.assertEqual(self.state()['kind'], 'stop')

    def test_app_worker_entry_skips_main_app_and_single_instance(self):
        app = Path(__file__).resolve().parents[1] / 'Elf-Symbols_plugin.pyw'
        process = subprocess.Popen([sys.executable, str(app), '--plugin-worker',
                                    str(self.root/'one.py'), 'center', 'managed'],
                                   stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                   text=True, encoding='utf-8')
        self.addCleanup(self.cleanup_process, process)
        output, _ = process.communicate('', timeout=8)
        self.assertEqual(process.returncode, 0, output)
        self.assertIn('@ELF_PLUGIN@', output)
        self.assertEqual(self.state()['kind'], 'stop')


class ShortcutTests(unittest.TestCase):
    def test_right_button_uses_only_current_down_bit(self):
        with patch.object(runtime, '_mouse_button_api', side_effect=[0, 1, -32768, -32767]) as api:
            self.assertFalse(runtime._right_button_down())
            self.assertFalse(runtime._right_button_down())
            self.assertTrue(runtime._right_button_down())
            self.assertTrue(runtime._right_button_down())
            self.assertTrue(all(call.args == (0x02,) for call in api.call_args_list))

    def test_named_shortcuts_timeout_and_autorepeat(self):
        sequence = runtime.ShortcutSequence([
            {'keys': ['scroll lock', 'scroll lock', 'ctrl'], 'mode': 'follow'},
            {'keys': ['scroll lock', 'scroll lock', 'alt'], 'mode': 'center'},
        ])
        def key(name, when, kind='down'):
            return sequence.feed(name, kind, name, when)
        for suffix, mode, start in (('left ctrl', 'follow', 0), ('right alt', 'center', 1)):
            for when in (start, start+.1):
                key('scroll lock', when)
                key('scroll lock', when+.01, 'up')
            self.assertEqual(key(suffix, start+.2), mode)
            self.assertFalse(key(suffix, start+.21))
            key(suffix, start+.22, 'up')
        key('scroll lock', 2)
        key('scroll lock', 2.1)  # 長按不是第二次
        self.assertFalse(key('ctrl', 2.2))


if __name__ == '__main__':
    unittest.main()
