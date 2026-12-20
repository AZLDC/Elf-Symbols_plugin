"""主程式的插件調度器。每次啟用讀取新程序，關閉時回收整個程序。

所有快捷鍵與托盤控制歸主程式；worker不建立托盤或自己的管理入口。
"""
import json
import os
from pathlib import Path
import queue
import runpy
import subprocess
import sys
import threading
import time
import traceback

PROTOCOL = '@ELF_PLUGIN@'
START_TIMEOUT = 5
STOP_TIMEOUT = 4
HOLD_POLL_INTERVAL = .08
_mouse_button_api = None


def _right_button_down():
    """只讀實體右鍵的按住狀態，不安裝或攔截滑鼠hook。"""
    global _mouse_button_api
    if _mouse_button_api is None:
        import ctypes
        api = ctypes.WinDLL('user32', use_last_error=True).GetAsyncKeyState
        api.argtypes, api.restype = [ctypes.c_int], ctypes.c_short
        _mouse_button_api = api
    return bool(_mouse_button_api(0x02) & 0x8000)


def _log(message):
    if sys.stderr is not None:
        try:
            print(message, file=sys.stderr, flush=True)
        except (OSError, ValueError):
            pass


def _canonical(name):
    name = (name or '').lower()
    if name in ('left ctrl', 'right ctrl', 'control'):
        return 'ctrl'
    if name in ('left alt', 'right alt'):
        return 'alt'
    return name


class ShortcutSequence:
    def __init__(self, shortcuts, timeout=.5):
        self.actions = {tuple(_canonical(k) for k in s['keys']): s['mode'] for s in shortcuts}
        self.prefixes = {keys[:n] for keys in self.actions for n in range(1, len(keys)+1)}
        self.timeout = timeout
        self.pressed = set()
        self.recent = []

    def feed(self, name, event_type, scan_code, now):
        key = (scan_code, (name or '').lower())
        if event_type == 'up':
            self.pressed.discard(key)
            return False
        if event_type != 'down' or key in self.pressed:
            return False
        self.pressed.add(key)
        self.recent = [(k, t) for k, t in self.recent if now-t <= self.timeout]
        self.recent.append((_canonical(name), now))
        while self.recent and tuple(k for k, _ in self.recent) not in self.prefixes:
            self.recent.pop(0)
        mode = self.actions.get(tuple(k for k, _ in self.recent))
        if mode is not None:
            self.recent.clear()
            return mode
        return False


def worker_command(path, mode, managed):
    args = ['--plugin-worker', str(Path(path).resolve()), mode,
            'managed' if managed else 'legacy']
    if getattr(sys, 'frozen', False):
        return [sys.executable, *args]
    return [sys.executable, '-B', str(Path(__file__).resolve()), *args]


class _Worker:
    def __init__(self, spec, mode):
        env = os.environ.copy()
        env['PYTHONIOENCODING'] = 'utf-8'
        env['PYTHONDONTWRITEBYTECODE'] = '1'
        self.events = queue.Queue()
        self.error = None
        self.process = subprocess.Popen(
            worker_command(spec['path'], mode, spec['managed']),
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding='utf-8', errors='replace', bufsize=1,
            close_fds=True, env=env,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
        )
        self.reader = threading.Thread(target=self._read, name='PluginOutput', daemon=True)
        self.reader.start()
        deadline = time.monotonic()+START_TIMEOUT
        try:
            while True:
                event = self.events.get(timeout=max(.001, deadline-time.monotonic()))
                if event['event'] == 'ready':
                    if self.process.poll() is not None:
                        raise RuntimeError('插件在啟動時已結束')
                    return
                raise RuntimeError(event.get('message', '插件未完成啟動就已結束'))
        except queue.Empty as exc:
            self.close()
            raise RuntimeError('插件啟動逾時') from exc
        except Exception:
            self.close()
            raise

    def _read(self):
        try:
            for line in self.process.stdout:
                index = line.find(PROTOCOL)
                if index >= 0:
                    try:
                        event = json.loads(line[index+len(PROTOCOL):])
                        if event.get('event') == 'error':
                            self.error = event.get('message', '插件執行失敗')
                        self.events.put(event)
                    except ValueError:
                        _log(line.rstrip())
                elif line.strip():
                    _log(line.rstrip())
        finally:
            self.events.put({'event': 'exit'})

    def send_mode(self, mode):
        self.process.stdin.write(json.dumps({'command': 'mode', 'mode': mode})+'\n')
        self.process.stdin.flush()

    def close(self):
        stream = self.process.stdin
        if not stream.closed:
            try:
                if self.process.poll() is None:
                    stream.write('{"command":"stop"}\n')
                    stream.flush()
            except (OSError, ValueError):
                pass
            finally:
                try:
                    stream.close()
                except OSError:
                    pass
        try:
            self.process.wait(timeout=STOP_TIMEOUT)
        except subprocess.TimeoutExpired:
            self.process.kill()
            self.process.wait(timeout=2)
        self.reader.join(timeout=2)
        if self.reader.is_alive():
            raise RuntimeError('插件已結束，但輸出管線尚未釋放')
        self.process.stdout.close()


def _read_spec(path):
    descriptor = path.with_suffix('.plugin.json')
    data = json.loads(descriptor.read_text(encoding='utf-8')) if descriptor.exists() else {}
    hold = data.get('hold_mode')
    if hold is not None and (not isinstance(hold, dict) or hold.get('button') != 'right'
                             or not isinstance(hold.get('mode'), str) or not hold['mode']
                             or not data.get('managed', False)):
        raise ValueError('hold_mode需要managed插件、right按鈕與有效mode')
    return dict(path=path, name=str(data.get('name', path.stem)),
                managed=bool(data.get('managed', False)),
                auto_start=bool(data.get('auto_start', not descriptor.exists())),
                default_mode=str(data.get('default_mode', 'default')),
                hotkeys=data.get('hotkeys', []), timeout=float(data.get('sequence_timeout', .5)),
                hold_mode=hold)


class PluginManager:
    def __init__(self, directory, listen_keyboard=True, only=None):
        self.directory = Path(directory).resolve()
        self.listen_keyboard = listen_keyboard
        self.only = only
        self._specs, self._sequences, self._modes, self._workers, self._errors = {}, {}, {}, {}, {}
        self._seen = set()
        self._lock = threading.RLock()
        self._commands = queue.Queue()
        self._closed = threading.Event()
        self._thread = None
        self._hook = None
        self._applied_modes = {}
        self._last_hold_poll = 0.0

    def start(self):
        if self._thread is not None:
            return
        self._scan()
        if self.listen_keyboard:
            import keyboard
            self._hook = keyboard.hook(self._on_key, suppress=False)
        self._thread = threading.Thread(target=self._serve, name='PluginManager', daemon=True)
        self._thread.start()

    def refresh(self):
        self._commands.put(('refresh', None, None))

    def toggle(self, name, mode=None):
        if not self._closed.is_set():
            self._commands.put(('toggle', name, mode))

    def is_running(self, name):
        with self._lock:
            worker = self._workers.get(name)
            return worker is not None and worker.process.poll() is None

    def pid(self, name):
        with self._lock:
            worker = self._workers.get(name)
            return worker.process.pid if worker and worker.process.poll() is None else None

    def get_mode(self, name):
        with self._lock:
            return self._modes.get(name)

    def last_error(self, name):
        with self._lock:
            return self._errors.get(name)

    def items(self):
        with self._lock:
            return [(name, spec['name'], self.is_running(name))
                    for name, spec in sorted(self._specs.items())]

    def _on_key(self, event):
        with self._lock:
            for name, sequence in self._sequences.items():
                mode = sequence.feed(event.name, event.event_type, event.scan_code, time.monotonic())
                if mode:
                    self.toggle(name, mode)

    def _scan(self):
        paths = {p.stem: p for p in self.directory.glob('*.py')
                 if not p.stem.startswith('_') and (self.only is None or p.stem in self.only)}
        for name, path in paths.items():
            try:
                spec = _read_spec(path)
                with self._lock:
                    old = self._specs.get(name)
                    if old is None or (old['hotkeys'], old['timeout']) != (spec['hotkeys'], spec['timeout']):
                        self._sequences[name] = ShortcutSequence(spec['hotkeys'], spec['timeout'])
                    self._specs[name] = spec
                    allowed_modes = {spec['default_mode'], *(h['mode'] for h in spec['hotkeys'])}
                    previous = self._modes.get(name, spec['default_mode'])
                    self._modes[name] = previous if previous in allowed_modes else spec['default_mode']
                    first_seen = name not in self._seen
                    self._seen.add(name)
                if first_seen and spec['auto_start']:
                    self._commands.put(('enable', name, None))
                restore = (previous != self._modes[name] or not spec['hold_mode'])
                if (restore and self.is_running(name)
                        and self._applied_modes.get(name) != self._modes[name]):
                    self._workers[name].send_mode(self._modes[name])
                    self._applied_modes[name] = self._modes[name]
            except Exception as exc:
                _log('插件描述讀取失敗 {}: {}'.format(name, exc))
        with self._lock:
            removed = set(self._specs)-set(paths)
        for name in removed:
            self._stop(name)
            with self._lock:
                self._specs.pop(name, None)
                self._sequences.pop(name, None)

    def _stop(self, name):
        with self._lock:
            worker = self._workers.get(name)
        if worker:
            worker.close()
            with self._lock:
                self._workers.pop(name, None)
                self._applied_modes.pop(name, None)

    def _handle(self, action, name, mode):
        with self._lock:
            spec = self._specs.get(name)
            if spec is None:
                return
            current = self._modes[name]
        if mode is not None and mode != current:
            if self.is_running(name):
                try:
                    self._workers[name].send_mode(mode)
                    self._applied_modes[name] = mode
                except (OSError, ValueError):
                    self._stop(name)
                    raise
            with self._lock:
                self._modes[name] = mode
            return
        if self.is_running(name):
            if action == 'toggle':
                self._stop(name)
            return
        self._stop(name)  # 清理已退出程序的pipe與讀取緒，再建立新版。
        spec = _read_spec(spec['path'])
        with self._lock:
            self._errors.pop(name, None)
        worker = _Worker(spec, current)
        with self._lock:
            self._workers[name] = worker
            self._applied_modes[name] = current
        self._last_hold_poll = 0.0

    def _hold_targets(self):
        with self._lock:
            return [(name, worker, self._specs[name]['hold_mode'])
                    for name, worker in self._workers.items()
                    if name in self._specs and self._specs[name]['hold_mode']
                    and worker.process.poll() is None]

    def _sync_hold_modes(self):
        targets = self._hold_targets()
        now = time.monotonic()
        if not targets or now-self._last_hold_poll < HOLD_POLL_INTERVAL:
            return
        self._last_hold_poll = now
        down = _right_button_down()
        for name, worker, hold in targets:
            desired = hold['mode'] if down else self._modes[name]
            if desired == self._applied_modes.get(name):
                continue
            try:
                worker.send_mode(desired)
                self._applied_modes[name] = desired
            except (OSError, ValueError) as exc:
                self._errors[name] = str(exc)
                self._stop(name)

    def _serve(self):
        next_scan = time.monotonic()+1
        try:
            while not self._closed.is_set():
                name = None
                try:
                    try:
                        interval = HOLD_POLL_INTERVAL if self._hold_targets() else 1
                        command = self._commands.get(timeout=min(interval, max(.001, next_scan-time.monotonic())))
                    except queue.Empty:
                        command = ('pulse', None, None)
                    if command is None or self._closed.is_set():
                        break
                    action, name, mode = command
                    if action == 'refresh' or time.monotonic() >= next_scan:
                        self._scan()
                        with self._lock:
                            dead = [n for n, w in self._workers.items() if w.process.poll() is not None]
                        for dead_name in dead:
                            worker = self._workers[dead_name]
                            if worker.error:
                                with self._lock:
                                    self._errors[dead_name] = worker.error
                                _log(worker.error)
                            self._stop(dead_name)
                        next_scan = time.monotonic()+1
                    if action not in ('refresh', 'pulse'):
                        self._handle(action, name, mode)
                    self._sync_hold_modes()
                except Exception as exc:
                    with self._lock:
                        self._errors[name] = str(exc)
                    _log('插件操作失敗 {}: {}'.format(name, exc))
        finally:
            for name in list(self._workers):
                try:
                    self._stop(name)
                except Exception:
                    _log(traceback.format_exc())

    def close(self):
        self._closed.set()
        if self._hook is not None:
            import keyboard
            keyboard.unhook(self._hook)
            self._hook = None
        self._commands.put(None)
        if self._thread and self._thread is not threading.current_thread():
            self._thread.join(timeout=(STOP_TIMEOUT+3)*(len(self._workers)+1)+START_TIMEOUT)
            if self._thread.is_alive() or self._workers:
                raise RuntimeError('插件管理器尚未完成關閉')


def _open_standard_handle(number, mode):
    """pythonw/windowed exe 的 sys streams 可能為None，從繼承的pipe handle重建。"""
    import ctypes
    from ctypes import wintypes as wt
    import msvcrt
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.GetCurrentProcess.restype = wt.HANDLE
    kernel.GetStdHandle.restype, kernel.GetStdHandle.argtypes = wt.HANDLE, [wt.DWORD]
    kernel.DuplicateHandle.restype = wt.BOOL
    kernel.DuplicateHandle.argtypes = [wt.HANDLE, wt.HANDLE, wt.HANDLE,
                                      ctypes.POINTER(wt.HANDLE), wt.DWORD, wt.BOOL, wt.DWORD]
    process = kernel.GetCurrentProcess()
    handle = kernel.GetStdHandle(number)
    duplicate = wt.HANDLE()
    if not kernel.DuplicateHandle(process, handle, process, ctypes.byref(duplicate), 0, False, 2):
        raise ctypes.WinError(ctypes.get_last_error())
    flags = (os.O_RDONLY if mode == 'r' else os.O_WRONLY) | os.O_BINARY
    fd = msvcrt.open_osfhandle(duplicate.value, flags)
    return os.fdopen(fd, mode, encoding='utf-8', buffering=1)


class _WorkerOutput:
    """print保留診斷輸出；子程序取得fileno時只能取得NUL，不繼承調度管線。"""
    encoding = 'utf-8'
    errors = 'replace'

    def __init__(self, protocol, lock, null_output, keepalive):
        self.protocol, self.lock = protocol, lock
        self.null_output, self.keepalive = null_output, keepalive

    def write(self, text):
        with self.lock:
            if not self.protocol.closed:
                self.protocol.write(text)
                self.protocol.flush()
        return len(text)

    def flush(self):
        with self.lock:
            if not self.protocol.closed:
                self.protocol.flush()

    def fileno(self):
        return self.null_output.fileno()

    def isatty(self):
        return False


def _isolate_worker_streams(protocol, lock):
    import ctypes
    from ctypes import wintypes as wt
    import msvcrt
    originals = (sys.stdin, sys.stdout, sys.stderr)
    for stream in (*originals, protocol):
        os.set_inheritable(stream.fileno(), False)
    null_input = open(os.devnull, 'r', encoding='utf-8')
    null_output = open(os.devnull, 'w', encoding='utf-8')
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.SetStdHandle.argtypes, kernel.SetStdHandle.restype = [wt.DWORD, wt.HANDLE], wt.BOOL
    for number, stream in ((-10, null_input), (-11, null_output), (-12, null_output)):
        if not kernel.SetStdHandle(number, msvcrt.get_osfhandle(stream.fileno())):
            raise ctypes.WinError(ctypes.get_last_error())
    # subprocess會從GetStdHandle複製標準handle，即使原handle不可繼承也一樣；
    # 因此OS標準handle和Python的fileno都需隔離，只讓print代理寫診斷管線。
    output = _WorkerOutput(protocol, lock, null_output, originals)
    sys.stdin = sys.__stdin__ = null_input
    sys.stdout = sys.__stdout__ = output
    sys.stderr = sys.__stderr__ = output


def worker_main(path, mode, managed):
    sys.dont_write_bytecode = True
    if sys.stdin is None:
        sys.stdin = _open_standard_handle(-10, 'r')
    if sys.stdout is None:
        sys.stdout = _open_standard_handle(-11, 'w')
    if sys.stderr is None:
        sys.stderr = sys.stdout
    protocol = os.fdopen(os.dup(sys.stdout.fileno()), 'w', encoding='utf-8', buffering=1)
    input_stream = sys.stdin
    output_lock = threading.Lock()
    _isolate_worker_streams(protocol, output_lock)
    commands = queue.Queue()
    finished = threading.Event()
    controller = None
    def emit(event, **data):
        with output_lock:
            protocol.write('\n'+PROTOCOL+json.dumps(dict(event=event, **data))+'\n')
            protocol.flush()
    def listen():
        try:
            for line in input_stream:
                try:
                    command = json.loads(line)
                except ValueError:
                    continue
                commands.put(command)
                if command.get('command') == 'stop':
                    break
        finally:
            commands.put({'command': 'stop'})
            if not managed or not finished.wait(STOP_TIMEOUT):
                os._exit(0)  # legacy頂層迴圈或不合作stop，不留背景程序。
    listener = threading.Thread(target=listen, name='PluginControl', daemon=True)
    listener.start()  # 必須早於載入／執行任何插件。
    path = str(Path(path).resolve())
    sys.path.insert(0, str(Path(path).parent.parent))
    sys.path.insert(0, str(Path(path).parent))
    try:
        if managed:
            namespace = runpy.run_path(path, run_name='__plugin__')
            controller = namespace['start_plugin'](mode)
            emit('ready', pid=os.getpid())
        else:
            emit('ready', pid=os.getpid())
            runpy.run_path(path, run_name='__main__')
        while True:
            command = commands.get()
            if command.get('command') == 'stop':
                break
            if command.get('command') == 'mode' and managed:
                controller.set_mode(command['mode'])
    except Exception:
        emit('error', message=traceback.format_exc())
        raise
    finally:
        try:
            if controller is not None:
                controller.stop()
        finally:
            finished.set()
            with output_lock:
                protocol.close()


if __name__ == '__main__':
    if len(sys.argv) == 5 and sys.argv[1] == '--plugin-worker':
        worker_main(sys.argv[2], sys.argv[3], sys.argv[4] == 'managed')
