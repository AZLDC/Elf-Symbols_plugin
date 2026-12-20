"""真實 Win32 視窗整合檢查；不送出輸入、不移動使用者的游標。"""
import ctypes
from ctypes import wintypes as wt
import time
import threading
import unittest

from test_mouse_locator import locator
from unittest.mock import patch


class WindowTests(unittest.TestCase):
    def test_managed_mouse_controller_does_not_install_its_own_keyboard_hook(self):
        u = locator.user32
        locator._bind(u, 'GetWindowRect', wt.BOOL, wt.HWND, ctypes.POINTER(wt.RECT))
        locator._bind(u, 'GetWindowRgn', ctypes.c_int, wt.HWND, wt.HANDLE)
        locator._bind(locator.gdi32, 'GetRgnBox', ctypes.c_int, wt.HANDLE, ctypes.POINTER(wt.RECT))
        old_dpi = u.SetThreadDpiAwarenessContext(wt.HANDLE(-4))
        with patch.object(locator.keyboard, 'hook') as hook:
            controller = locator.start_plugin('center')
            try:
                hook.assert_not_called()
                controller.set_mode('center')  # setter不可把相同模式當成隱藏
                controller.set_mode('follow')
                controller.set_mode('center')
                deadline = time.monotonic()+3
                while controller.locator._last_position is None and time.monotonic() < deadline:
                    time.sleep(.01)
                self.assertTrue(controller.locator.visible)
                self.assertEqual(controller.locator.mode, 'center')
                app = controller.locator
                expected = locator.marker_rects(*app._last_position, app._last_bounds, mode='center')
                for hwnd, (x, y, width, height) in zip(app.windows, expected):
                    rect, box = wt.RECT(), wt.RECT()
                    region = locator.gdi32.CreateRectRgn(0, 0, 0, 0)
                    try:
                        self.assertTrue(u.GetWindowRect(hwnd, ctypes.byref(rect)))
                        self.assertNotEqual(u.GetWindowRgn(hwnd, region), 0)
                        locator.gdi32.GetRgnBox(region, ctypes.byref(box))
                        if width and height:
                            self.assertEqual((rect.left+box.left, rect.top+box.top,
                                              box.right-box.left, box.bottom-box.top),
                                             (x, y, width, height))
                    finally:
                        locator.gdi32.DeleteObject(region)
            finally:
                controller.stop()
                if old_dpi:
                    u.SetThreadDpiAwarenessContext(old_dpi)
            self.assertFalse(controller.locator._thread.is_alive())
            self.assertEqual(controller.locator.windows, [])

    def test_host_closes_real_mouse_windows_and_reopens_fresh_worker(self):
        from pathlib import Path
        import plugin_runtime as runtime
        from plugin_runtime import PluginManager
        button = patch.object(runtime, '_right_button_down', return_value=False)
        down = button.start()
        self.addCleanup(button.stop)
        u = locator.user32
        callback_type = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
        locator._bind(u, 'EnumWindows', wt.BOOL, callback_type, wt.LPARAM)
        locator._bind(u, 'GetWindowThreadProcessId', wt.DWORD, wt.HWND, ctypes.POINTER(wt.DWORD))
        locator._bind(u, 'GetClassNameW', ctypes.c_int, wt.HWND, wt.LPWSTR, ctypes.c_int)
        locator._bind(u, 'IsWindow', wt.BOOL, wt.HWND)
        def windows(pid):
            result = []
            def collect(hwnd, unused):
                process = wt.DWORD()
                u.GetWindowThreadProcessId(hwnd, ctypes.byref(process))
                if process.value == pid:
                    name = ctypes.create_unicode_buffer(256)
                    u.GetClassNameW(hwnd, name, len(name))
                    if name.value.startswith('ElfMouseLocator_'):
                        result.append(hwnd)
                return True
            self.assertTrue(u.EnumWindows(callback_type(collect), 0))
            return result
        def wait(predicate):
            deadline = time.monotonic()+8
            while time.monotonic() < deadline:
                if predicate():
                    return
                time.sleep(.02)
            self.fail('Managed mouse worker timed out')
        manager = PluginManager(Path(__file__).resolve().parents[1]/'moduel',
                                listen_keyboard=False, only={'mouseLocator'})
        try:
            manager.start()
            self.assertFalse(manager.is_running('mouseLocator'))
            manager.toggle('mouseLocator', 'follow')
            wait(lambda: manager.is_running('mouseLocator'))
            pid = manager.pid('mouseLocator')
            wait(lambda: len(windows(pid)) == 4)
            handles = windows(pid)
            worker = manager._workers['mouseLocator']
            down.return_value = True
            wait(lambda: manager._applied_modes.get('mouseLocator') == 'center')
            self.assertEqual(manager.get_mode('mouseLocator'), 'follow')
            self.assertEqual(manager.pid('mouseLocator'), pid)
            down.return_value = False
            wait(lambda: manager._applied_modes.get('mouseLocator') == 'follow')
            down.return_value = True
            wait(lambda: manager._applied_modes.get('mouseLocator') == 'center')
            manager.toggle('mouseLocator', 'follow')
            wait(lambda: 'mouseLocator' not in manager._workers)
            self.assertIsNotNone(worker.process.poll())
            self.assertFalse(worker.reader.is_alive())
            self.assertTrue(all(not u.IsWindow(h) for h in handles))
            down.return_value = False
            manager.toggle('mouseLocator', 'follow')
            wait(lambda: manager.is_running('mouseLocator'))
            self.assertNotEqual(manager.pid('mouseLocator'), pid)
            wait(lambda: len(windows(manager.pid('mouseLocator'))) == 4)
        finally:
            manager.close()

    def test_timer_uses_requested_80ms_interval(self):
        app = locator.MouseLocator()
        try:
            with patch.object(locator.user32, 'SetTimer', wraps=locator.user32.SetTimer) as timer:
                app.start()
                self.assertEqual(timer.call_args.args[2], 80)
        finally:
            app.stop()

    def test_ctrl_toggles_while_host_temporary_modes_preserve_visibility_and_alt_is_disabled(self):
        u = locator.user32
        locator._bind(u, 'IsWindowVisible', wt.BOOL, wt.HWND)
        locator._bind(u, 'GetWindowRect', wt.BOOL, wt.HWND, ctypes.POINTER(wt.RECT))
        old_dpi = u.SetThreadDpiAwarenessContext(wt.HANDLE(-4))
        point = wt.POINT()
        self.assertTrue(u.GetCursorPos(ctypes.byref(point)))
        bounds = locator.monitor_bounds(point.x, point.y)
        center = ((bounds[0]+bounds[2])//2, (bounds[1]+bounds[3])//2)
        def stationary(pointer):
            pointer._obj.x, pointer._obj.y = point.x, point.y
            return True
        app = locator.MouseLocator()
        def sequence(name, code):
            for kind, keycode, keyname in (
                ('down', 70, 'scroll lock'), ('up', 70, 'scroll lock'),
                ('down', 70, 'scroll lock'), ('up', 70, 'scroll lock'),
                ('down', code, name), ('up', code, name),
            ):
                app._on_key(locator.keyboard.KeyboardEvent(kind, keycode, name=keyname))
        def wait_state(mode, visible, anchor=None):
            deadline = time.monotonic()+3
            while time.monotonic() < deadline:
                if (app.mode == mode and app.visible == visible
                        and all(bool(u.IsWindowVisible(h)) == visible for h in app.windows)
                        and (not visible or app._last_position == anchor)):
                    return
                time.sleep(.01)
            self.fail('Mode/visibility did not reach {} {}'.format(mode, visible))
        try:
            with patch.object(u, 'GetCursorPos', side_effect=stationary):
                app.start()
                sequence('alt', 56)
                wait_state('follow', False)
                sequence('ctrl', 29)
                wait_state('follow', True, (point.x, point.y))
                app.select_mode('center')  # 模擬主程式按住右鍵命令
                wait_state('center', True, center)
                rect = wt.RECT()
                self.assertTrue(u.GetWindowRect(app.windows[0], ctypes.byref(rect)))
                self.assertEqual(rect.left, center[0]-locator.ARM_WIDTH//2)
                with patch.object(locator, 'upload_markers', wraps=locator.upload_markers) as upload:
                    app.select_mode('follow')  # 放開右鍵，仍維持顯示
                    wait_state('follow', True, (point.x, point.y))
                    self.assertTrue(u.GetWindowRect(app.windows[0], ctypes.byref(rect)))
                    self.assertEqual(rect.left, point.x-locator.ARM_WIDTH//2)
                    sequence('ctrl', 29)
                    wait_state('follow', False)
                    sequence('alt', 56)
                    wait_state('follow', False)
                    upload.assert_not_called()
        finally:
            app.stop()
            if old_dpi:
                u.SetThreadDpiAwarenessContext(old_dpi)

    def test_stationary_marker_recovers_above_new_topmost_window_without_focus(self):
        u = locator.user32
        locator._bind(u, 'GetWindow', wt.HWND, wt.HWND, wt.UINT)
        locator._bind(u, 'GetForegroundWindow', wt.HWND)
        locator._bind(u, 'IsWindowVisible', wt.BOOL, wt.HWND)
        point = wt.POINT()
        self.assertTrue(u.GetCursorPos(ctypes.byref(point)))
        def stationary(pointer):
            pointer._obj.x, pointer._obj.y = point.x, point.y
            return True
        def is_above(a, b):
            hwnd = u.GetWindow(b, 3)  # GW_HWNDPREV
            for _ in range(1000):
                if not hwnd:
                    return False
                if hwnd == a:
                    return True
                hwnd = u.GetWindow(hwnd, 3)
            return False
        app = locator.MouseLocator()
        cover = None
        try:
            with patch.object(u, 'GetCursorPos', side_effect=stationary):
                app.start()
                app.toggle()
                deadline = time.monotonic()+3
                while app._last_position is None and time.monotonic() < deadline:
                    time.sleep(.01)
                self.assertIsNotNone(app._last_position)
                handles = list(app.windows)
                cover = u.CreateWindowExW(0x08000080, 'STATIC', 'Topmost regression probe',
                                           0x80000000, 0, 0, 1, 1, None, None,
                                           locator.kernel32.GetModuleHandleW(None), None)
                self.assertTrue(cover)
                # 暫停維護以確保測試視窗真的先排在全部標記上方，再解除。
                with patch.object(app, '_keep_topmost', create=True):
                    self.assertTrue(u.SetWindowPos(cover, wt.HWND(-1), 0, 0, 1, 1, 0x0010 | 0x0040))
                    for h in handles:
                        self.assertTrue(u.SetWindowPos(h, cover, 0, 0, 0, 0, 0x0013))
                    self.assertTrue(all(is_above(cover, h) for h in handles))
                    foreground = u.GetForegroundWindow()
                with patch.object(locator, 'upload_markers', wraps=locator.upload_markers) as upload:
                    deadline = time.monotonic()+3
                    while not all(is_above(h, cover) for h in handles) and time.monotonic() < deadline:
                        time.sleep(.02)
                    self.assertTrue(all(is_above(h, cover) for h in handles))
                    self.assertEqual(u.GetForegroundWindow(), foreground)
                    upload.assert_not_called()
        finally:
            if cover:
                u.DestroyWindow(cover)
            app.stop()

    def test_native_4k_8k_motion_does_not_reupload_pixels(self):
        done = threading.Event()
        samples = []
        class Probe(locator.MouseLocator):
            def _tick(self):
                if done.is_set():
                    return
                try:
                    for width, height in ((3840, 2160), (7680, 4320)):
                        bounds = (0, 0, width, height)
                        self._render(width//2, height//2, bounds)  # 預先建立原生圖層
                        with patch.object(locator, 'upload_markers', wraps=locator.upload_markers) as upload, \
                                patch.object(locator.user32, 'EndDeferWindowPos', wraps=locator.user32.EndDeferWindowPos) as commit:
                            durations = []
                            cpu_started = time.thread_time()
                            for i in range(240):
                                started = time.perf_counter()
                                self._render(100+i*7, 100+i*3, bounds)
                                durations.append(time.perf_counter()-started)
                            samples.append((width, upload.call_count, commit.call_count, durations,
                                            time.thread_time()-cpu_started))
                finally:
                    done.set()
        app = Probe()
        defer = locator.user32.DeferWindowPos
        def hidden_move(batch, hwnd, after, x, y, w, h, flags):
            # 真實原生更新成本測量；不將測試用 8K 畫布顯示在使用者桌面。
            return defer(batch, hwnd, after, x, y, w, h, flags & ~0x0040)
        try:
            with patch.object(locator.user32, 'DeferWindowPos', side_effect=hidden_move):
                app.start()
                # 這是像素快取回歸檢查，30 秒僅防止掛起，不以主機負載判定效能。
                self.assertTrue(done.wait(30), 'native motion probe timed out')
                app.stop()
            self.assertIsNone(app._error)
            self.assertEqual(len(samples), 2)
            for width, uploads, commits, durations, cpu in samples:
                self.assertEqual(uploads, 0)
                self.assertEqual(commits, 240)
                print('Native hidden {}px: 240 batch commits, mean {:.3f}ms, p95 {:.3f}ms, CPU {:.3f}ms/update, 0 uploads'.format(
                    width, sum(durations)/len(durations)*1000, sorted(durations)[227]*1000,
                    cpu/len(durations)*1000))
        finally:
            app.stop()

    def test_hidden_toggle_geometry_styles_focus_and_cleanup(self):
        u = locator.user32
        locator._bind(u, 'IsWindowVisible', wt.BOOL, wt.HWND)
        locator._bind(u, 'IsWindow', wt.BOOL, wt.HWND)
        locator._bind(u, 'GetWindowLongW', wt.LONG, wt.HWND, ctypes.c_int)
        locator._bind(u, 'GetForegroundWindow', wt.HWND)
        locator._bind(u, 'GetWindowRect', wt.BOOL, wt.HWND, ctypes.POINTER(wt.RECT))
        locator._bind(u, 'GetWindowRgn', ctypes.c_int, wt.HWND, wt.HANDLE)
        locator._bind(locator.gdi32, 'GetRgnBox', ctypes.c_int, wt.HANDLE, ctypes.POINTER(wt.RECT))
        app = locator.MouseLocator()
        old_dpi = u.SetThreadDpiAwarenessContext(wt.HANDLE(-4))
        try:
            foreground = u.GetForegroundWindow()
            self.assertTrue(app.start())
            self.assertFalse(app.start())
            handles = list(app.windows)
            self.assertEqual(len(handles), 4)
            self.assertTrue(all(not u.IsWindowVisible(h) for h in handles))
            for h in handles:
                self.assertEqual(u.GetWindowLongW(h, -20) & locator.OVERLAY_STYLE,
                                 locator.OVERLAY_STYLE)
            # Feed genuine keyboard event objects through the installed handler,
            # without injecting keys into the user's desktop.
            for kind, code, name in (
                ('down', 70, 'scroll lock'), ('up', 70, 'scroll lock'),
                ('down', 70, 'scroll lock'), ('up', 70, 'scroll lock'),
                ('down', 29, 'left ctrl'), ('up', 29, 'left ctrl'),
            ):
                app._on_key(locator.keyboard.KeyboardEvent(kind, code, name=name))
            deadline = time.monotonic() + 2
            while (app._last_position is None or not all(u.IsWindowVisible(h) for h in handles)) and time.monotonic() < deadline:
                time.sleep(.01)
            self.assertTrue(all(u.IsWindowVisible(h) for h in handles))
            self.assertEqual(u.GetForegroundWindow(), foreground)
            # 批次視窗提交與 Python 座標快取仍非同一個操作，等候一致快照。
            deadline = time.monotonic() + 2
            while True:
                point = app._last_position
                bounds = app._last_bounds
                actual = []
                for h in handles:
                    rect = wt.RECT()
                    self.assertTrue(u.GetWindowRect(h, ctypes.byref(rect)))
                    region = locator.gdi32.CreateRectRgn(0, 0, 0, 0)
                    try:
                        self.assertNotEqual(u.GetWindowRgn(h, region), 0)
                        box = wt.RECT()
                        locator.gdi32.GetRgnBox(region, ctypes.byref(box))
                        # 空臂的 region 沒有有效位置，只比較非空臂。
                        actual.append((rect.left + box.left, rect.top + box.top,
                                       box.right-box.left, box.bottom-box.top))
                    finally:
                        locator.gdi32.DeleteObject(region)
                expected = locator.marker_rects(*point, bounds) if point and bounds else ()
                if point is not None and point == app._last_position and all(
                        a == e if e[2] and e[3] else not a[2] or not a[3]
                        for a, e in zip(actual, expected)) and len(expected) == 4:
                    break
                if time.monotonic() >= deadline:
                    self.fail('No consistent window/cursor geometry snapshot')
                time.sleep(.01)
            app.toggle()
            deadline = time.monotonic() + 2
            while any(u.IsWindowVisible(h) for h in handles) and time.monotonic() < deadline:
                time.sleep(.01)
            self.assertTrue(all(not u.IsWindowVisible(h) for h in handles))
        finally:
            app.stop()
            if old_dpi:
                u.SetThreadDpiAwarenessContext(old_dpi)
        self.assertFalse(app._thread.is_alive())
        self.assertIsNone(app._error)
        self.assertTrue(all(not u.IsWindow(h) for h in handles))


if __name__ == '__main__':
    unittest.main()
