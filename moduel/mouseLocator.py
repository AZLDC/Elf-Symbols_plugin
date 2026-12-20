"""滑鼠定位玩具：Scroll、Scroll、Ctrl 開關；顯示時按住右鍵暫時置中。

Ctrl組合只切顯示；右鍵暫時定位由主程式傳送模式，不切換顯隱。

連同同名.plugin.json由主程式登錄；每次啟用讀新版，隱藏即結束程序。
控制調度及托盤統一歸主程式，worker不另外安裝管理快捷鍵。
僅讀取游標座標，不攔截鍵盤、滑鼠，也不修改系統游標。
"""
import ctypes
from ctypes import wintypes as wt
import queue
import threading
import time
import traceback

import keyboard


GAP = 64                  # 游標與標記最近邊緣的距離（實體像素）
ARM_WIDTH = 7             # 淺藍 2px、紅 1px、藍 1px、紅 1px、淺藍 2px
OPACITY = 115             # 紅線約55%透明；0 全透明，255 不透明
COLOR = 0x003333FF        # Win32 COLORREF：紅色 RGB(255, 51, 51)
BACKGROUND_COLOR = 0x00F0AF5A  # 淺藍底 RGB(90, 175, 240)
BACKGROUND_OPACITY = 96       # 底色約 62% 透明，讓底下內容更容易看清
SEQUENCE_TIMEOUT = 0.5
FRAME_MS = 80              # 每秒12.5次更新；每幀共用一次游標取樣
TOPMOST_INTERVAL_SEC = 0.5  # 靜止時只維護層級，不重畫圖像


class Sequence:
    """區分真正按下與長按重複；整段序列須在時間窗內完成。"""
    def __init__(self):
        self.pressed = set()
        self.count = 0
        self.started = 0.0

    def feed(self, name, event_type, scan_code, now):
        # Windows 左右 Ctrl 共用 scan code 29，名稱才能區分實體按鍵。
        key = (scan_code, name)
        if event_type == 'up':
            self.pressed.discard(key)
            return False
        if event_type != 'down' or key in self.pressed:
            return False
        self.pressed.add(key)
        if self.count and now - self.started > SEQUENCE_TIMEOUT:
            self.count = 0
        if name == 'scroll lock':
            if self.count != 1:
                self.started = now
                self.count = 1
            else:
                self.count = 2
            return False
        mode = False
        if self.count == 2:
            if name in ('ctrl', 'left ctrl', 'right ctrl'):
                mode = 'follow'
        self.count = 0
        return mode


def marker_canvases(x, y, bounds):
    """固定尺寸細長畫布：同螢幕移動時不調整 backing bitmap 大小。"""
    left, top, right, bottom = bounds
    half = ARM_WIDTH // 2
    return (
        (x - half, top, ARM_WIDTH, bottom - top),
        (x - half, top, ARM_WIDTH, bottom - top),
        (left, y - half, right - left, ARM_WIDTH),
        (left, y - half, right - left, ARM_WIDTH),
    )


def marker_rects(x, y, bounds, mode='follow'):
    """延伸至目前螢幕四邊的可見矩形；貼邊時某一臂可為空。"""
    left, top, right, bottom = bounds
    half = ARM_WIDTH // 2
    def clip(l, t, r, b):
        l, r = max(left, min(l, right)), max(left, min(r, right))
        t, b = max(top, min(t, bottom)), max(top, min(b, bottom))
        return l, t, max(0, r-l), max(0, b-t)
    if mode == 'center':
        # 左右接成完整橫線，下方接到橫線下緣；各區不重疊，避免疊色變深。
        return (clip(x-half, top, x-half+ARM_WIDTH, y-GAP),
                clip(x-half, y-half+ARM_WIDTH, x-half+ARM_WIDTH, bottom),
                clip(left, y-half, x, y-half+ARM_WIDTH),
                clip(x, y-half, right, y-half+ARM_WIDTH))
    return (clip(x-half, top, x-half+ARM_WIDTH, y-GAP),
            clip(x-half, y+GAP, x-half+ARM_WIDTH, bottom),
            clip(left, y-half, x-GAP, y-half+ARM_WIDTH),
            clip(x+GAP, y-half, right, y-half+ARM_WIDTH))


user32 = ctypes.WinDLL('user32', use_last_error=True)
gdi32 = ctypes.WinDLL('gdi32', use_last_error=True)
kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
LRESULT = ctypes.c_ssize_t
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)


class WNDCLASS(ctypes.Structure):
    _fields_ = [('style', wt.UINT), ('lpfnWndProc', WNDPROC),
                ('cbClsExtra', ctypes.c_int), ('cbWndExtra', ctypes.c_int),
                ('hInstance', wt.HINSTANCE), ('hIcon', wt.HANDLE),
                ('hCursor', wt.HANDLE), ('hbrBackground', wt.HANDLE),
                ('lpszMenuName', wt.LPCWSTR), ('lpszClassName', wt.LPCWSTR)]


class MONITORINFO(ctypes.Structure):
    _fields_ = [('cbSize', wt.DWORD), ('rcMonitor', wt.RECT),
                ('rcWork', wt.RECT), ('dwFlags', wt.DWORD)]


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [('biSize', wt.DWORD), ('biWidth', wt.LONG), ('biHeight', wt.LONG),
                ('biPlanes', wt.WORD), ('biBitCount', wt.WORD),
                ('biCompression', wt.DWORD), ('biSizeImage', wt.DWORD),
                ('biXPelsPerMeter', wt.LONG), ('biYPelsPerMeter', wt.LONG),
                ('biClrUsed', wt.DWORD), ('biClrImportant', wt.DWORD)]


class BLENDFUNCTION(ctypes.Structure):
    _fields_ = [('BlendOp', wt.BYTE), ('BlendFlags', wt.BYTE),
                ('SourceConstantAlpha', wt.BYTE), ('AlphaFormat', wt.BYTE)]


def _bind(dll, name, result, *args):
    fn = getattr(dll, name)
    fn.restype = result
    fn.argtypes = list(args)
    return fn


_bind(kernel32, 'GetModuleHandleW', wt.HMODULE, wt.LPCWSTR)
_bind(user32, 'RegisterClassW', wt.ATOM, ctypes.POINTER(WNDCLASS))
_bind(user32, 'UnregisterClassW', wt.BOOL, wt.LPCWSTR, wt.HINSTANCE)
_bind(user32, 'CreateWindowExW', wt.HWND, wt.DWORD, wt.LPCWSTR, wt.LPCWSTR,
      wt.DWORD, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
      wt.HWND, wt.HMENU, wt.HINSTANCE, wt.LPVOID)
_bind(user32, 'DefWindowProcW', LRESULT, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)
_bind(user32, 'UpdateLayeredWindow', wt.BOOL, wt.HWND, wt.HDC,
      ctypes.POINTER(wt.POINT), ctypes.POINTER(wt.SIZE), wt.HDC,
      ctypes.POINTER(wt.POINT), wt.DWORD, ctypes.POINTER(BLENDFUNCTION), wt.DWORD)
_bind(user32, 'MonitorFromPoint', wt.HANDLE, wt.POINT, wt.DWORD)
_bind(user32, 'GetMonitorInfoW', wt.BOOL, wt.HANDLE, ctypes.POINTER(MONITORINFO))
_bind(user32, 'GetSystemMetrics', ctypes.c_int, ctypes.c_int)
_bind(user32, 'SetWindowRgn', ctypes.c_int, wt.HWND, wt.HANDLE, wt.BOOL)
_bind(user32, 'ValidateRect', wt.BOOL, wt.HWND, ctypes.POINTER(wt.RECT))
_bind(gdi32, 'CreateRectRgn', wt.HANDLE, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int)
_bind(gdi32, 'CreateCompatibleDC', wt.HDC, wt.HDC)
_bind(gdi32, 'DeleteDC', wt.BOOL, wt.HDC)
_bind(gdi32, 'CreateDIBSection', wt.HANDLE, wt.HDC, ctypes.POINTER(BITMAPINFOHEADER),
      wt.UINT, ctypes.POINTER(wt.LPVOID), wt.HANDLE, wt.DWORD)
_bind(user32, 'SetWindowPos', wt.BOOL, wt.HWND, wt.HWND,
      ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wt.UINT)
_bind(user32, 'BeginDeferWindowPos', wt.HANDLE, ctypes.c_int)
_bind(user32, 'DeferWindowPos', wt.HANDLE, wt.HANDLE, wt.HWND, wt.HWND,
      ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wt.UINT)
_bind(user32, 'EndDeferWindowPos', wt.BOOL, wt.HANDLE)
_bind(user32, 'ShowWindow', wt.BOOL, wt.HWND, ctypes.c_int)
_bind(user32, 'DestroyWindow', wt.BOOL, wt.HWND)
_bind(user32, 'GetCursorPos', wt.BOOL, ctypes.POINTER(wt.POINT))
_bind(user32, 'GetClientRect', wt.BOOL, wt.HWND, ctypes.POINTER(wt.RECT))
_bind(user32, 'SetThreadDpiAwarenessContext', wt.HANDLE, wt.HANDLE)
_bind(user32, 'SetTimer', ctypes.c_size_t, wt.HWND, ctypes.c_size_t, wt.UINT, wt.LPVOID)
_bind(user32, 'KillTimer', wt.BOOL, wt.HWND, ctypes.c_size_t)
_bind(user32, 'GetMessageW', wt.BOOL, ctypes.POINTER(wt.MSG), wt.HWND, wt.UINT, wt.UINT)
_bind(user32, 'TranslateMessage', wt.BOOL, ctypes.POINTER(wt.MSG))
_bind(user32, 'DispatchMessageW', LRESULT, ctypes.POINTER(wt.MSG))
_bind(user32, 'PostMessageW', wt.BOOL, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)
_bind(user32, 'PostQuitMessage', None, ctypes.c_int)
_bind(gdi32, 'SelectObject', wt.HANDLE, wt.HDC, wt.HANDLE)
_bind(gdi32, 'DeleteObject', wt.BOOL, wt.HANDLE)


def monitor_bounds(x, y):
    info = MONITORINFO()
    info.cbSize = ctypes.sizeof(info)
    monitor = user32.MonitorFromPoint(wt.POINT(x, y), 2)  # MONITOR_DEFAULTTONEAREST
    if monitor and user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
        r = info.rcMonitor  # 包含工作列；不是 rcWork
        return r.left, r.top, r.right, r.bottom
    # 查不到個別螢幕時才退回虛擬桌面，支援負座標。
    left, top, width, height = (user32.GetSystemMetrics(i) for i in (76, 77, 78, 79))
    if width <= 0 or height <= 0:
        raise RuntimeError('無法取得螢幕範圍')
    return left, top, left+width, top+height


def marker_pixels(width, height, vertical):
    """中央紅藍紅各 1px，外側各 2px 淺藍；預乘 BGRA。"""
    def premultiply(color, alpha):
        return bytes((((color >> 16) & 255)*alpha//255,
                      ((color >> 8) & 255)*alpha//255,
                      (color & 255)*alpha//255, alpha))
    background = premultiply(BACKGROUND_COLOR, BACKGROUND_OPACITY)
    # 每條像素各自使用指定顏色與透明度，不將紅藍疊色。
    pixel = premultiply(COLOR, OPACITY)
    cross = width if vertical else height
    red_positions = (cross//2-1, cross//2+1)
    pattern = [pixel if i in red_positions else background for i in range(cross)]
    if vertical:
        return b''.join(pattern)*height
    return b''.join(row*width for row in pattern)


def upload_markers(handles, width, height, vertical):
    """同方向兩臂共用來源 DIB，上傳後由 Windows 保留像素；即刻釋放來源。"""
    dc = gdi32.CreateCompatibleDC(None)
    bitmap = old = None
    try:
        if not dc:
            raise ctypes.WinError(ctypes.get_last_error())
        header = BITMAPINFOHEADER()
        header.biSize = ctypes.sizeof(header)
        header.biWidth, header.biHeight = width, -height
        header.biPlanes, header.biBitCount = 1, 32
        bits = wt.LPVOID()
        bitmap = gdi32.CreateDIBSection(dc, ctypes.byref(header), 0, ctypes.byref(bits), None, 0)
        if not bitmap:
            raise ctypes.WinError(ctypes.get_last_error())
        old = gdi32.SelectObject(dc, bitmap)
        pixels = marker_pixels(width, height, vertical)
        ctypes.memmove(bits, pixels, len(pixels))
        size, source = wt.SIZE(width, height), wt.POINT(0, 0)
        blend = BLENDFUNCTION(0, 0, 255, 1)  # AC_SRC_OVER / AC_SRC_ALPHA
        for hwnd in handles:
            if not user32.UpdateLayeredWindow(hwnd, None, None, ctypes.byref(size), dc,
                                              ctypes.byref(source), 0, ctypes.byref(blend), 2):
                raise ctypes.WinError(ctypes.get_last_error())
    finally:
        if old:
            gdi32.SelectObject(dc, old)
        if bitmap:
            gdi32.DeleteObject(bitmap)
        if dc:
            gdi32.DeleteDC(dc)

OVERLAY_STYLE = 0x00080000 | 0x00000020 | 0x00000080 | 0x08000000
# WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE


def position_windows(positions, flags):
    """以同一批次提交所有標記位置／層級，避免逐條 SetWindowPos。"""
    if not positions:
        return
    batch = user32.BeginDeferWindowPos(len(positions))
    if not batch:
        raise ctypes.WinError(ctypes.get_last_error())
    for hwnd, x, y, width, height in positions:
        batch = user32.DeferWindowPos(batch, hwnd, wt.HWND(-1),
                                      x, y, width, height, flags)
        if not batch:
            # DeferWindowPos 失敗時 Windows 會釋放批次；不可提交部分結果。
            raise ctypes.WinError(ctypes.get_last_error())
    if not user32.EndDeferWindowPos(batch):
        raise ctypes.WinError(ctypes.get_last_error())


class MouseLocator:
    def __init__(self, listen_keyboard=True):
        self.listen_keyboard = listen_keyboard
        self.windows = []
        self.visible = False
        self.mode = 'follow'
        self._commands = queue.SimpleQueue()
        self._ready = threading.Event()
        self._thread = None
        self._error = None
        self._sequence = Sequence()
        self._last_position = None
        self._last_cursor_position = None
        self._last_bounds = None
        self._surface_size = None
        self._shown = False
        self._last_topmost = 0.0
        self._center_bounds = None

    def toggle(self, mode=None):
        """由視窗執行緒按序處理；None 表示切換目前模式的顯示狀態。"""
        self._commands.put(mode)

    def select_mode(self, mode):
        """主程式已決定只切模式，worker不可再切換顯隱。"""
        if mode not in ('follow', 'center'):
            raise ValueError('未知滑鼠定位模式：'+str(mode))
        self._commands.put(('mode', mode))

    def _on_key(self, event):
        mode = self._sequence.feed((event.name or '').lower(), event.event_type,
                                   event.scan_code, time.monotonic())
        if mode:
            self.toggle(mode)

    def start(self):
        if self._thread and self._thread.is_alive():
            return False
        self._ready.clear()
        self._error = None
        self._thread = threading.Thread(target=self._run, name='MouseLocator', daemon=True)
        self._thread.start()
        if not self._ready.wait(5):
            raise RuntimeError('滑鼠定位插件啟動逾時')
        if self._error:
            raise RuntimeError('滑鼠定位插件啟動失敗') from self._error
        return True

    def stop(self):
        if self.windows:
            user32.PostMessageW(self.windows[0], 0x0010, 0, 0)  # WM_CLOSE
        if self._thread and self._thread is not threading.current_thread():
            self._thread.join(timeout=3)

    def _tick(self):
        while not self._commands.empty():
            command = self._commands.get_nowait()
            previous_mode = self.mode
            if isinstance(command, tuple):
                self.mode = command[1]
            elif command is None or command == self.mode:
                self.visible = not self.visible
            else:
                self.mode = command
            if self.mode != previous_mode:
                self._center_bounds = None
            self._last_position = None
        if not self.visible:
            self._hide()
            return
        point = wt.POINT()
        if not user32.GetCursorPos(ctypes.byref(point)):
            # 安全桌面或工作階段切換時，隱藏舊標記以免誤導。
            self._hide()
            self._last_position = None
            return
        position = (point.x, point.y)
        if position == self._last_cursor_position and self._last_position is not None:
            self._keep_topmost()
            return
        bounds = monitor_bounds(*position)
        if self.mode == 'center':
            if self._center_bounds is None:
                self._center_bounds = bounds
            bounds = self._center_bounds
            left, top, right, bottom = bounds
            anchor = ((left+right)//2, (top+bottom)//2)
        else:
            anchor = position
        if anchor == self._last_position and bounds == self._last_bounds:
            # 中心模式在同一螢幕移動時只更新游標快取，沿用圖層和位置。
            self._last_cursor_position = position
            self._keep_topmost()
            return
        self._render(*anchor, bounds)
        self._last_bounds = bounds
        self._last_cursor_position = position
        self._last_position = anchor

    def _keep_topmost(self):
        now = time.monotonic()
        if not self._shown or now-self._last_topmost < TOPMOST_INTERVAL_SEC:
            return
        position_windows([(hwnd, 0, 0, 0, 0) for hwnd in self.windows],
                         0x0001 | 0x0002 | 0x0010 | 0x0200)
        # NOSIZE | NOMOVE | NOACTIVATE | NOOWNERZORDER；不更動顯示狀態。
        self._last_topmost = now

    def _hide(self):
        if self._shown:
            for hwnd in self.windows:
                user32.ShowWindow(hwnd, 0)
            self._shown = False

    def _render(self, x, y, bounds):
        left, top, right, bottom = bounds
        size = right-left, bottom-top
        if size != self._surface_size:
            self._hide()
            upload_markers(self.windows[:2], ARM_WIDTH, size[1], True)
            upload_markers(self.windows[2:], size[0], ARM_WIDTH, False)
            self._surface_size = size
        canvases = marker_canvases(x, y, bounds)
        visible_rects = marker_rects(x, y, bounds, self.mode)
        regions = []
        try:
            # 先備齊這一幀的全部裁切區域，再套用與批次定位。
            for canvas, visible in zip(canvases, visible_rects):
                cx, cy, _, _ = canvas
                vx, vy, vw, vh = visible
                region = gdi32.CreateRectRgn(vx-cx, vy-cy, vx-cx+vw, vy-cy+vh)
                if not region:
                    raise ctypes.WinError(ctypes.get_last_error())
                regions.append(region)
            for index, hwnd in enumerate(self.windows):
                # 像素已快取；不逐條要求立即重畫，交由後續定位批次更新。
                if not user32.SetWindowRgn(hwnd, regions[index], False):
                    raise ctypes.WinError(ctypes.get_last_error())
                regions[index] = None  # 成功後 HRGN 所有權轉給 Windows。
            position_windows([(hwnd, *canvas) for hwnd, canvas in zip(self.windows, canvases)],
                             0x0010 | 0x0040 | 0x0001 | 0x0200)
            # NOACTIVATE | SHOWWINDOW | NOSIZE | NOOWNERZORDER
        finally:
            for region in regions:
                if region:
                    gdi32.DeleteObject(region)
        self._shown = True
        self._last_topmost = time.monotonic()

    def _wndproc(self, hwnd, message, wparam, lparam):
        try:
            if message == 0x0113:  # WM_TIMER
                self._tick()
                return 0
            if message == 0x000F:  # WM_PAINT
                user32.ValidateRect(hwnd, None)  # 像素由 UpdateLayeredWindow 快取
                return 0
            if message == 0x0014:  # WM_ERASEBKGND
                return 1
            if message == 0x007E:  # WM_DISPLAYCHANGE
                self._last_position = None
                self._surface_size = None
                self._center_bounds = None
                return 0
            if message == 0x0084:  # WM_NCHITTEST (layered style also passes across threads)
                return -1  # HTTRANSPARENT
            if message == 0x0021:  # WM_MOUSEACTIVATE
                return 3  # MA_NOACTIVATE
            if message == 0x0010:  # WM_CLOSE
                user32.PostQuitMessage(0)
                return 0
        except Exception:
            traceback.print_exc()
            user32.PostQuitMessage(1)
            return 0
        return user32.DefWindowProcW(hwnd, message, wparam, lparam)

    def _run(self):
        hook = None
        atom = 0
        class_name = 'ElfMouseLocator_{}'.format(id(self))
        instance = kernel32.GetModuleHandleW(None)
        self._callback = WNDPROC(self._wndproc)  # Keep alive until all HWNDs are destroyed.
        old_dpi = user32.SetThreadDpiAwarenessContext(wt.HANDLE(-4))
        try:
            wc = WNDCLASS()
            wc.lpfnWndProc = self._callback
            wc.hInstance = instance
            wc.lpszClassName = class_name
            atom = user32.RegisterClassW(ctypes.byref(wc))
            if not atom:
                raise ctypes.WinError(ctypes.get_last_error())
            self._surface_size = None
            self._last_position = None
            for _ in range(4):
                hwnd = user32.CreateWindowExW(OVERLAY_STYLE, class_name, '滑鼠定位',
                                              0x80000000, 0, 0, 1, 1,
                                              None, None, instance, None)
                if not hwnd:
                    raise ctypes.WinError(ctypes.get_last_error())
                self.windows.append(hwnd)
            if not user32.SetTimer(self.windows[0], 1, FRAME_MS, None):
                raise ctypes.WinError(ctypes.get_last_error())
            if self.listen_keyboard:
                hook = keyboard.hook(self._on_key, suppress=False)
            self._ready.set()
            msg = wt.MSG()
            while True:
                result = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
                if result == -1:
                    raise ctypes.WinError(ctypes.get_last_error())
                if result == 0:
                    break
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
        except Exception as exc:
            self._error = exc
            traceback.print_exc()
        finally:
            if hook is not None:
                keyboard.unhook(hook)
            if self.windows:
                user32.KillTimer(self.windows[0], 1)
            for hwnd in self.windows:
                user32.DestroyWindow(hwnd)
            self.windows.clear()
            self.visible = False
            self._shown = False
            self._surface_size = None
            if atom:
                user32.UnregisterClassW(class_name, instance)
            if old_dpi:
                user32.SetThreadDpiAwarenessContext(old_dpi)
            self._ready.set()


class PluginController:
    def __init__(self, mode):
        if mode not in ('follow', 'center'):
            raise ValueError('未知滑鼠定位模式：'+str(mode))
        self.locator = MouseLocator(listen_keyboard=False)
        self.locator.mode = mode
        self.locator.visible = True
        self.locator.start()

    def set_mode(self, mode):
        self.locator.select_mode(mode)

    def stop(self):
        self.locator.stop()
        if self.locator._thread and self.locator._thread.is_alive():
            raise RuntimeError('滑鼠插件尚未停止')


def start_plugin(mode):
    return PluginController(mode)


if __name__ == '__main__':
    raise SystemExit('請使用主程式 Elf-Symbols_plugin.pyw 的托盤或快捷鍵啟用滑鼠插件。')
