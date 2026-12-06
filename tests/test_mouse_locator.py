import importlib.util
from pathlib import Path
import unittest
from unittest.mock import patch


spec = importlib.util.spec_from_file_location(
    'mouse_locator_test_target',
    Path(__file__).resolve().parents[1] / 'moduel' / 'mouseLocator.py',
)
locator = importlib.util.module_from_spec(spec)
spec.loader.exec_module(locator)


class SequenceTests(unittest.TestCase):
    def setUp(self):
        self.sequence = locator.Sequence()

    def key(self, name, when, event_type='down', code=None):
        return self.sequence.feed(name, event_type, code or name, when)

    def scroll(self, when):
        self.key('scroll lock', when)
        self.key('scroll lock', when + .01, 'up')

    def test_toggle_once_on_each_complete_sequence(self):
        for start in (0, 1):
            self.scroll(start)
            self.scroll(start + .1)
            self.assertEqual(self.key('left ctrl', start + .2), 'follow')
            self.assertFalse(self.key('left ctrl', start + .21))
            self.key('left ctrl', start + .3, 'up')

    def test_right_ctrl_and_generic_ctrl(self):
        for name in ('right ctrl', 'ctrl'):
            self.setUp()
            self.scroll(0)
            self.scroll(.1)
            self.assertEqual(self.key(name, .2), 'follow')

    def test_alt_selects_center_mode_once_per_press(self):
        for name in ('alt', 'left alt', 'right alt'):
            self.setUp()
            self.scroll(0)
            self.scroll(.1)
            self.assertEqual(self.key(name, .2), 'center')
            self.assertFalse(self.key(name, .21))

    def test_alt_without_sequence_or_after_timeout_does_not_select_mode(self):
        self.assertFalse(self.key('alt', 0))
        self.key('alt', .01, 'up')
        self.scroll(.1)
        self.scroll(.2)
        self.assertFalse(self.key('alt', .7))

    def test_repeat_is_not_a_second_scroll(self):
        self.key('scroll lock', 0)
        self.key('scroll lock', .1)
        self.assertFalse(self.key('ctrl', .2))

    def test_opposite_ctrl_is_distinct_even_with_same_scan_code(self):
        for held, final in (('ctrl', 'right ctrl'), ('right ctrl', 'ctrl')):
            self.setUp()
            self.key(held, 0, code=29)
            self.scroll(.1)
            self.scroll(.2)
            self.assertTrue(self.key(final, .3, code=29))

    def test_timeout_is_for_whole_sequence(self):
        self.scroll(0)
        self.scroll(.3)
        self.assertFalse(self.key('ctrl', .6))

    def test_other_key_cancels_sequence(self):
        self.scroll(0)
        self.scroll(.1)
        self.key('a', .15)
        self.assertFalse(self.key('ctrl', .2))

    def test_ctrl_before_second_scroll_does_not_trigger(self):
        self.scroll(0)
        self.assertFalse(self.key('ctrl', .1))
        self.scroll(.2)
        self.assertFalse(self.key('right ctrl', .3))


class GeometryTests(unittest.TestCase):
    def test_four_arms_leave_center_clear_even_on_negative_monitor(self):
        for x, y, bounds in ((500, 400, (0, 0, 3840, 2160)),
                             (-1200, -300, (-3840, -2160, 0, 0)),
                             (0, 0, (0, 0, 1920, 1080))):
            rects = locator.marker_rects(x, y, bounds)
            self.assertEqual(len(rects), 4)
            for left, top, width, height in rects:
                if not width or not height:
                    continue
                self.assertTrue(left + width <= x - locator.GAP
                                or left >= x + locator.GAP
                                or top + height <= y - locator.GAP
                                or top >= y + locator.GAP)
                self.assertGreaterEqual(width, 0)
                self.assertGreaterEqual(height, 0)

    def test_arms_reach_monitor_edges(self):
        bounds = (-3840, -500, 0, 1660)
        top, bottom, left, right = locator.marker_rects(-1900, 600, bounds)
        self.assertEqual(top[1], bounds[1])
        self.assertEqual(bottom[1] + bottom[3], bounds[3])
        self.assertEqual(left[0], bounds[0])
        self.assertEqual(right[0] + right[2], bounds[2])

    def test_edges_corners_and_tiny_monitors_never_spill(self):
        for bounds in ((-1920, 0, 0, 1080), (0, -2160, 3840, 0), (0, 0, 40, 40)):
            l, t, r, b = bounds
            for x, y in ((l, t), (r-1, b-1), (l, b-1), (r-1, t)):
                for a, c, w, h in locator.marker_rects(x, y, bounds):
                    self.assertTrue(l <= a <= a+w <= r)
                    self.assertTrue(t <= c <= c+h <= b)

    def test_canvas_sizes_are_constant_while_cursor_moves_on_one_monitor(self):
        bounds = (0, 0, 7680, 4320)
        layouts = [locator.marker_canvases(x, y, bounds) for x, y in ((1, 1), (4000, 2000), (7679, 4319))]
        self.assertEqual([[(w, h) for _, _, w, h in layout] for layout in layouts],
                         [[(locator.ARM_WIDTH, 4320)]*2 + [(7680, locator.ARM_WIDTH)]*2]*3)


class RenderingTests(unittest.TestCase):
    def test_seven_pixel_pattern_has_two_blue_pixels_outside_each_red_line(self):
        self.assertEqual(locator.ARM_WIDTH, 7)
        background = bytes((90, 65, 33, 96))
        line = bytes((23, 23, 115, 115))  # 紅線提高至約55%透明
        pattern = [background, background, line, background, line, background, background]
        for width, height, vertical in ((7, 37, True), (37, 7, False),
                                        (7, 1, True), (1, 7, False)):
            data = locator.marker_pixels(width, height, vertical)
            self.assertEqual(len(data), width*height*4)
            for y in range(height):
                for x in range(width):
                    offset = (y*width+x)*4
                    self.assertEqual(data[offset:offset+4], pattern[x if vertical else y])

    def test_motion_reuses_uploaded_pixels_including_equal_size_monitor_switch(self):
        app = locator.MouseLocator()
        app.windows = [1, 2, 3, 4]
        with patch.object(locator, 'upload_markers') as upload, \
                patch.object(locator.gdi32, 'CreateRectRgn', return_value=1), \
                patch.object(locator.user32, 'SetWindowRgn', return_value=1), \
                patch.object(locator.user32, 'SetWindowPos', return_value=1), \
                patch.object(locator.user32, 'ShowWindow'):
            for x in range(100, 1000, 3):
                app._render(x, 500, (0, 0, 3840, 2160))
            self.assertEqual(upload.call_count, 2)
            app._render(-1000, 500, (-3840, 0, 0, 2160))
            self.assertEqual(upload.call_count, 2)
            app._render(5000, 1000, (0, 0, 7680, 4320))
            self.assertEqual(upload.call_count, 4)


class TopmostTests(unittest.TestCase):
    def test_stationary_cursor_reasserts_topmost_without_repainting_or_moving(self):
        app = locator.MouseLocator()
        app.visible = app._shown = True
        app.windows = [1, 2, 3, 4]
        app._last_position = (100, 200)
        app._last_cursor_position = (100, 200)
        def cursor(point):
            point._obj.x, point._obj.y = 100, 200
            return True
        with patch.object(locator.user32, 'GetCursorPos', side_effect=cursor), \
                patch.object(locator.user32, 'SetWindowPos', return_value=True) as move, \
                patch.object(app, '_render') as render, \
                patch.object(locator, 'upload_markers') as upload, \
                patch.object(locator.time, 'monotonic', return_value=100) as now:
            app._tick()
            self.assertEqual(move.call_count, 4)
            for args, _ in move.call_args_list:
                self.assertEqual(args[1].value, locator.wt.HWND(-1).value)
                self.assertEqual(args[-1] & (0x0001 | 0x0002 | 0x0010), 0x0013)
                self.assertEqual(args[-1] & 0x0040, 0)  # 不改顯示狀態
            now.return_value = 100.01
            app._tick()
            self.assertEqual(move.call_count, 4)  # 不每幀搶置頂
            now.return_value = 101
            app._tick()
            self.assertEqual(move.call_count, 8)
            render.assert_not_called()
            upload.assert_not_called()
            app.visible = False
            with patch.object(app, '_hide'):
                now.return_value = 102
                app._tick()
            self.assertEqual(move.call_count, 8)


class ModeTests(unittest.TestCase):
    def test_same_mode_toggles_other_mode_preserves_visibility(self):
        for current in ('follow', 'center'):
            for visible in (False, True):
                for requested in ('follow', 'center'):
                    with self.subTest(current=current, visible=visible, requested=requested):
                        app = locator.MouseLocator()
                        app.mode, app.visible = current, visible
                        app.toggle(requested)
                        with patch.object(locator.user32, 'GetCursorPos', return_value=False), \
                                patch.object(app, '_hide'):
                            app._tick()
                        self.assertEqual(app.mode, requested)
                        self.assertEqual(app.visible, not visible if requested == current else visible)

    def test_center_tracks_current_monitor_and_skips_motion_within_monitor(self):
        app = locator.MouseLocator()
        app.mode, app.visible = 'center', True
        cursor = [100, 200]
        def current(point):
            point._obj.x, point._obj.y = cursor
            return True
        first = (0, 0, 1920, 1080)
        second = (-2560, -200, 0, 1240)
        with patch.object(locator.user32, 'GetCursorPos', side_effect=current), \
                patch.object(locator, 'monitor_bounds', side_effect=lambda x, y: second if x < 0 else first), \
                patch.object(app, '_render') as render, \
                patch.object(app, '_keep_topmost') as keep:
            app._tick()
            render.assert_called_once_with(960, 540, first)
            cursor[:] = [1500, 900]
            app._tick()
            self.assertEqual(render.call_count, 1)
            keep.assert_called_once()
            cursor[:] = [-2200, 700]
            app._tick()
            self.assertEqual(render.call_args.args, (-1280, 520, second))
            self.assertEqual(app._last_position, (-1280, 520))
            # 切到跟隨模式：不改顯示狀態，當幀回到游標位置。
            app.toggle('follow')
            app._tick()
            self.assertTrue(app.visible)
            self.assertEqual(render.call_args.args, (-2200, 700, second))

    def test_queued_mode_switches_apply_in_order(self):
        app = locator.MouseLocator()  # follow + hidden
        for mode in ('center', 'center', 'follow', 'follow'):
            app.toggle(mode)
        with patch.object(app, '_hide'):
            app._tick()
        self.assertEqual(app.mode, 'follow')
        self.assertFalse(app.visible)


if __name__ == '__main__':
    unittest.main()
