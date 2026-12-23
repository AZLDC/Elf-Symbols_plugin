import importlib.util
from pathlib import Path
import unittest
from unittest.mock import patch

import plugin_runtime as runtime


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

    def test_alt_sequence_is_cancelled(self):
        for name in ('alt', 'left alt', 'right alt'):
            self.setUp()
            self.scroll(0)
            self.scroll(.1)
            self.assertFalse(self.key(name, .2))
            self.assertFalse(self.key(name, .21))

    def test_alt_without_sequence_or_after_timeout_does_not_select_mode(self):
        self.assertFalse(self.key('alt', 0))
        self.key('alt', .01, 'up')
        self.scroll(.1)
        self.scroll(.2)
        self.assertFalse(self.key('alt', 1.2))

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
        spec = runtime._read_spec(Path(locator.__file__))
        for elapsed, expected in ((.8, 'follow'), (1.0, 'follow'), (1.01, False)):
            for sequence in (locator.Sequence(), runtime.ShortcutSequence(spec['hotkeys'], spec['timeout'])):
                with self.subTest(sequence=type(sequence).__name__, elapsed=elapsed):
                    self.sequence = sequence
                    self.scroll(0)
                    self.scroll(.4)
                    self.assertEqual(self.key('ctrl', elapsed), expected)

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
    def test_center_mode_connects_left_right_and_bottom_but_keeps_top_gap(self):
        for bounds in ((0, 0, 1920, 1080), (-2560, -200, 0, 1240)):
            l, t, r, b = bounds
            x, y = (l+r)//2, (t+b)//2
            top, bottom, left, right = locator.marker_rects(x, y, bounds, mode='center')
            self.assertEqual(top, locator.marker_rects(x, y, bounds)[0])
            self.assertEqual(top[1]+top[3], y-locator.GAP)
            self.assertEqual(left[0]+left[2], x)
            self.assertEqual(right[0], x)
            self.assertEqual((left[1], left[3]), (right[1], right[3]))
            self.assertEqual(bottom[1], left[1]+left[3])  # 接到橫線下緣，不重疊加深透明度
            self.assertEqual(bottom[1]+bottom[3], b)
            self.assertEqual(bottom[0], x-locator.ARM_WIDTH//2)

    def test_follow_mode_explicitly_preserves_all_four_gaps(self):
        bounds = (0, 0, 1920, 1080)
        self.assertEqual(locator.marker_rects(960, 540, bounds, mode='follow'),
                         locator.marker_rects(960, 540, bounds))
        top, bottom, left, right = locator.marker_rects(960, 540, bounds, mode='follow')
        self.assertEqual(bottom[1], 540+locator.GAP)
        self.assertEqual(left[0]+left[2], 960-locator.GAP)
        self.assertEqual(right[0], 960+locator.GAP)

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
                patch.object(locator, 'position_windows', create=True), \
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
                patch.object(locator, 'position_windows', create=True) as move, \
                patch.object(app, '_render') as render, \
                patch.object(locator, 'upload_markers') as upload, \
                patch.object(locator.time, 'monotonic', return_value=100) as now:
            app._tick()
            self.assertEqual(move.call_count, 1)
            positions, flags = move.call_args.args
            self.assertEqual(positions, [(h, 0, 0, 0, 0) for h in app.windows])
            self.assertEqual(flags & (0x0001 | 0x0002 | 0x0010), 0x0013)
            self.assertEqual(flags & 0x0040, 0)  # 不改顯示狀態
            now.return_value = 100.01
            app._tick()
            self.assertEqual(move.call_count, 1)  # 不每幀搶置頂
            now.return_value = 101
            app._tick()
            self.assertEqual(move.call_count, 2)
            render.assert_not_called()
            upload.assert_not_called()
            app.visible = False
            with patch.object(app, '_hide'):
                now.return_value = 102
                app._tick()
            self.assertEqual(move.call_count, 2)


class BatchPositionTests(unittest.TestCase):
    def test_center_render_uses_connected_regions_without_rebuilding_pixels(self):
        app = locator.MouseLocator()
        app.mode = 'center'
        app.windows = [1, 2, 3, 4]
        app._surface_size = (1920, 1080)
        with patch.object(locator.gdi32, 'CreateRectRgn', return_value=201) as region, \
                patch.object(locator.user32, 'SetWindowRgn', return_value=1), \
                patch.object(locator, 'position_windows'), \
                patch.object(locator, 'upload_markers') as upload:
            app._render(960, 540, (0, 0, 1920, 1080))
            calls = [c.args for c in region.call_args_list]
            half = locator.ARM_WIDTH//2
            self.assertEqual(calls[0], (0, 0, locator.ARM_WIDTH, 540-locator.GAP))
            self.assertEqual(calls[1], (0, 540-half+locator.ARM_WIDTH, locator.ARM_WIDTH, 1080))
            self.assertEqual(calls[2], (0, 0, 960, locator.ARM_WIDTH))
            self.assertEqual(calls[3], (960, 0, 1920, locator.ARM_WIDTH))
            upload.assert_not_called()

    def test_clip_failure_releases_only_regions_not_owned_by_windows(self):
        for creations, assignments, deleted in (
            ([201, 0], [], [201]),
            ([201, 202, 203, 204], [1, 0], [202, 203, 204]),
        ):
            with self.subTest(creations=creations):
                app = locator.MouseLocator()
                app.windows = [1, 2, 3, 4]
                app._surface_size = (1920, 1080)
                with patch.object(locator.gdi32, 'CreateRectRgn', side_effect=creations), \
                        patch.object(locator.user32, 'SetWindowRgn', side_effect=assignments), \
                        patch.object(locator.gdi32, 'DeleteObject') as delete, \
                        patch.object(locator, 'position_windows', create=True) as move:
                    with self.assertRaises(OSError):
                        app._render(500, 400, (0, 0, 1920, 1080))
                    self.assertEqual([c.args[0] for c in delete.call_args_list], deleted)
                    move.assert_not_called()

    def test_all_four_positions_commit_once_using_latest_batch_handle(self):
        positions = [(h, h*10, h*20, 7, 1080) for h in (1, 2, 3, 4)]
        with patch.object(locator.user32, 'BeginDeferWindowPos', return_value=100, create=True) as begin, \
                patch.object(locator.user32, 'DeferWindowPos', side_effect=[101, 102, 103, 104], create=True) as defer, \
                patch.object(locator.user32, 'EndDeferWindowPos', return_value=True, create=True) as end, \
                patch.object(locator.user32, 'SetWindowPos') as individual:
            locator.position_windows(positions, 0x0051)
            begin.assert_called_once_with(4)
            self.assertEqual([c.args[0] for c in defer.call_args_list], [100, 101, 102, 103])
            self.assertEqual([c.args[1] for c in defer.call_args_list], [1, 2, 3, 4])
            self.assertEqual([c.args[3:7] for c in defer.call_args_list], [p[1:] for p in positions])
            end.assert_called_once_with(104)
            individual.assert_not_called()

    def test_failed_begin_or_defer_never_commits_a_partial_frame(self):
        for begin_result, defer_result in ((0, 10), (10, 0)):
            with self.subTest(begin=begin_result, defer=defer_result), \
                    patch.object(locator.user32, 'BeginDeferWindowPos', return_value=begin_result, create=True), \
                    patch.object(locator.user32, 'DeferWindowPos', return_value=defer_result, create=True), \
                    patch.object(locator.user32, 'EndDeferWindowPos', create=True) as end, \
                    patch.object(locator.user32, 'SetWindowPos') as individual:
                with self.assertRaises(OSError):
                    locator.position_windows([(1, 0, 0, 7, 1080)], 0x0051)
                end.assert_not_called()
                individual.assert_not_called()

    def test_failed_commit_is_reported_without_individual_fallback(self):
        with patch.object(locator.user32, 'BeginDeferWindowPos', return_value=10, create=True), \
                patch.object(locator.user32, 'DeferWindowPos', return_value=11, create=True), \
                patch.object(locator.user32, 'EndDeferWindowPos', return_value=False, create=True), \
                patch.object(locator.user32, 'SetWindowPos') as individual:
            with self.assertRaises(OSError):
                locator.position_windows([(1, 0, 0, 7, 1080)], 0x0051)
            individual.assert_not_called()

    def test_render_prepares_all_clips_without_redraw_then_moves_all_arms(self):
        app = locator.MouseLocator()
        app.windows = [1, 2, 3, 4]
        app._surface_size = (1920, 1080)
        events = []
        with patch.object(locator.gdi32, 'CreateRectRgn', side_effect=[201, 202, 203, 204]), \
                patch.object(locator.user32, 'SetWindowRgn', side_effect=lambda h, r, redraw: events.append(('clip', h, redraw)) or 1), \
                patch.object(locator, 'position_windows', side_effect=lambda positions, flags: events.append(('batch', positions)), create=True), \
                patch.object(locator.user32, 'SetWindowPos', return_value=True) as individual:
            app._render(500, 400, (0, 0, 1920, 1080))
            self.assertEqual(events[:4], [('clip', h, False) for h in app.windows])
            self.assertEqual(events[4][0], 'batch')
            self.assertEqual([p[0] for p in events[4][1]], app.windows)
            individual.assert_not_called()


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

    def test_temporary_center_stays_on_captured_monitor_until_return_to_follow(self):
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
            self.assertEqual(render.call_count, 1)
            self.assertEqual(app._last_position, (960, 540))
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
