import ctypes as C
from contextlib import nullcontext
import sys
from unittest import TestCase
from smartgrid.core.models import Rect, ApplicationRef
from smartgrid.platform.windows.api import INPUT, RECT, WINDOWPLACEMENT, MSG, HWND, LPARAM, DWORD, Win32
from smartgrid.platform.windows.backend import WindowsBackend, eligibility, animation_rect
from smartgrid.platform.windows.apps import application_id
from smartgrid.platform.windows.hotkeys import parse_shortcut
from smartgrid.platform.fake import FakeBackend

class PolicyTests(TestCase):
    def test_passive_restore_does_not_request_foreground_activation(self):
        from types import SimpleNamespace
        calls=[]
        backend=WindowsBackend.__new__(WindowsBackend)
        backend.alive=lambda hwnd:True
        backend.api=SimpleNamespace(ShowWindowAsync=lambda h,cmd:calls.append((h,cmd)) or True,
            IsIconic=lambda h:False,IsZoomed=lambda h:False,IsWindowVisible=lambda h:True)
        self.assertTrue(backend.show(42))
        self.assertEqual(calls,[(42,4)])

    def test_showing_a_window_waits_no_longer_than_it_takes(self):
        from types import SimpleNamespace
        import time as clock
        def shown(before, after):
            """The states (iconic, zoomed) before and after the request."""
            state=[before]
            backend=WindowsBackend.__new__(WindowsBackend)
            backend.alive=lambda hwnd:True
            backend.api=SimpleNamespace(ShowWindowAsync=lambda h,cmd:state.__setitem__(0,after) or True,
                IsIconic=lambda h:state[0][0],IsZoomed=lambda h:state[0][1],IsWindowVisible=lambda h:True)
            started=clock.monotonic()
            return backend.show(42),clock.monotonic()-started
        # Minimized while maximized: back maximized, at once.
        done,took=shown((True,False),(False,True))
        self.assertTrue(done);self.assertLess(took,.2)
        done,took=shown((True,False),(False,False))
        self.assertTrue(done);self.assertLess(took,.2)
        # A maximized window to restore, or one still minimized, is waited for.
        done,took=shown((False,True),(False,True))
        self.assertFalse(done);self.assertGreater(took,.4)
        done,took=shown((True,False),(True,False))
        self.assertFalse(done);self.assertGreater(took,.4)

    def test_firefox_and_normal_titles_have_no_substring_filter(self):
        for name in ['MozillaWindowClass', 'Chrome_WidgetWin_1', 'TkTopLevel', 'ConsoleWindowClass']:
            allowed, reason = eligibility(visible=True, cloaked=False, owner=0, style=0x00cf0000, exstyle=0, class_name=name)
            self.assertTrue(allowed, reason)

    def test_popup_and_other_desktop_reasons(self):
        values = dict(visible=True, cloaked=False, owner=0, style=0, exstyle=0, class_name='Normal')
        for key, value in [('cloaked', True), ('owner', 17), ('style', 0x40000000), ('exstyle', 0x80)]:
            allowed, reason = eligibility(**dict(values, **{key:value}))
            self.assertFalse(allowed)
            self.assertTrue(reason)
        self.assertTrue(eligibility(**dict(values, owner=1, exstyle=0x40000))[0])

    def test_native_abi_fixed_width_and_pointer_fields(self):
        self.assertEqual(C.sizeof(DWORD), 4)
        self.assertEqual(C.sizeof(RECT), 16)
        self.assertEqual(C.sizeof(WINDOWPLACEMENT), 44)
        self.assertEqual(C.sizeof(HWND), C.sizeof(C.c_void_p))
        self.assertEqual(C.sizeof(LPARAM), C.sizeof(C.c_void_p))
        self.assertEqual(MSG.wParam.offset, 16 if C.sizeof(HWND) == 8 else 8)

    def test_import_safe_and_clear_platform_failure(self):
        if sys.platform != 'win32':
            with self.assertRaisesRegex(RuntimeError, 'Windows'):
                Win32()

    def test_stable_application_identity(self):
        self.assertEqual(application_id(r'C:\Apps\FIREFOX.EXE'), application_id(r'c:\apps\firefox.exe'))
        self.assertEqual(application_id('host.exe', 'Package!App'), 'aumid:package!app')

    def test_hotkey_parser(self):
        self.assertEqual(parse_shortcut('Ctrl+Alt+Left'), (0x4003, 0x25))
        self.assertEqual(parse_shortcut('Win+Shift+F24'), (0x400c, 0x87))
        with self.assertRaises(ValueError):
            parse_shortcut('Ctrl+Imaginary')

class PlacementTests(TestCase):
    def backend(self):
        backend = WindowsBackend.__new__(WindowsBackend)
        class API:
            physical_coordinates = staticmethod(nullcontext)
            IsIconic = staticmethod(lambda hwnd: False)
            IsZoomed = staticmethod(lambda hwnd: False)
        backend.api = API()
        backend.current = Rect(5, 5, 200, 200)
        backend.window_rect = lambda hwnd: backend.current
        backend.alive = lambda hwnd: True
        backend.min_size = lambda hwnd: (100, 100)
        return backend

    def test_constraint_failure_does_not_force_style(self):
        backend = self.backend()
        backend._place_once = lambda *args: self.fail('Must not attempt constrained placement')
        result = backend.place_result(1, Rect(0, 0, 20, 20))
        self.assertFalse(result.success)
        self.assertIn('minimum', result.reason)
        self.assertEqual(result.attempts, 0)

    def test_effects_end_exactly_and_respect_application_minimums(self):
        source, target = Rect(100, 100, 600, 400), Rect(500, 300, 100, 100)
        for effect in ('crit_damped', 'spring', 'curved', 'linear'):
            self.assertEqual(animation_rect(source, target, 0, effect), source)
            self.assertEqual(animation_rect(source, target, 1, effect), target)
            for frame in range(1, 100):
                rect = animation_rect(source, target, frame / 100, effect, (100, 100))
                self.assertGreaterEqual(rect.width, 100)
                self.assertGreaterEqual(rect.height, 100)
        self.assertNotEqual(animation_rect(source, target, .5, 'curved'), animation_rect(source, target, .5, 'linear'))

    def test_success_and_cancel_use_same_verification(self):
        backend = self.backend()
        def place(hwnd, rect, force=False):
            backend.current = rect
            return True
        backend._place_once = place
        self.assertTrue(backend.place_result(1, Rect(-400, 0, 150, 100)).success)
        self.assertEqual(backend.place_result(1, Rect(0, 0, 150, 100), cancel=lambda:True).reason, 'Cancelled')

    def test_refusing_app_is_bounded_and_reported(self):
        backend = self.backend()
        backend._place_once = lambda hwnd, rect, force=False: True
        result = backend.place_result(1, Rect(0, 0, 150, 100), timeout=.05, retries=20)
        self.assertFalse(result.success)
        self.assertLessEqual(result.attempts, 1)
        self.assertEqual(result.actual, backend.current)

class FakeTests(TestCase):
    def test_restoration_and_handle_reuse(self):
        backend = FakeBackend(apps=[ApplicationRef('firefox', 'Firefox')])
        window = backend.add_window('firefox')
        hwnd = window.ref.hwnd
        before = backend.snapshot(hwnd)
        self.assertTrue(backend.place(hwnd, Rect(0, 0, 500, 500)))
        backend.minimize(hwnd)
        self.assertTrue(backend.restore(hwnd, before))
        self.assertEqual(backend.windows[hwnd].rect, window.rect)
        backend.remove_window(hwnd)
        backend.add_window('firefox', hwnd=hwnd)
        self.assertFalse(backend.restore(hwnd, before))

    def test_launch_can_arrive_late_and_events_stop(self):
        backend = FakeBackend(apps=[ApplicationRef('a', 'Application')])
        events = []
        backend.start_events(events.append)
        backend.auto_launch = False
        self.assertTrue(backend.launch(backend.apps['a']))
        self.assertFalse(backend.windows)
        window = backend.add_window('a')
        self.assertEqual(events[-1]['type'], 'created')
        backend.minimums[window.ref.hwnd] = (400, 300)
        self.assertFalse(backend.place(window.ref.hwnd, Rect(0, 0, 200, 200)))
        backend.stop()
        backend.remove_window(window.ref.hwnd)
        self.assertEqual(len(events), 1)

class OwnerThreadTests(TestCase):
    def transport(self):
        import queue
        import threading
        from smartgrid.platform.windows.api import MSG
        class API:
            def __init__(self):
                self.messages = queue.Queue()
                self.owners = []
                self.hotkeys = {}
            physical_coordinates = staticmethod(nullcontext)
            GetCurrentThreadId = staticmethod(threading.get_ident)
            GetModuleHandleW = staticmethod(lambda name: 1)
            RegisterClassExW = staticmethod(lambda wc: 1)
            CreateWindowExW = staticmethod(lambda *args: 0x123456789)
            DefWindowProcW = staticmethod(lambda *args: 0)
            UnregisterClassW = staticmethod(lambda *args: 1)
            TranslateMessage = DispatchMessageW = staticmethod(lambda *args: 1)
            def check(self, result, name):
                if not result:
                    raise RuntimeError(name)
                return result
            def DestroyWindow(self, hwnd):
                self.owners.append(('destroy', threading.get_ident(), hwnd))
                return 1
            def PostThreadMessageW(self, thread_id, message, wp, lp):
                self.messages.put((message, wp, lp))
                return 1
            def GetMessageW(self, pointer, hwnd, lo, hi):
                message, wp, lp = self.messages.get(timeout=2)
                if message == 0x12:
                    return 0
                native = C.cast(pointer, C.POINTER(MSG)).contents
                native.message, native.wParam, native.lParam = message, wp, lp
                return 1
            def RegisterHotKey(self, hwnd, identifier, modifiers, key):
                self.owners.append(('register', threading.get_ident(), identifier))
                if key == ord('X'):
                    return 0
                self.hotkeys[identifier] = (modifiers, key)
                return 1
            def UnregisterHotKey(self, hwnd, identifier):
                self.owners.append(('unregister', threading.get_ident(), identifier))
                self.hotkeys.pop(identifier, None)
                return 1
        return API()

    def test_hotkey_conflicts_callback_and_cleanup_stay_on_owner(self):
        import threading
        from smartgrid.platform.windows.hotkeys import HotkeyManager
        api = self.transport()
        callback = threading.Event()
        actions = []
        def handle(action):
            actions.append(action)
            callback.set()
        manager = HotkeyManager(handle, api)
        try:
            conflicts = manager.register({'left':'Ctrl+Left', 'bad':'Ctrl+X', 'duplicate':'Ctrl+Left'})
            self.assertEqual(set(conflicts), {'bad', 'duplicate'})
            api.PostThreadMessageW(manager.thread_id, 0x312, 1, 0)
            self.assertTrue(callback.wait(1))
            self.assertEqual(actions, ['left'])
            self.assertFalse(manager.process_message(0x312, 999, 0))
        finally:
            manager.stop()
        manager.stop()
        self.assertFalse(api.hotkeys)
        self.assertFalse(manager.thread.is_alive())
        self.assertEqual({operation[1] for operation in api.owners}, {manager.thread_id})
        self.assertEqual(api.owners[-1][2], 0x123456789)

    def test_owner_callback_failure_is_propagated_without_killing_pump(self):
        from smartgrid.platform.windows.messages import MessageThread
        owner = MessageThread(self.transport())
        try:
            with self.assertRaisesRegex(ValueError, 'input'):
                owner.call(lambda: (_ for _ in ()).throw(ValueError('input')))
            self.assertEqual(owner.call(lambda: 42), 42)
        finally:
            owner.stop()

class DiscoveryTests(TestCase):
    def backend(self):
        from types import SimpleNamespace
        from unittest.mock import Mock
        backend=WindowsBackend.__new__(WindowsBackend)
        backend._generations={}
        backend._generation_counter=0
        backend._discovery_records={}
        from smartgrid.platform.windows.virtual_desktops import VirtualDesktops
        backend.virtual_desktops=VirtualDesktops()
        backend.desktop_id=None
        backend._monitor_ids={1:'display'}
        backend._monitor_areas={1:Rect(0,0,1920,1080)}
        backend.visible=set(range(1001,1011))
        backend.handles=list(range(1,1011))
        def enumerate_windows(callback,data):
            for hwnd in backend.handles:
                callback(hwnd,data)
            return True
        def pid(hwnd,pointer):
            pointer._obj.value=999999
            return 1
        def class_name(hwnd,buffer,length):
            buffer.value='NormalApp'
            return 9
        def title(hwnd,buffer,length):
            buffer.value='Window'
            return 6
        backend.api=SimpleNamespace(physical_coordinates=nullcontext,EnumWindows=enumerate_windows,
            GetWindowThreadProcessId=pid,IsWindowVisible=lambda h:h in backend.visible,
            GetClassNameW=class_name,GetWindowLong=lambda h,i:0x00cf0000 if i==-16 else 0,
            GetWindow=lambda h,c:0,GetWindowTextLengthW=lambda h:6,GetWindowTextW=title,
            MonitorFromWindow=lambda h,c:1,IsIconic=lambda h:False,IsZoomed=lambda h:False,
            check=lambda value,op:None)
        backend.catalogue=SimpleNamespace(process_identity=Mock(return_value=(ApplicationRef('app','App'),'creation')))
        backend._attribute=lambda *args:0
        backend.window_rect=lambda h:Rect(10,10,600,400)
        return backend

    def test_hidden_helpers_are_skipped_and_process_queried_once_per_scan(self):
        backend=self.backend()
        windows=backend.discover_windows()
        self.assertEqual(len(windows),10)
        self.assertTrue(all(w.eligible for w in windows))
        backend.catalogue.process_identity.assert_called_once_with(999999)
        backend.discover_windows()
        self.assertEqual(backend.catalogue.process_identity.call_count,2)

    def test_previously_visible_app_remains_tracked_when_hidden(self):
        backend=self.backend()
        original=backend.discover_windows()[0]
        backend.visible.remove(original.ref.hwnd)
        hidden=next(w for w in backend.discover_windows() if w.ref.hwnd==original.ref.hwnd)
        self.assertEqual(hidden.ref,original.ref)
        self.assertFalse(hidden.eligible)
        self.assertEqual(hidden.exclusion_reason,'Not visible')


class AccentTests(TestCase):
    def test_registry_accent_is_abgr(self):
        from smartgrid.platform.windows.backend import abgr_to_hex
        self.assertEqual(abgr_to_hex(0xffd77800),'#0078d7')


class StackAboveTests(TestCase):
    def backend(self, above):
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        calls = []
        backend.api = SimpleNamespace(GetWindow=lambda hwnd, cmd: above,
                                      SetWindowPos=lambda *args: calls.append(args) or 1)
        return backend, calls

    def test_outline_already_above_its_window_is_not_raised_over_other_windows(self):
        backend, calls = self.backend(above=50)
        self.assertTrue(backend.stack_above(50, 10))
        self.assertEqual(calls, [])

    def test_outline_is_inserted_just_below_the_window_covering_its_target(self):
        backend, calls = self.backend(above=70)
        backend.stack_above(50, 10)
        self.assertEqual(calls[0][1], 70)


class GestureKindTests(TestCase):
    def kind(self, point, hit=1, pressed=True, dpi=96, told=None):
        """The kind of a gesture started on a 496x450 window at 1032,930."""
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        backend.window_rect = lambda hwnd: Rect(1032, 930, 496, 450)
        backend.mouse_down = lambda: pressed
        def cursor(pointer):
            pointer._obj.x, pointer._obj.y = point
            return 1
        def answer(hwnd, message, w, l, flags, timeout, result):
            result._obj.value = hit
            return 1
        backend.api = SimpleNamespace(GetCursorPos=cursor, SendMessageTimeoutW=answer, GetDpiForWindow=lambda h: dpi,
                                      physical_coordinates=nullcontext)
        return backend.gesture_kind(1, told)

    def test_title_bar_drawn_by_the_application_is_moved(self):
        self.assertEqual(self.kind((1200, 945)), 'move')
        self.assertEqual(self.kind((1200, 1100)), 'move')

    def test_edge_or_keyboard_gesture_stays_unknown(self):
        self.assertIsNone(self.kind((1200, 945), pressed=False))
        self.assertIsNone(self.kind((1280, 1155), pressed=False))
        for point in ((1200, 936), (1038, 1100), (1521, 1100), (1200, 1374)):
            self.assertIsNone(self.kind(point), point)
        self.assertIsNone(self.kind((1200, 945), dpi=192))
        # The size grip of a status bar.
        self.assertIsNone(self.kind((1510, 1362)))
        self.assertEqual(self.kind((1510, 1300)), 'move');self.assertEqual(self.kind((1400, 1362)), 'move')

    def test_button_is_taken_as_it_was_when_the_gesture_started(self):
        self.assertEqual(self.kind((1200, 945), pressed=False, told=True), 'move')
        self.assertIsNone(self.kind((1200, 945), pressed=True, told=False))

    def test_native_title_bar_and_borders_are_told_as_before(self):
        self.assertEqual(self.kind((1200, 936), hit=2, pressed=False), 'move')
        self.assertEqual(self.kind((1031, 1100), hit=10), 'resize')


class BringToFrontTests(TestCase):
    def backend(self, order, topmost=(), foreground=0, accepts=True, hung=False, switch=True):
        """order: the windows front to back."""
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        state = {'foreground': foreground, 'calls': []}
        def foreground_call(name, works):
            def call(hwnd, *args):
                state['calls'].append(name)
                if works: state['foreground'] = hwnd
                return works
            return call
        backend.api = SimpleNamespace(
            GetWindow=lambda h, c: order[order.index(h)-1] if order.index(h) else None,
            GetWindowLong=lambda h, i: 8 if h in topmost else 0,
            IsWindow=lambda h: 1, IsHungAppWindow=lambda h: hung,
            GetForegroundWindow=lambda: state['foreground'],
            SendInput=lambda count, pointer, size: state.setdefault('inputs', []).append((count, size)) or 1,
            SetForegroundWindow=foreground_call('set', accepts),
            SwitchToThisWindow=foreground_call('switch', switch),
            SetWindowPos=lambda h, after, *rest: state['calls'].append((after.value, rest[-1])) or 1)
        return backend, state

    def test_windows_above_stop_at_the_always_on_top_ones(self):
        backend, _ = self.backend([1, 2, 3, 4], topmost={1})
        self.assertEqual(backend.windows_above(4), [3, 2])
        self.assertEqual(backend.windows_above(2), [])
        self.assertEqual(backend.windows_above(1), [])

    def test_foreground_is_asked_after_a_null_mouse_input(self):
        self.assertEqual(C.sizeof(INPUT), 40 if C.sizeof(C.c_void_p) == 8 else 28)
        self.assertEqual(bytes(INPUT()), bytes(C.sizeof(INPUT)))  # INPUT_MOUSE, no move, no button
        backend, state = self.backend([2, 1], foreground=2)
        backend.activate(1)
        self.assertEqual(state['inputs'], [(1, C.sizeof(INPUT))])
        backend, state = self.backend([2, 1], foreground=1)
        backend.activate(1)
        self.assertNotIn('inputs', state)

    def test_activation_falls_back_when_windows_refuses_the_foreground(self):
        backend, state = self.backend([2, 1], foreground=2)
        self.assertTrue(backend.activate(1)); self.assertEqual(state['calls'], ['set'])
        backend, state = self.backend([2, 1], foreground=2, accepts=False)
        self.assertTrue(backend.activate(1)); self.assertEqual(state['calls'], ['set', 'switch'])
        backend, state = self.backend([2, 1], foreground=2, accepts=False, switch=False)
        self.assertFalse(backend.activate(1))
        backend, state = self.backend([2, 1], foreground=1)
        self.assertTrue(backend.activate(1)); self.assertEqual(state['calls'], [])

    def test_raising_never_leaves_a_window_always_on_top_nor_activates_it(self):
        backend, state = self.backend([2, 1], foreground=2)
        self.assertTrue(backend.raise_window(1))
        unsigned = 2 ** (8 * C.sizeof(C.c_void_p))
        self.assertEqual([c[0] for c in state['calls']], [unsigned-1, unsigned-2])
        for _, flags in state['calls']:
            self.assertEqual(flags & 0x13, 0x13)
        self.assertEqual(state['foreground'], 2)

    def test_window_minimized_while_maximized_is_made_foreground_before_it_is_restored(self):
        for flags, iconic, expected in ((2, True, ['set', 9]), (0, True, []), (2, False, [])):
            backend, state = self.backend([2, 1], foreground=2)
            shown = {'iconic': iconic}
            def placement(hwnd, pointer):
                C.cast(pointer, C.POINTER(WINDOWPLACEMENT)).contents.flags = flags
                return 1
            def show(hwnd, command):
                state['calls'].append(command);shown['iconic'] = False
            backend.api.GetWindowPlacement, backend.api.ShowWindowAsync = placement, show
            backend.api.IsIconic = lambda h: shown['iconic']
            backend.api.IsZoomed = lambda h: not shown['iconic']
            self.assertEqual(backend.recall_maximized(1), bool(expected))
            self.assertEqual(state['calls'], expected)

    def test_a_hung_or_always_on_top_window_is_left_alone(self):
        backend, state = self.backend([2, 1], foreground=2, hung=True)
        self.assertFalse(backend.activate(1)); self.assertFalse(backend.raise_window(1))
        backend, state2 = self.backend([2, 1], topmost={1})
        self.assertFalse(backend.raise_window(1))
        self.assertEqual(state['calls'] + state2['calls'], [])


class ForcedResizeTests(TestCase):
    def test_fixed_size_window_gets_a_resizable_frame(self):
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        styles, calls = {'value': 0x00C00000 | 0x01000000}, []
        backend.api = SimpleNamespace(GetWindowLong=lambda hwnd, index: styles['value'],
                                      SetWindowLong=lambda hwnd, index, value: styles.update(value=value),
                                      SetWindowPos=lambda *args: calls.append(args) or 1)
        self.assertTrue(backend.force_resizable(10))
        self.assertTrue(styles['value'] & 0x00040000)
        self.assertFalse(styles['value'] & 0x01000000)
        self.assertEqual(calls[0][-1] & 0x0020, 0x0020)
        self.assertFalse(backend.force_resizable(10))

    def unforcing(self, style, hung=False, forced=True, alive=True):
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        styles, calls = {'value': style}, []
        backend.alive = lambda hwnd: alive
        if forced: backend._forced = {10}
        backend.api = SimpleNamespace(GetWindowLong=lambda hwnd, index: styles['value'],
                                      SetWindowLong=lambda hwnd, index, value: styles.update(value=value),
                                      SetWindowPos=lambda *args: calls.append(args) or 1,
                                      IsHungAppWindow=lambda hwnd: hung)
        return backend, styles, calls

    def test_unforce_clears_only_the_frame_it_added(self):
        # Visible, captioned, minimize box: styles the window changed itself stay.
        backend, styles, calls = self.unforcing(0x10C40000 | 0x00020000)
        self.assertTrue(backend.unforce(10, {'style': 0x00C00000}))
        self.assertEqual(styles['value'], 0x10C00000 | 0x00020000)
        # SWP_ASYNCWINDOWPOS|SWP_FRAMECHANGED|SWP_NOMOVE|SWP_NOSIZE|SWP_NOZORDER|SWP_NOACTIVATE, nothing else.
        self.assertEqual([call[-1] for call in calls], [0x4000 | 0x0020 | 0x0002 | 0x0001 | 0x0004 | 0x0010])
        self.assertEqual(backend._forced, set())
        self.assertFalse(backend.unforce(10, {'style': 0x00C00000}))
        self.assertEqual(len(calls), 1)

    def test_only_a_frame_actually_added_is_recorded_and_taken_back(self):
        # Fixed-size: forced, recorded, then unforced once.
        backend, styles, calls = self.unforcing(0x10C00000, forced=False)
        self.assertTrue(backend.force_resizable(10))
        self.assertEqual(backend._forced, {10})
        self.assertTrue(backend.unforce(10, {'style': 0x00C00000}))
        self.assertEqual((styles['value'], backend._forced), (0x10C00000, set()))
        # Resizable but maximized: its style is changed, no frame is added.
        backend, styles, calls = self.unforcing(0x10C40000 | 0x01000000, forced=False)
        self.assertTrue(backend.force_resizable(10))
        self.assertFalse(getattr(backend, '_forced', set()))
        # Resizable, not recorded: left alone whatever the snapshot says.
        backend, styles, calls = self.unforcing(0x10C40000, forced=False)
        self.assertFalse(backend.unforce(10, {'style': 0x00C00000}))
        self.assertEqual((styles['value'], calls), (0x10C40000, []))

    def test_a_window_that_does_not_answer_keeps_its_record(self):
        backend, styles, calls = self.unforcing(0x10C40000, hung=True)
        self.assertFalse(backend.unforce(10, {'style': 0x00C00000}))
        self.assertEqual((styles['value'], calls, backend._forced), (0x10C40000, [], {10}))
        backend, styles, calls = self.unforcing(0x10C40000, alive=False)
        self.assertFalse(backend.unforce(10, {'style': 0x00C00000}))
        self.assertEqual((calls, backend._forced), ([], set()))

    def test_unforce_leaves_windows_it_did_not_force(self):
        for style, snapshot, hung in ((0x10C40000, {'style': 0x00C40000}, False),  # resizable before tiling
                                      (0x10C00000, {'style': 0x00C00000}, False),  # never forced
                                      (0x10C40000, {}, False), (0x10C40000, {'rect': None}, False),
                                      (0x10C40000, {'style': 0x00C00000}, True)):  # does not answer
            backend, styles, calls = self.unforcing(style, hung)
            self.assertFalse(backend.unforce(10, snapshot))
            self.assertEqual((styles['value'], calls), (style, []))


class ForcedPlacementFlagTests(TestCase):
    def test_forced_placement_skips_minimum_size_enforcement(self):
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        calls = []
        backend._raw_rect = backend.window_rect = lambda hwnd: Rect(0, 0, 800, 600)
        backend.api = SimpleNamespace(SetWindowPos=lambda *args: calls.append(args) or 1, IsHungAppWindow=lambda hwnd: 0)
        backend._place_once(10, Rect(0, 0, 300, 200), force=True)
        backend._place_once(10, Rect(0, 0, 300, 200))
        self.assertTrue(calls[0][-1] & 0x0400)
        self.assertFalse(calls[0][-1] & 0x4000)
        self.assertFalse(calls[1][-1] & 0x0400)


class ForceFitTests(TestCase):
    def test_window_that_grows_back_is_corrected_by_its_overshoot(self):
        from types import SimpleNamespace
        backend = WindowsBackend.__new__(WindowsBackend)
        state = {'outer': Rect(0, 0, 520, 420)}
        # The visible frame is 8 px inside the outer rectangle, and the client
        # adds 20 px to whatever width it is given, once.
        backend._raw_rect = lambda hwnd: state['outer']
        backend.window_rect = lambda hwnd: Rect(state['outer'].x + 8, state['outer'].y, state['outer'].width - 16, state['outer'].height - 8)
        def set_pos(hwnd, after, x, y, w, h, flags):
            state['outer'] = Rect(x, y, w, h)
            return 1
        backend.api = SimpleNamespace(IsHungAppWindow=lambda hwnd: 0, SetWindowPos=set_pos,
                                      MoveWindow=lambda hwnd, x, y, w, h, repaint: set_pos(hwnd, None, x, y, w, h, 0))
        tile = Rect(100, 50, 400, 300)
        self.assertEqual(backend._force_fit(10, tile), tile)

class SurfaceRealignTests(TestCase):
    PARENT, ORIGIN = 10, (300, 200)

    def backend(self, children, exstyle=0, iconic=False):
        """children: {hwnd: (class name, screen left, screen top)}."""
        backend = WindowsBackend.__new__(WindowsBackend)
        moves = []
        class API:
            physical_coordinates = staticmethod(nullcontext)
            @staticmethod
            def FindWindowExW(parent, after, name, title):
                order = [h for h in children if children[h][0] == name]
                rest = order[order.index(after) + 1:] if after in order else ([] if after else order)
                return rest[0] if rest else None
            IsIconic = staticmethod(lambda hwnd: iconic)
            GetAncestor = staticmethod(lambda hwnd, kind: self.PARENT if kind == 1 else 0)
            GetWindowLong = staticmethod(lambda hwnd, index: exstyle if index == -20 else 0)
            @staticmethod
            def GetWindowRect(hwnd, rect):
                rect._obj.left, rect._obj.top = children[hwnd][1:]
                rect._obj.right, rect._obj.bottom = rect._obj.left + 800, rect._obj.top + 600
                return True
            @staticmethod
            def ClientToScreen(hwnd, point):
                point._obj.x, point._obj.y = point._obj.x + self.ORIGIN[0], point._obj.y + self.ORIGIN[1]
                return True
            @staticmethod
            def SetWindowPos(*args):
                moves.append(args)
                return True
        backend.api = API()
        return backend, moves

    def test_an_offset_chromium_surface_goes_back_to_its_parent_origin(self):
        backend, moves = self.backend({21: ('Intermediate D3D Window', 300 + 384, 200 + 174)})
        with self.assertLogs('smartgrid.platform.windows.backend', level='INFO') as logs:
            self.assertEqual(backend.realign_surfaces(1), 1)
        # SWP_ASYNCWINDOWPOS|SWP_NOSIZE|SWP_NOZORDER|SWP_NOACTIVATE
        self.assertEqual(moves, [(21, None, 0, 0, 0, 0, 0x4015)])
        self.assertEqual(len(logs.output), 1)
        self.assertIn('(384, 174)', logs.output[0])
        # Still offset on the next beat (asynchronous): asked again once a
        # second at most, logged once.
        with self.assertNoLogs('smartgrid.platform.windows.backend', level='INFO'):
            backend.realign_surfaces(1)
            self.assertEqual(len(moves), 1)
            backend._surface_offsets[21] = (backend._surface_offsets[21][0], backend._surface_offsets[21][1] - 1)
            backend.realign_surfaces(1)
        self.assertEqual(len(moves), 2)

    def test_a_minimized_window_is_left_alone(self):
        backend, moves = self.backend({21: ('Intermediate D3D Window', 684, 374)}, iconic=True)
        self.assertEqual(backend.realign_surfaces(1), 0)
        self.assertEqual(moves, [])

    def test_an_aligned_surface_is_left_alone_and_nothing_is_logged(self):
        backend, moves = self.backend({21: ('Intermediate D3D Window', 300, 200)})
        with self.assertNoLogs('smartgrid.platform.windows.backend', level='DEBUG'):
            self.assertEqual(backend.realign_surfaces(1), 0)
        self.assertEqual(moves, [])

    def test_children_of_another_class_are_ignored(self):
        backend, moves = self.backend({21: ('Chrome_RenderWidgetHostHWND', 684, 374), 22: ('Intermediate D3D Window 2', 684, 374)})
        self.assertEqual(backend.realign_surfaces(1), 0)
        self.assertEqual(moves, [])

    def test_a_right_to_left_parent_is_skipped(self):
        backend, moves = self.backend({21: ('Intermediate D3D Window', 684, 374)}, exstyle=0x00400000)
        self.assertEqual(backend.realign_surfaces(1), 0)
        self.assertEqual(moves, [])

    def test_errors_never_escape(self):
        backend, moves = self.backend({21: ('Intermediate D3D Window', 684, 374)})
        backend.api.SetWindowPos = lambda *args: 1 / 0
        with self.assertLogs('smartgrid.platform.windows.backend', level='DEBUG'):
            self.assertEqual(backend.realign_surfaces(1), 0)

    def test_a_successful_placement_and_a_clamp_realign_the_surfaces(self):
        backend, moves = self.backend({})
        seen = []
        backend.realign_surfaces = seen.append
        backend.api.IsIconic = backend.api.IsZoomed = lambda hwnd: False
        backend.current = Rect(5, 5, 200, 200)
        backend.window_rect = lambda hwnd: backend.current
        backend.alive = lambda hwnd: True
        backend.min_size = lambda hwnd: (100, 100)
        backend._place_once = lambda hwnd, rect, force=False: setattr(backend, 'current', rect) or True
        self.assertTrue(backend.place_result(7, Rect(0, 0, 150, 100)).success)
        self.assertEqual(seen, [7])
        self.assertFalse(backend.place_result(7, Rect(0, 0, 20, 20)).success)
        self.assertEqual(seen, [7])
        backend.clamp(8, Rect(0, 0, 300, 300))
        self.assertEqual(seen, [7, 8])
