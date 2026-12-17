from __future__ import annotations
import ctypes as C
from dataclasses import dataclass, replace
import logging
import math
import os
import queue
import threading
import time
from functools import wraps
from smartgrid.core.models import Rect, Display, WindowRef, WindowRecord
from smartgrid.core.exclusions import excluded_class
from .api import Win32, RECT, POINT, INPUT, DWORD, UINT, BOOL, MONITORINFOEX, DISPLAY_DEVICE, MONITORPROC, ENUMPROC, WINDOWPLACEMENT, MINMAXINFO, ULONG_PTR, WINEVENTPROC
from .apps import AppCatalogue
from .messages import MessageThread
from .virtual_desktops import VirtualDesktops,scoped_display

log = logging.getLogger(__name__)

@dataclass(frozen=True)
class PlacementResult:
    success: bool
    requested: Rect
    actual: Rect | None
    attempts: int
    reason: str = ''


# The child window Chromium-based applications (Chrome, Edge, Teams, VS Code,
# Electron) render through.
CHROMIUM_SURFACE_CLASS = 'Intermediate D3D Window'

def physical(method):
    @wraps(method)
    def wrapped(self, *args, **kwargs):
        with self.api.physical_coordinates():
            return method(self, *args, **kwargs)
    return wrapped


def rect_from_native(rect):
    return Rect(rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top)


def eligibility(*, visible, cloaked, owner, style, exstyle, class_name, own_process=False):
    """Structural policy: titles and legitimate application classes are not filters."""
    if own_process:
        return False, 'SmartGrid interface'
    if not visible:
        return False, 'Not visible'
    if cloaked:
        return False, 'Cloaked or on another Windows virtual desktop'
    if style & 0x40000000:
        return False, 'Child window'
    if exstyle & 0x08000000:
        return False, 'Does not activate'
    if exstyle & 0x80 and not exstyle & 0x40000:
        return False, 'Tool window'
    if owner and not exstyle & 0x40000:
        return False, 'Owned popup'
    if excluded_class(class_name):
        return False, 'Windows desktop or shell surface'
    return True, ''

def animation_rect(source, target, progress, effect='crit_damped', minimum=(1, 1)):
    """Physical-coordinate animation frame; its final frame equals the requested tile."""
    t = max(0.0, min(1.0, float(progress)))
    if t in (0.0, 1.0):
        return source if t == 0.0 else target
    if effect == 'spring':
        response = lambda p: 1 - math.exp(-5 * p) * (math.cos(10 * p) + .5 * math.sin(10 * p))
        ease = response(t) / response(1)
    elif effect == 'crit_damped':
        response = lambda p: 1 - math.exp(-10 * p) * (1 + 10 * p)
        ease = response(t) / response(1)
    elif effect in ('curved', 'curve'):
        ease = .5 * (1 - math.cos(math.pi * t))
    else:
        ease = t
    values = [round(a + (b - a) * ease) for a, b in zip((source.x, source.y, source.width, source.height), (target.x, target.y, target.width, target.height))]
    if effect in ('curved', 'curve'):
        dx, dy = target.x - source.x, target.y - source.y
        distance = math.hypot(dx, dy)
        if distance:
            arc = math.sin(math.pi * t) * min(64, distance * .12)
            values[0] += round(-dy / distance * arc)
            values[1] += round(dx / distance * arc)
    values[2], values[3] = max(minimum[0], values[2]), max(minimum[1], values[3])
    return Rect(*values)


def abgr_to_hex(value):
    """Registry accent DWORD (0xAABBGGRR) to #rrggbb."""
    return f'#{value & 0xff:02x}{(value >> 8) & 0xff:02x}{(value >> 16) & 0xff:02x}'


def accent_from_registry():
    try:
        import winreg
    except ImportError:
        return None
    for path, name in ((r'Software\Microsoft\Windows\DWM', 'AccentColor'),
                       (r'Software\Microsoft\Windows\CurrentVersion\Explorer\Accent', 'AccentColorMenu')):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
                value, kind = winreg.QueryValueEx(key, name)
            if kind == winreg.REG_DWORD:
                return abgr_to_hex(value)
        except OSError:
            continue
    return None


class WindowsBackend:
    capabilities = {'physical_coordinates': True, 'win_events': True, 'virtual_desktops': 'IVirtualDesktopManager; independent groups per desktop and display', 'native_border': 'Windows 11 DWM border color', 'window_constraints': True}

    def __init__(self, api=None):
        self.api = api or Win32()
        if self.api.SetProcessDpiAwarenessContext:
            # ERROR_ACCESS_DENIED means the manifest/Qt already fixed awareness.
            self.api.SetProcessDpiAwarenessContext(C.c_void_p(-4))
        # Names and icons of running applications are read off the scan; the
        # controller is woken (an 'apps' event) once they are known.
        self.catalogue = AppCatalogue(self.api, background=True)
        self.catalogue.on_update = lambda: self._enqueue({'type': 'apps', 'hwnd': 0})
        self.last_result = None
        self._monitor_ids = {}
        self._monitor_areas = {}
        self._generations = {}
        self._discovery_records = {}
        self._generation_counter = 0
        self._events = None
        self._event_queue = queue.Queue(maxsize=4096)
        self._event_dispatcher = None
        self._event_stop = threading.Event()
        self._callback = None
        self._hooks = []
        self._event_lock = threading.Lock()
        self.virtual_desktops=VirtualDesktops()
        self.desktop_id=None
        self.desktop_known=not self.virtual_desktops.available
        self.discover_displays()

    @physical
    def discover_displays(self):
        current,self.desktop_known=self.virtual_desktops.resolve(lambda:[self.foreground()]+self._visible_top_level())
        if current: self.desktop_id=current
        displays, monitor_ids, monitor_areas = [], {}, {}
        monitor_devices = {}
        def enum(monitor, dc, rect, data):
            info = MONITORINFOEX()
            info.cbSize = C.sizeof(info)
            if not self.api.GetMonitorInfoW(monitor, C.byref(info)):
                return True
            device = DISPLAY_DEVICE()
            device.cb = C.sizeof(device)
            stable, name = info.szDevice, info.szDevice
            if self.api.EnumDisplayDevicesW(info.szDevice, 0, C.byref(device), 1):
                stable = device.DeviceID or device.DeviceKey or stable
                name = device.DeviceString or name
            x, y = UINT(96), UINT(96)
            self.api.GetDpiForMonitor(monitor, 0, C.byref(x), C.byref(y))
            identifier = 'monitor:' + stable.casefold()
            monitor_devices[identifier] = info.szDevice
            monitor_ids[monitor] = identifier
            monitor_areas[monitor] = rect_from_native(info.rcMonitor)
            displays.append(Display(identifier, name, rect_from_native(info.rcWork), int(x.value), bool(info.dwFlags & 1)))
            return True
        self.api.check(self.api.EnumDisplayMonitors(None, None, MONITORPROC(enum), 0), 'EnumDisplayMonitors')
        self._monitor_ids, self._monitor_areas = monitor_ids, monitor_areas
        self.monitor_devices = {scoped_display(key,self.desktop_id):value for key,value in monitor_devices.items()}
        displays=[replace(display,id=scoped_display(display.id,self.desktop_id)) for display in displays]
        return sorted(displays, key=lambda display: (not display.primary, display.id))

    def _visible_top_level(self, limit=64):
        """Visible, uncloaked top-level windows of other processes, to identify the desktop."""
        found = []
        def enum(hwnd, data):
            pid = DWORD()
            self.api.GetWindowThreadProcessId(hwnd, C.byref(pid))
            if pid.value != os.getpid() and self.api.IsWindowVisible(hwnd) and not self._attribute(hwnd, 14):
                found.append(hwnd)
            return len(found) < limit
        self.api.EnumWindows(ENUMPROC(enum), 0)
        return found

    def _attribute(self, hwnd, number, initial=0):
        result = DWORD(initial)
        if self.api.DwmGetWindowAttribute(hwnd, number, C.byref(result), C.sizeof(result)) == 0:
            return result.value
        return initial

    def _raw_rect(self, hwnd):
        rect = RECT()
        if not self.api.GetWindowRect(hwnd, C.byref(rect)):
            return None
        return rect_from_native(rect)

    @physical
    def visible_frame(self, hwnd):
        """The visible frame inside the window rectangle, without the invisible
        resize borders: left, top, right, bottom relative to the window."""
        raw, frame = self._raw_rect(hwnd), self.window_rect(hwnd)
        if not raw or not frame:
            return None
        return (frame.x - raw.x, frame.y - raw.y, frame.right - raw.x, frame.bottom - raw.y)

    @physical
    def window_rect(self, hwnd):
        rect = RECT()
        if not self.api.IsIconic(hwnd) and self.api.DwmGetWindowAttribute(hwnd, 9, C.byref(rect), C.sizeof(rect)) == 0:
            if rect.right > rect.left and rect.bottom > rect.top:
                return rect_from_native(rect)
        return self._raw_rect(hwnd)

    @physical
    def cursor_position(self):
        """The pointer, in physical coordinates."""
        point = POINT()
        return (point.x, point.y) if self.api.GetCursorPos(C.byref(point)) else None

    @physical
    def clip_cursor(self, rect):
        """Confine the pointer to rect (physical coordinates); None frees it."""
        if rect is None:
            return bool(self.api.ClipCursor(None))
        return bool(self.api.ClipCursor(C.byref(RECT(rect.x, rect.y, rect.right, rect.bottom))))

    @physical
    def grab_edges(self, hwnd):
        """The edges of hwnd under the cursor as the window itself tells
        (WM_NCHITTEST, what Windows asked to start its sizing loop): a set
        among left, right, top and bottom, or None when the cursor is not on
        an edge or the window does not answer."""
        point, result = POINT(), ULONG_PTR()
        if not self.api.GetCursorPos(C.byref(point)):
            return None
        # SMTO_ABORTIFHUNG|SMTO_BLOCK, maximum 100 ms.
        if not self.api.SendMessageTimeoutW(hwnd, 0x84, 0, ((point.y & 0xffff) << 16) | (point.x & 0xffff), 3, 100, C.byref(result)):
            return None
        told = {10: {'left'}, 11: {'right'}, 12: {'top'}, 13: {'left', 'top'}, 14: {'right', 'top'},
                15: {'bottom'}, 16: {'left', 'bottom'}, 17: {'right', 'bottom'}}.get(result.value)
        # An application that is not DPI aware reads these physical
        # coordinates as its own and can answer for another place: only the
        # edges the cursor is actually near count.
        raw, visible = self._raw_rect(hwnd), self.window_rect(hwnd)
        if not told or not raw or not visible:
            return None
        inside = round(12 * (self.api.GetDpiForWindow(hwnd) if self.api.GetDpiForWindow else 96) / 96)
        near = {edge for edge, distance, outside in (
                    ('left', point.x - visible.x, visible.x - raw.x), ('right', visible.right - point.x, raw.right - visible.right),
                    ('top', point.y - visible.y, visible.y - raw.y), ('bottom', visible.bottom - point.y, raw.bottom - visible.bottom))
                if -outside - 2 <= distance <= inside}
        return (told & near) or None

    @physical
    def gesture_kind(self, hwnd, pressed=None):
        """'move' or 'resize' for a gesture that has just started on hwnd.

        Windows reports the start of a move or resize loop without saying which.
        The cursor tells: on a visible edge or outside the frame (the invisible
        resize border) it is a resize, anywhere else a move. A window resizing
        itself during a move (applications enforcing a minimum size) is then not
        mistaken for a resize."""
        point = POINT()
        rect = self.window_rect(hwnd)
        if not rect or not self.api.GetCursorPos(C.byref(point)):
            return None
        margin = 4
        inside = (rect.x + margin <= point.x < rect.right - margin and
                  rect.y + margin <= point.y < rect.bottom - margin)
        if not inside:
            return 'resize'
        # Over the client area: the title bar an application draws itself, or a
        # gesture started from the keyboard (Alt+Space, Size or Move puts the
        # cursor in the middle).
        result = ULONG_PTR()
        if self.api.SendMessageTimeoutW(hwnd, 0x84, 0, ((point.y & 0xffff) << 16) | (point.x & 0xffff), 3, 100, C.byref(result)) and result.value == 1:
            # Held by the mouse away from its edges: a move. Otherwise unknown:
            # a size change then makes it a resize.
            scale = (self.api.GetDpiForWindow(hwnd) if self.api.GetDpiForWindow else 96) / 96
            edge, grip = round(10 * scale), round(24 * scale)
            away = (rect.x + edge <= point.x < rect.right - edge and
                    rect.y + edge <= point.y < rect.bottom - edge and
                    # The size grip of a status bar.
                    not (point.x >= rect.right - grip and point.y >= rect.bottom - grip))
            return 'move' if away and (self.mouse_down() if pressed is None else pressed) else None
        return 'move'

    def _identity(self, hwnd, *, pid=None, scan_identities=None):
        if pid is None:
            native_pid=DWORD()
            self.api.GetWindowThreadProcessId(hwnd,C.byref(native_pid))
            pid=native_pid.value
        if scan_identities is not None and pid in scan_identities:
            app,creation=scan_identities[pid]
        else:
            app,creation=self.catalogue.process_identity(pid)
            if scan_identities is not None:
                scan_identities[pid]=(app,creation)
        key = (pid, creation)
        old = self._generations.get(hwnd)
        if old is None or old[:2] != key:
            self._generation_counter += 1
            self._generations[hwnd] = (*key, f'{pid}:{creation}:{self._generation_counter}')
        return WindowRef(int(hwnd), pid, self._generations[hwnd][2]), app

    @physical
    def discover_windows(self):
        windows = []
        found = set()
        scan_identities={}
        previous=getattr(self,"_discovery_records",{})
        def enum(hwnd, data):
            try:
                found.add(int(hwnd))
                pid=DWORD()
                self.api.GetWindowThreadProcessId(hwnd,C.byref(pid))
                if pid.value==os.getpid():
                    return True
                visible=bool(self.api.IsWindowVisible(hwnd))
                # Never inspect thousands of never-managed hidden helper windows.
                # Previously discovered app windows remain tracked while hidden.
                if not visible and int(hwnd) not in previous:
                    return True
                class_buf = C.create_unicode_buffer(256)
                self.api.GetClassNameW(hwnd, class_buf, len(class_buf))
                style,exstyle=self.api.GetWindowLong(hwnd,-16),self.api.GetWindowLong(hwnd,-20)
                allowed,reason=eligibility(visible=visible,cloaked=self._attribute(hwnd,14),owner=self.api.GetWindow(hwnd,4),style=style,exstyle=exstyle,class_name=class_buf.value)
                if not allowed and reason in {'Child window','Tool window','Does not activate','Windows desktop or shell surface','Owned popup'} and int(hwnd) not in previous:
                    return True
                ref,app=self._identity(hwnd,pid=pid.value,scan_identities=scan_identities)
                if class_buf.value == 'ApplicationFrameWindow':
                    def child_identity(child, data):
                        nonlocal app
                        child_class = C.create_unicode_buffer(256)
                        self.api.GetClassNameW(child, child_class, len(child_class))
                        if child_class.value == 'Windows.UI.Core.CoreWindow':
                            child_pid = DWORD()
                            self.api.GetWindowThreadProcessId(child, C.byref(child_pid))
                            candidate, _ = self.catalogue.process_identity(child_pid.value)
                            if candidate.aumid:
                                app = candidate
                                return False
                        return True
                    self.api.EnumChildWindows(hwnd, ENUMPROC(child_identity), 0)
                length = min(self.api.GetWindowTextLengthW(hwnd) + 1, 32768)
                title = C.create_unicode_buffer(max(1, length))
                self.api.GetWindowTextW(hwnd, title, len(title))
                rect = self.window_rect(hwnd)
                if not rect:
                    return True
                monitor = self.api.MonitorFromWindow(hwnd, 2)
                state = 'minimized' if self.api.IsIconic(hwnd) else ('maximized' if self.api.IsZoomed(hwnd) else 'normal')
                area = self._monitor_areas.get(monitor)
                # A visible application window covering the monitor. A cloaked
                # shell host of that size (the touch keyboard, emoji panel and
                # clipboard history: MicrosoftWindows.Client.CBS InputApp) is
                # not one: taken for fullscreen, it froze its display.
                if state == 'normal' and allowed and area and not style & 0x00c00000 and self._close_rect(rect, area):
                    state = 'fullscreen'
                    allowed, reason = False, 'Fullscreen; preserved until explicitly restored'
                desktop=self.desktop_id
                if desktop_query:
                    on_current=desktop_query.on_current(hwnd)
                    if on_current is False:
                        allowed,reason=False,'Cloaked or on another Windows virtual desktop'
                        desktop=desktop_query.desktop_id(hwnd) or desktop
                identifier=scoped_display(self._monitor_ids.get(monitor,''),desktop)
                windows.append(WindowRecord(ref, app.id, title.value, rect, identifier, state, allowed, reason))
            except Exception:
                log.exception('Failed to inspect window %s', hwnd)
            return True
        with self.virtual_desktops.query() as desktop_query:
            self.api.check(self.api.EnumWindows(ENUMPROC(enum), 0), 'EnumWindows')
        self._generations = {hwnd: value for hwnd, value in self._generations.items() if hwnd in found}
        self._discovery_records={w.ref.hwnd:w for w in windows}
        return sorted(windows, key=lambda window: (window.ref.pid, window.ref.generation, window.ref.hwnd))

    def discover_apps(self):
        self.discover_windows()
        return self.catalogue.discover()

    def application(self, app_id):
        """The application of an identity, listed or not, a former identity included."""
        app = self.catalogue.application(app_id)
        # A copy: the catalogue completes its refs from another thread.
        return None if app is None else replace(app)

    def resolve_application(self, app_id):
        """application(), with the file of a portable executable looked for now."""
        app = self.catalogue.resolve(app_id)
        return None if app is None else replace(app)

    def app_aliases(self):
        """Former identity -> identity of the same application."""
        return self.catalogue.aliases()

    @physical
    def snapshot(self, hwnd):
        if not self.alive(hwnd):
            return {}
        placement = WINDOWPLACEMENT()
        placement.length = C.sizeof(placement)
        if not self.api.GetWindowPlacement(hwnd, C.byref(placement)):
            return {}
        ref, _ = self._identity(hwnd)
        rect = self.window_rect(hwnd)
        return {'hwnd': hwnd, 'pid': ref.pid, 'generation': ref.generation, 'rect': [rect.x, rect.y, rect.width, rect.height] if rect else None,
                'placement': {'flags': placement.flags, 'showCmd': placement.showCmd, 'min': [placement.ptMinPosition.x, placement.ptMinPosition.y], 'max': [placement.ptMaxPosition.x, placement.ptMaxPosition.y], 'normal': [placement.rcNormalPosition.left, placement.rcNormalPosition.top, placement.rcNormalPosition.right, placement.rcNormalPosition.bottom]},
                'style': self.api.GetWindowLong(hwnd, -16), 'exstyle': self.api.GetWindowLong(hwnd, -20), 'border_color': self._attribute(hwnd, 34, 0xffffffff)}

    def fixed_size(self, hwnd, snapshot):
        """The size (visible frame) a window had before tiling when it had no
        resizable frame (WS_THICKFRAME) then, None otherwise: such a window
        is given its place, not a size it could not leave again."""
        placement = snapshot.get('placement') or {}
        if not placement or snapshot.get('style', 0x00040000) & 0x00040000:
            return None
        l, t, r, b = placement['normal']
        _, _, w, h = snapshot['rect'] if snapshot.get('rect') and placement.get('showCmd') == 1 else (l, t, r - l, b - t)
        return (w, h) if w > 0 and h > 0 else None

    def restore_at(self, hwnd, snapshot, rect):
        """Restore the styles a window had before tiling, shown normal (not
        maximized) with its visible frame on rect. Used when a tiled window
        floats: its place comes from the cascade, not from the snapshot."""
        placement = snapshot.get('placement') or {}
        if not placement:
            return False
        l, t, r, b = placement['normal']
        # The visible frame (DWM bounds) when the window was normal; otherwise
        # its normal rectangle, which also includes the invisible resize border.
        x, y, w, h = snapshot['rect'] if snapshot.get('rect') and placement.get('showCmd') == 1 else (l, t, r - l, b - t)
        # rcNormalPosition uses workspace coordinates: move and resize it by the
        # same amounts as the visible frame, whatever the coordinate origin.
        normal = [l + rect.x - x, t + rect.y - y, r + rect.right - (x + w), b + rect.bottom - (y + h)]
        return self.restore(hwnd, {**snapshot, 'rect': [rect.x, rect.y, rect.width, rect.height],
                                   'placement': {**placement, 'normal': normal, 'showCmd': 1}})

    @physical
    def restore(self, hwnd, snapshot):
        if not self.alive(hwnd) or not snapshot:
            return False
        ref, _ = self._identity(hwnd)
        if snapshot.get('generation') != ref.generation or snapshot.get('pid') != ref.pid:
            return False
        try:
            saved = snapshot['placement']
            placement = WINDOWPLACEMENT()
            placement.length = C.sizeof(placement)
            placement.flags, placement.showCmd = saved['flags'], saved['showCmd']
            placement.ptMinPosition.x, placement.ptMinPosition.y = saved['min']
            placement.ptMaxPosition.x, placement.ptMaxPosition.y = saved['max']
            placement.rcNormalPosition = RECT(*saved['normal'])
            # No resize styles are added during management; restore only differences.
            for key, index in [('style', -16), ('exstyle', -20)]:
                if self.api.GetWindowLong(hwnd, index) != snapshot[key]:
                    C.set_last_error(0)
                    result = self.api.SetWindowLong(hwnd, index, snapshot[key])
                    if result == 0 and C.get_last_error():
                        return False
                    self.api.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x4000 | 0x27)
            color = DWORD(snapshot.get('border_color', 0xffffffff))
            self.api.DwmSetWindowAttribute(hwnd, 34, C.byref(color), C.sizeof(color))
            # WPF_ASYNCWINDOWPLACEMENT keeps a hung third-party process bounded.
            placement.flags |= 4
            if not self.api.SetWindowPlacement(hwnd, C.byref(placement)):
                return False
            deadline = time.monotonic() + .75
            while time.monotonic() < deadline and self.alive(hwnd):
                if saved['showCmd'] == 0:
                    restored = not self.api.IsWindowVisible(hwnd)
                elif saved['showCmd'] in (2, 6, 7, 11):
                    restored = bool(self.api.IsIconic(hwnd))
                elif saved['showCmd'] == 3:
                    restored = bool(self.api.IsZoomed(hwnd))
                else:
                    restored = not self.api.IsIconic(hwnd) and self._close_rect(self.window_rect(hwnd), Rect(*snapshot['rect']))
                if restored:
                    self.realign_surfaces(hwnd)
                    return True
                time.sleep(.015)
            return False
        except (KeyError, TypeError, ValueError):
            log.exception('Invalid window restoration snapshot')
            return False

    @physical
    def min_size(self, hwnd):
        info, result = MINMAXINFO(), ULONG_PTR()
        # SMTO_ABORTIFHUNG|SMTO_BLOCK, maximum 100 ms.
        if not self.api.SendMessageTimeoutW(hwnd, 0x24, 0, C.addressof(info), 3, 100, C.byref(result)):
            return 1, 1
        raw, visible = self._raw_rect(hwnd), self.window_rect(hwnd)
        dx = raw.width - visible.width if raw and visible else 0
        dy = raw.height - visible.height if raw and visible else 0
        scale = self._app_scale(hwnd)
        return max(1, round(info.ptMinTrackSize.x * scale) - dx), max(1, round(info.ptMinTrackSize.y * scale) - dy)

    def _app_scale(self, hwnd):
        """Physical pixels per pixel of the application: above 1 for an
        application that is not DPI aware (or aware of the system DPI only)
        on a scaled display, whose sizes Windows does not convert in a
        message sent to it."""
        try:
            context = self.api.GetWindowDpiAwarenessContext(hwnd) if self.api.GetWindowDpiAwarenessContext else None
            own = self.api.GetDpiFromDpiAwarenessContext(context) if context and self.api.GetDpiFromDpiAwarenessContext else 0
            if not own:
                return 1.0  # per-monitor aware, or unknown
            x, y = UINT(), UINT()
            monitor = self.api.MonitorFromWindow(hwnd, 2)
            if not monitor or self.api.GetDpiForMonitor(monitor, 0, C.byref(x), C.byref(y)) != 0 or not x.value:
                return 1.0
            # Within what display scaling allows (100 % to 500 %).
            return min(5.0, max(1.0, x.value / own))
        except Exception:
            # A minimum size is never worth a failed arrangement.
            log.exception('DPI scale of %s could not be read', hwnd)
            return 1.0

    @staticmethod
    def _close_rect(actual, expected, tolerance=2):
        return actual is not None and all(abs(a - b) <= tolerance for a, b in zip((actual.x, actual.y, actual.width, actual.height), (expected.x, expected.y, expected.width, expected.height)))

    def _place_once(self, hwnd, rect, force=False):
        raw, visible = self._raw_rect(hwnd), self.window_rect(hwnd)
        if not raw or not visible:
            return False
        # Requested bounds refer to visible DWM frame, Win32 receives outer bounds.
        return bool(self.api.SetWindowPos(hwnd, None, rect.x + raw.x - visible.x, rect.y + raw.y - visible.y,
                                         rect.width + raw.width - visible.width, rect.height + raw.height - visible.height,
                                         self._placement_flags(hwnd, force)))

    def _placement_flags(self, hwnd, force):
        """SWP_NOZORDER|SWP_NOACTIVATE, asynchronous by default.

        Forced placement adds SWP_NOSENDCHANGING, which skips WM_WINDOWPOSCHANGING
        where Windows enforces the application's minimum track size, and
        SWP_FRAMECHANGED. It is synchronous like a direct SetWindowPos (an
        asynchronous request is replayed by the application's own thread, which
        can enforce its minimum again); a hung application stays asynchronous.
        """
        if not force:
            return 0x4000 | 0x14
        hung = getattr(self.api, 'IsHungAppWindow', None)
        asynchronous = 0x4000 if hung and hung(hwnd) else 0
        return asynchronous | 0x14 | 0x0400 | 0x0020

    def force_resizable(self, hwnd):
        """Give a fixed-size window a resizable frame (WS_THICKFRAME) so it can be
        sized into its tile. A window that got the frame here is recorded:
        unforce() takes it back when tiling is turned off. Floating the window
        restores its styles from before tiling."""
        style = self.api.GetWindowLong(hwnd, -16)
        if style & 0x00040000 and not style & 0x01000000:  # already WS_THICKFRAME, not WS_MAXIMIZE
            return False
        self.api.SetWindowLong(hwnd, -16, (style | 0x00040000) & ~0x01000000)
        # SWP_NOMOVE|SWP_NOSIZE|SWP_NOZORDER|SWP_NOACTIVATE|SWP_FRAMECHANGED
        self.api.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x0002 | 0x0001 | 0x0004 | 0x0010 | 0x0020)
        if not style & 0x00040000:
            self._forced_frames().add(hwnd)
        return True

    def _forced_frames(self):
        """The windows force_resizable gave a resizable frame."""
        forced = getattr(self, '_forced', None)
        if forced is None:
            forced = self._forced = set()
        return forced

    def unforce(self, hwnd, snapshot):
        """Take back the resizable frame force_resizable gave a window: only
        WS_THICKFRAME, only for a window recorded as forced, and never when it
        had the frame before tiling. Its other styles, its position and its
        size are left as they are. A window that does not answer keeps the
        frame, and its record for the next time."""
        forced = self._forced_frames()
        if hwnd not in forced:
            return False
        if not self.alive(hwnd):
            forced.discard(hwnd)
            return False
        if self._hung(hwnd):
            return False
        forced.discard(hwnd)
        style = self.api.GetWindowLong(hwnd, -16)
        if not snapshot or snapshot.get('style', 0x00040000) & 0x00040000 or not style & 0x00040000:
            return False
        self.api.SetWindowLong(hwnd, -16, style & ~0x00040000)
        # SWP_ASYNCWINDOWPOS|SWP_NOMOVE|SWP_NOSIZE|SWP_NOZORDER|SWP_NOACTIVATE|SWP_FRAMECHANGED
        self.api.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x4000 | 0x0002 | 0x0001 | 0x0004 | 0x0010 | 0x0020)
        return True

    @physical
    def realign_surfaces(self, hwnd):
        """Put the GPU surface of a Chromium window back at its parent's client
        origin. Chromium creates this child at (0,0) and then only resizes it
        (SWP_NOMOVE): once offset, after a display change, nothing moves it
        back and the content is drawn shifted inside a correct frame. Cheap
        and silent when aligned; never raises. Returns the children moved."""
        moved = 0
        try:
            # A minimized window has no client area to line up with.
            if self.api.IsIconic(hwnd) or self.api.GetWindowLong(hwnd, -20) & 0x00400000:  # WS_EX_LAYOUTRTL
                return 0
            seen = getattr(self, '_surface_offsets', None)
            if seen is None:
                seen = self._surface_offsets = {}
            now = time.monotonic()
            # Direct children only, as Chromium creates it: no walk through
            # the hundreds of children some applications have.
            child = self.api.FindWindowExW(hwnd, None, CHROMIUM_SURFACE_CLASS, None)
            while child:
                rect, origin = RECT(), POINT(0, 0)
                if self.api.GetWindowRect(child, C.byref(rect)) and self.api.ClientToScreen(hwnd, C.byref(origin)):
                    offset = (rect.left - origin.x, rect.top - origin.y)
                    known = seen.get(child)
                    if offset == (0, 0):
                        seen.pop(child, None)
                    elif known is None or known[0] != offset or now - known[1] >= 1.0:
                        # The request is asynchronous: the same offset is asked
                        # again at most once a second, and logged once.
                        # SWP_ASYNCWINDOWPOS|SWP_NOSIZE|SWP_NOZORDER|SWP_NOACTIVATE,
                        # in the coordinates of the parent's client area.
                        if self.api.SetWindowPos(child, None, 0, 0, 0, 0, 0x4000 | 0x0001 | 0x0004 | 0x0010):
                            moved += 1
                            if known is None or known[0] != offset:
                                log.info('Chromium surface %s of %s realigned: it was offset by (%s, %s)', child, hwnd, *offset)
                            if len(seen) > 256:
                                seen.clear()
                            seen[child] = (offset, now)
                child = self.api.FindWindowExW(hwnd, child, CHROMIUM_SURFACE_CLASS, None)
        except Exception:
            log.debug('Surfaces of %s could not be realigned', hwnd, exc_info=True)
        return moved

    @physical
    def place_result(self, hwnd, rect, animate=False, timeout=2.0, retries=3, cancel=None, force=False, **kwargs):
        result = self._place_result(hwnd, rect, animate, timeout, retries, cancel, force, **kwargs)
        if result.success:
            self.realign_surfaces(hwnd)
        return result

    def _place_result(self, hwnd, rect, animate=False, timeout=2.0, retries=3, cancel=None, force=False, **kwargs):
        deadline = time.monotonic() + max(0.05, min(float(timeout), 30.0))
        actual, attempts = self.window_rect(hwnd), 0
        if not self.alive(hwnd):
            return PlacementResult(False, rect, actual, 0, 'Window no longer exists')
        if rect.width <= 0 or rect.height <= 0:
            return PlacementResult(False, rect, actual, 0, 'Invalid geometry')
        if force:
            # Force the window into its tile even when it reports a larger minimum
            # size or no resizable frame; Windows applies whatever it accepts.
            self.force_resizable(hwnd)
            minimum = (1, 1)
        else:
            minimum = self.min_size(hwnd)
            if rect.width < minimum[0] or rect.height < minimum[1]:
                return PlacementResult(False, rect, actual, 0, f'Application minimum size is {minimum[0]}×{minimum[1]}')
        if self.api.IsIconic(hwnd) or self.api.IsZoomed(hwnd):
            self.show(hwnd)
        if animate and actual:
            duration = min(float(kwargs.get('duration', .14)), max(0, deadline - time.monotonic()) / 2)
            started = time.monotonic()
            fps = max(1, min(240, int(kwargs.get('fps', 60))))
            effect = kwargs.get('effect', 'crit_damped')
            while duration > 0 and time.monotonic() - started < duration:
                if cancel and cancel():
                    return PlacementResult(False, rect, self.window_rect(hwnd), attempts, 'Cancelled')
                t = min(1, (time.monotonic() - started) / duration)
                self._place_once(hwnd, animation_rect(actual, rect, t, effect, minimum), force)
                time.sleep(min(1 / fps, max(0, started + duration - time.monotonic()), max(0, deadline - time.monotonic())))
        for attempt in range(max(1, min(int(retries), 20))):
            if cancel and cancel():
                return PlacementResult(False, rect, self.window_rect(hwnd), attempts, 'Cancelled')
            if time.monotonic() >= deadline:
                break
            attempts += 1
            if not self._place_once(hwnd, rect, force):
                return PlacementResult(False, rect, self.window_rect(hwnd), attempts, f'Windows denied placement ({C.get_last_error()})')
            if force:
                # Correct a window that grows back at once, as soon as it does,
                # instead of letting it overlap its neighbours while waiting.
                time.sleep(.015)
                if not self._close_rect(self.window_rect(hwnd), rect):
                    self._force_fit(hwnd, rect)
            settle = min(deadline, time.monotonic() + .15)
            stable_since = None
            while time.monotonic() < settle:
                if cancel and cancel():
                    return PlacementResult(False, rect, self.window_rect(hwnd), attempts, 'Cancelled')
                actual = self.window_rect(hwnd)
                if self._close_rect(actual, rect):
                    if stable_since is None:
                        stable_since = time.monotonic()
                    if time.monotonic() - stable_since >= .045:
                        return PlacementResult(True, rect, actual, attempts)
                else:
                    stable_since = None
                time.sleep(min(.015, max(0, settle - time.monotonic())))
        actual = self.window_rect(hwnd)
        if force and not self._close_rect(actual, rect) and self.alive(hwnd):
            actual = self._force_fit(hwnd, rect)
        return PlacementResult(self._close_rect(actual, rect), rect, actual, attempts, '' if self._close_rect(actual, rect) else 'Application refused requested geometry or placement timed out')

    def _force_fit(self, hwnd, rect):
        """Last resort for windows that resize themselves back (GTK, Qt, Electron):
        correct by the measured difference, then MoveWindow to the tile."""
        hung = getattr(self.api, 'IsHungAppWindow', None)
        if hung and hung(hwnd):
            return self.window_rect(hwnd)
        for _ in range(2):
            raw, visible = self._raw_rect(hwnd), self.window_rect(hwnd)
            if not raw or not visible or self._close_rect(visible, rect):
                break
            # Shrink the outer rectangle by exactly what the visible frame overshoots.
            x = raw.x + rect.x - visible.x
            y = raw.y + rect.y - visible.y
            width = raw.width + rect.width - visible.width
            height = raw.height + rect.height - visible.height
            self.api.SetWindowPos(hwnd, None, x, y, max(1, width), max(1, height), 0x14 | 0x0400 | 0x0020)
            time.sleep(.015)
        visible = self.window_rect(hwnd)
        if not self._close_rect(visible, rect, 6):
            raw = self._raw_rect(hwnd)
            if raw and visible:
                self.api.MoveWindow(hwnd, raw.x + rect.x - visible.x, raw.y + rect.y - visible.y,
                                    max(1, raw.width + rect.width - visible.width),
                                    max(1, raw.height + rect.height - visible.height), True)
                time.sleep(.015)
        visible = self.window_rect(hwnd)
        if visible and not self._close_rect(visible, rect):
            log.info('Forced fit of %s ended at %sx%s for a %sx%s tile', hwnd, visible.width, visible.height, rect.width, rect.height)
        return visible

    def is_visible(self, hwnd):
        return bool(self.api.IsWindowVisible(hwnd))

    def mouse_down(self):
        """Left (primary) mouse button held, read live."""
        state = getattr(self.api, 'GetAsyncKeyState', None)
        return bool(state and state(0x01) & 0x8000)

    @physical
    def window_monitor(self, hwnd):
        """Live monitor and work area of the monitor holding the window."""
        info = MONITORINFOEX()
        info.cbSize = C.sizeof(info)
        monitor = self.api.MonitorFromWindow(hwnd, 2)
        if not monitor or not self.api.GetMonitorInfoW(monitor, C.byref(info)):
            return None
        return rect_from_native(info.rcMonitor), rect_from_native(info.rcWork)

    @physical
    def clamp(self, hwnd, rect):
        """Put a tiled window back in its tile at once, below its minimum size
        if need be; no waiting for it to settle (the slot guard)."""
        self._place_once(hwnd, rect, force=True)
        if not self._close_rect(self.window_rect(hwnd), rect):
            self._force_fit(hwnd, rect)
        self.realign_surfaces(hwnd)

    @physical
    def place_live(self, hwnd, rect):
        """One asynchronous request, no waiting and no retry: a neighbour
        growing during a linked resize. A busy application catches up on its
        own; the gesture never waits for it."""
        raw, visible = self._raw_rect(hwnd), self.window_rect(hwnd)
        if not raw or not visible or self.api.IsIconic(hwnd) or self.api.IsZoomed(hwnd):
            return False
        # SWP_ASYNCWINDOWPOS|SWP_NOZORDER|SWP_NOACTIVATE
        return bool(self.api.SetWindowPos(hwnd, None, rect.x + raw.x - visible.x, rect.y + raw.y - visible.y,
                                         rect.width + raw.width - visible.width, rect.height + raw.height - visible.height,
                                         0x4000 | 0x14))

    def place(self, hwnd, rect, animate=False, **kwargs):
        self.last_result = self.place_result(hwnd, rect, animate, **kwargs)
        if not self.last_result.success:
            actual = self.last_result.actual
            log.warning('Placement %s: %s (requested %sx%s, got %s)', hwnd, self.last_result.reason, rect.width, rect.height,
                        f'{actual.width}x{actual.height}' if actual else 'unknown')
        return self.last_result.success

    def alive(self, hwnd):
        return bool(self.api.IsWindow(hwnd))

    def is_maximized(self, hwnd):
        return bool(self.api.IsZoomed(hwnd))

    def is_minimized(self, hwnd):
        return bool(self.api.IsIconic(hwnd))

    def minimize(self, hwnd):
        if not self.alive(hwnd):
            return False
        if not self.api.ShowWindowAsync(hwnd, 6):
            return bool(self.api.IsIconic(hwnd))
        deadline=time.monotonic()+.5
        while self.alive(hwnd) and time.monotonic()<deadline:
            if self.api.IsIconic(hwnd):
                return True
            time.sleep(.01)
        return False

    def show(self, hwnd):
        if not self.alive(hwnd):
            return False
        # SW_SHOWNOACTIVATE restores without making each tiled client steal focus.
        # Focus changes are confined to focus(), an explicit user command.
        # Minimized while maximized, it comes back maximized: nothing more to
        # wait for, unlike a maximized window to be restored.
        minimized=bool(self.api.IsIconic(hwnd))
        self.api.ShowWindowAsync(hwnd, 4)
        deadline=time.monotonic()+.5
        while self.alive(hwnd) and time.monotonic()<deadline:
            if not self.api.IsIconic(hwnd) and (minimized or not self.api.IsZoomed(hwnd)) and self.api.IsWindowVisible(hwnd):
                return True
            time.sleep(.01)
        return False

    SHELL_SURFACES = {'Shell_TrayWnd', 'Shell_SecondaryTrayWnd', 'NotifyIconOverflowWindow',
                      'TopLevelWindowForOverflowXamlIsland', 'XamlExplorerHostIslandWindow'}

    def is_shell_surface(self, hwnd):
        """Taskbar, notification area or a SmartGrid window (its tray menu, Studio)."""
        pid = DWORD()
        self.api.GetWindowThreadProcessId(hwnd, C.byref(pid))
        if pid.value == os.getpid():
            return True
        name = C.create_unicode_buffer(256)
        self.api.GetClassNameW(hwnd, name, len(name))
        return name.value in self.SHELL_SURFACES

    def stack_above(self, overlay, target):
        """Place an overlay window directly above target in the Z order, not topmost.

        The focus outline stays with the window content, so Studio,
        Preferences or any window above the target also covers the outline.
        """
        above = self.api.GetWindow(target, 3)  # GW_HWNDPREV
        if above and int(above) == int(overlay):
            return True  # already directly above the target
        # Insert below the window that is above the target; with nothing above,
        # the target is the topmost normal window and the overlay goes to the top.
        insert = above if above else C.c_void_p(0)  # HWND_TOP
        # SWP_NOMOVE|SWP_NOSIZE|SWP_NOACTIVATE|SWP_NOOWNERZORDER
        return bool(self.api.SetWindowPos(overlay, insert, 0, 0, 0, 0, 0x0002 | 0x0001 | 0x0010 | 0x0200))

    def foreground(self):
        return int(self.api.GetForegroundWindow() or 0)

    @physical
    def window_at(self, point):
        """The top-level window under a point (physical coordinates)."""
        hwnd = self.api.WindowFromPoint(POINT(*point))
        return int(self.api.GetAncestor(hwnd, 2) or hwnd) if hwnd else 0  # GA_ROOT

    def windows_above(self, hwnd):
        """The windows above hwnd in the Z order; none when it is always on top.
        Always-on-top windows are above by design and left out."""
        found = []
        if self.api.GetWindowLong(hwnd, -20) & 0x00000008:  # WS_EX_TOPMOST
            return found
        current = hwnd
        for _ in range(2000):
            current = self.api.GetWindow(current, 3)  # GW_HWNDPREV
            if not current or self.api.GetWindowLong(current, -20) & 0x00000008:
                break
            found.append(int(current))
        return found

    def activate(self, hwnd):
        """Give the foreground to a window without changing its state: focus()
        restores a maximized one. True when Windows accepted at once."""
        if not self.alive(hwnd) or self._hung(hwnd):
            return False
        if self.foreground() == hwnd:
            return True
        self._request_foreground(hwnd)
        step = 'set'
        if self.foreground() != hwnd and self.api.SwitchToThisWindow:
            self.api.SwitchToThisWindow(hwnd, True)
            step = 'switch'
        accepted = self.foreground() == hwnd
        log.info('Foreground asked for %s: %s', hwnd, step if accepted else 'refused')
        return accepted

    def _request_foreground(self, hwnd):
        """Windows refuses the foreground to a process that did not receive the
        last input: a null mouse input first (no move, no button)."""
        null = INPUT()
        self.api.SendInput(1, C.byref(null), C.sizeof(INPUT))
        self.api.SetForegroundWindow(hwnd)

    def returns_maximized(self, hwnd):
        """Minimized while maximized: Windows brings it back maximized."""
        placement = WINDOWPLACEMENT()
        placement.length = C.sizeof(placement)
        return bool(self.alive(hwnd) and self.api.IsIconic(hwnd)
                    and self.api.GetWindowPlacement(hwnd, C.byref(placement)) and placement.flags & 2)  # WPF_RESTORETOMAXIMIZED

    def recall_maximized(self, hwnd):
        """Bring back a window minimized while maximized: made the foreground
        one first, then restored, so that it appears in front at once. False,
        and nothing done, for any other window."""
        if self._hung(hwnd) or not self.returns_maximized(hwnd):
            return False
        before = self.foreground()
        if before != hwnd:
            self._request_foreground(hwnd)
        log.info('Recall of %s: foreground %s, then %s', hwnd, before, self.foreground())
        self.api.ShowWindowAsync(hwnd, 9)  # SW_RESTORE
        deadline = time.monotonic() + .5
        while self.alive(hwnd) and time.monotonic() < deadline:
            if self.api.IsZoomed(hwnd) and not self.api.IsIconic(hwnd):
                break
            time.sleep(.01)
        return True

    def raise_window(self, hwnd):
        """Put a window above the other normal ones, without activating, moving
        or resizing it. HWND_TOP is not honoured for a window of a background
        process; always on top then back to normal is. Both requests are
        handled in order by the window's own thread."""
        if not self.alive(hwnd) or self._hung(hwnd) or self.is_topmost(hwnd):
            return False
        # SWP_ASYNCWINDOWPOS|SWP_NOMOVE|SWP_NOSIZE|SWP_NOACTIVATE|SWP_NOOWNERZORDER
        flags = 0x4000 | 0x0002 | 0x0001 | 0x0010 | 0x0200
        if not self.api.SetWindowPos(hwnd, C.c_void_p(-1), 0, 0, 0, 0, flags):  # HWND_TOPMOST
            return False
        return self.drop_topmost(hwnd)

    def is_topmost(self, hwnd):
        return bool(self.api.GetWindowLong(hwnd, -20) & 0x00000008)  # WS_EX_TOPMOST

    def drop_topmost(self, hwnd):
        """HWND_NOTOPMOST, asked once more if refused."""
        return any(self.api.SetWindowPos(hwnd, C.c_void_p(-2), 0, 0, 0, 0, 0x4000 | 0x0213) for _ in range(2))

    def _hung(self, hwnd):
        hung = getattr(self.api, 'IsHungAppWindow', None)
        return bool(hung and hung(hwnd))

    def maximize(self, hwnd):
        return bool(self.alive(hwnd) and self.api.ShowWindowAsync(hwnd,3))

    def close(self, hwnd):
        # WM_CLOSE leaves unsaved-document confirmation to the application.
        return bool(self.alive(hwnd) and self.api.PostMessageW(hwnd,0x10,0,0))

    def system_accent_color(self):
        """Windows accent colour (Settings > Personalisation > Colours).

        DwmGetColorizationColor is the blended title-bar colorization, not the
        accent: on Windows 11 it can be pink or grey. The accent is stored as
        ABGR in the DWM and Explorer keys; colorization is only a last resort.
        """
        now=time.monotonic()
        if now-getattr(self,'_accent_time',-10)>2:
            self._accent_color=accent_from_registry()
            if not self._accent_color:
                color,opaque=DWORD(),BOOL()
                self._accent_color=f'#{color.value&0xffffff:06x}' if self.api.DwmGetColorizationColor(C.byref(color),C.byref(opaque))==0 else '#3584e4'
            self._accent_time=now
        return self._accent_color

    def focus(self, hwnd):
        if not self.show(hwnd):
            return False
        return bool(self.api.SetForegroundWindow(hwnd))

    def launch(self, app):
        target = 'shell:AppsFolder\\' + app.aumid if app.aumid else app.executable
        if not target:
            return False
        return self.api.ShellExecuteW(None, 'open', target, None, None, 1) > 32

    def border(self, hwnd, color):
        try:
            value = 0xffffffff if color is None else int(color.lstrip('#'), 16)
            if color is not None:
                value = ((value & 0xff) << 16) | (value & 0xff00) | ((value >> 16) & 0xff)
            native = DWORD(value)
            return self.api.DwmSetWindowAttribute(hwnd, 34, C.byref(native), C.sizeof(native)) == 0
        except (ValueError, AttributeError):
            return False

    def _enqueue(self, event):
        if self._event_stop.is_set():
            return
        try:
            self._event_queue.put_nowait(event)
        except queue.Full:
            # Drop noisy locations, force a reconciliation for lifecycle overflow.
            if event['type'] != 'location':
                log.warning('Native event queue overflow; reconciliation required')

    def start_events(self, callback):
        with self._event_lock:
            if self._events:
                self._callback = callback
                return
            self._callback = callback
            self._event_stop.clear()
            def window_message(hwnd, message, wparam, lparam):
                if message in (0x7e, 0x2e0, 0x1a):
                    self._enqueue({'type':'display_change', 'hwnd':0})
                return None
            self._events = MessageThread(self.api, 'SmartGrid WinEvents', window_message)
            def install():
                event_types = {0x8000:'created', 0x8001:'destroyed', 0x8002:'shown', 0x8003:'hidden', 0x800b:'location', 0x800c:'title', 3:'foreground', 0xa:'move_start', 0xb:'move_end', 0x16:'minimized', 0x17:'restored'}
                def event_proc(hook, event, hwnd, object_id, child_id, thread_id, event_time):
                    if not hwnd or (event >= 0x8000 and (object_id != 0 or child_id != 0)):
                        return
                    if event == 0x800b and (self.api.GetAncestor(hwnd, 2) or 0) != int(hwnd):
                        # Child windows laid out again inside a window being
                        # resized (dozens per step): nothing to follow there.
                        return
                    payload = {'type':event_types.get(event, 'changed'), 'hwnd':int(hwnd), 'native_time':event_time}
                    if event == 0xa:
                        # The window and the pointer as the gesture starts,
                        # before the runtime handles it.
                        try:
                            payload['rect'], payload['cursor'] = self.window_rect(hwnd), self.cursor_position()
                            payload['pressed'] = self.mouse_down()
                        except Exception:
                            log.exception('Gesture start could not be read')
                    self._enqueue(payload)
                self._winevent_proc = WINEVENTPROC(event_proc)
                for event in event_types:
                    hook = self.api.SetWinEventHook(event, event, None, self._winevent_proc, 0, 0, 2)
                    self.api.check(hook, 'SetWinEventHook')
                    self._hooks.append(hook)
                return True
            def uninstall():
                for hook in self._hooks:
                    self.api.UnhookWinEvent(hook)
                self._hooks.clear()
            self._events._cleanup.append(uninstall)
            try:
                self._events.call(install)
            except Exception:
                self._events.stop()
                self._events = None
                raise
            def dispatch():
                while not self._event_stop.is_set():
                    try:
                        event = self._event_queue.get(timeout=.2)
                    except queue.Empty:
                        continue
                    try:
                        if event['type'] == 'destroyed':
                            self._generations.pop(event['hwnd'], None)
                        if self._callback:
                            self._callback(event)
                    except Exception:
                        log.exception('Backend event subscriber failed')
            self._event_dispatcher = threading.Thread(target=dispatch, name='SmartGrid event dispatch', daemon=False)
            self._event_dispatcher.start()


    def instance_guard(self, name='SmartGrid'):
        from .instance import InstanceGuard
        return InstanceGuard(name, self.api)

    def stop(self):
        self.catalogue.close()
        with self._event_lock:
            self._event_stop.set()
            if self._events:
                self._events.stop()
                self._events = None
            dispatcher, self._event_dispatcher = self._event_dispatcher, None
        if dispatcher and dispatcher is not threading.current_thread():
            dispatcher.join(5)
            if dispatcher.is_alive():
                raise TimeoutError('Event subscriber did not finish')
