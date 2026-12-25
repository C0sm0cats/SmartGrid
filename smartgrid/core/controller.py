"""One source of truth for drafts, spaces, native placements and their history.

Native calls are serialized. UI commands should execute in the UI bridge's worker;
native event callbacks only enqueue data and never rearrange from the callback.
"""
from __future__ import annotations

from copy import deepcopy
from dataclasses import asdict, replace
import logging
import queue
import threading
import time
import uuid

from .models import app_display_name, Assignment, Draft, LayoutTemplate, Settings, SpaceProfile, Tile, Rect
from .geometry import capacity, resolve_layout, auto_preset, effective_layout, directional_neighbor, edge_neighbors, swap_neighbor, nearest_slot, valid_tiles, linked_resize
from .reconcile import compact_assignments
from .exclusions import SMALL_WINDOW, TEAMS_NOTIFICATION, excluded_app, excluded_window, overlay_words
from .history import History
from .commands import ApplyResult
from smartgrid.storage.archive import export_archive, replace_archive
from smartgrid.storage.repository import durable_template

log = logging.getLogger(__name__)
# Smallest tile a linked resize leaves when windows are forced into their tiles.
FORCED_MINIMUM = (160, 120)
# Beat of a native gesture previewed by the runtime itself (no UI driving
# it), and of the wait for windows landing at the release.
PREVIEW_INTERVAL = .008
# Seconds a display change is left to settle before windows are arranged.
DISPLAY_SETTLE = 2.0
# Floating windows SmartGrid places: their share of the work area, and how far
# each stands down and right of the one before.
CASCADE_SHARE = (6, 10)
CASCADE_STEP = 40

# Height of a title bar with its buttons, in logical pixels, with some margin
# for those drawn by applications.
TITLE_BAR = 56

DEFAULT_HOTKEYS = {
    "toggle": "Ctrl+Alt+T", "arrange": "Ctrl+Alt+R", "studio": "Ctrl+Alt+P",
    "quick_switcher": "Ctrl+Alt+L", "swap": "Ctrl+Alt+S", "float": "Ctrl+Alt+F",
    "undo": "Ctrl+Alt+Z", "redo": "Ctrl+Alt+Y", "space1": "Ctrl+Alt+Shift+1",
    "space2": "Ctrl+Alt+Shift+2", "space3": "Ctrl+Alt+Shift+3",
    # AltGr is Ctrl+Alt for Windows: Ctrl+Alt+2/3 would swallow AltGr+2 (~) and
    # AltGr+3 (#) on AZERTY keyboards, so the space shortcuts add Shift.
    # Ctrl+Win+Left/Right switches Windows
    # virtual desktops, so SmartGrid defaults to Ctrl+Alt+arrow.
    "focus_left": "Ctrl+Alt+Left", "focus_right": "Ctrl+Alt+Right",
    "focus_up": "Ctrl+Alt+Up", "focus_down": "Ctrl+Alt+Down",
}
# Earlier defaults, replaced when found unchanged in saved settings.
RETIRED_HOTKEYS = {"focus_left": "Ctrl+Win+Left", "focus_right": "Ctrl+Win+Right",
                   "focus_up": "Ctrl+Win+Up", "focus_down": "Ctrl+Win+Down",
                   "space1": "Ctrl+Alt+1", "space2": "Ctrl+Alt+2", "space3": "Ctrl+Alt+3"}
# Actions that no longer exist: a saved shortcut is never registered.
REMOVED_HOTKEYS = ("stop",)


def minimized_snapshot(snapshot, hidden=False):
    """The same restoration, ending minimized without activation
    (SW_SHOWMINNOACTIVE) or hidden (SW_HIDE); the normal position is unchanged."""
    result = dict(snapshot, state="hidden" if hidden else "minimized")
    if isinstance(snapshot.get("placement"), dict):
        result["placement"] = dict(snapshot["placement"], showCmd=0 if hidden else 7)
    return result


class Controller:
    def __init__(self, backend, repository):
        self.backend, self.repository = backend, repository
        self.settings = repository.load_settings()
        self._migrate_hotkeys()
        self.templates, self.profiles = repository.load_layouts()
        self.displays = []
        self.windows = []
        self.apps = []
        # True once the installed applications were listed: self.apps also
        # receives the applications of the open windows, at each scan.
        self._apps_listed = False
        # Former identity -> identity of the same application (File Explorer's
        # Start menu AppID); read from the backend with the window applications.
        self.app_aliases = {}
        self.active_spaces = {}
        self.drafts = {}
        self._draft_windows = {}
        self._draft_histories = {}
        self.history = History(10)
        self.running = False
        self.paused = False
        self._last_error = ""
        self._last_error_at = 0.0
        self._condition_errors = {}
        self.status = "Paused — the desktop is unchanged."
        self.last_result = ApplyResult()
        self.hotkey_conflicts = {}
        self._callbacks = []
        self._lock = threading.RLock()
        self._queue = queue.Queue()
        self._stop_event = threading.Event()
        self._thread = None
        self._hotkeys = None
        self._hotkeys_suspended = False
        self._ui_action = None
        self._originals = {}
        self._parked = set()
        self._manual_minimized = set()
        self._hidden_by_template = set()
        self._floating = set()
        self._float_slots = {}
        # Floating windows SmartGrid placed, in the order they joined, per
        # (Windows desktop, display): one centred cascade each. A window the
        # user moves or resizes, closes or tiles again leaves it.
        self._cascade = {}
        # hwnd -> (place asked for, place the window took): what SmartGrid
        # last gave a floating window. A member found elsewhere was moved by
        # something else and is no longer one.
        self._cascade_given = {}
        # Where a floating window stood when its move or resize started.
        self._free_origins = {}
        self._pending = {}
        self._cancelled_launches = []
        self._late_unmanaged = set()
        # Windows launched by a layout: [end of the grace, restores left] per hwnd.
        self._launch_grace = {}
        self._generation = 0
        self._suppress_events_until = 0.0
        self._interaction_started = {}
        self._placed_at = {}
        self._interacting = set()
        # Windows are being placed: the focus outline would be drawn where a
        # window stands before it moves (or for the tile a swap gives it), so
        # none is drawn until the arrangement ends.
        self._placing = 0
        # Floating or unmanaged windows moved by the user: no rescan until released.
        self._free_moving = set()
        self._move_origins = {}
        # 'move' or 'resize' per window being dragged, and its state at the start.
        self._gesture_kinds = {}
        self._gesture_states = {}
        # Latest pending location event per window: a burst of moves is handled once.
        self._pending_locations = {}
        self._pending_lock = threading.Lock()
        self._guide_callbacks = []
        self._placing_callbacks = []
        self._follow_callbacks = []
        self._layout_callbacks = []
        self._minimize_snapshots = {}
        self._resize_snapshot = None
        self._swap_snapshot = None
        self._swap_hwnd = None
        self._deleted_template = None
        self._last_border = None
        self._last_tiled_selection = None
        # Linked resize in progress: (display_id, future tile, neighbour hwnd
        # or None) per tile; the UI shows each neighbour's live image there.
        self.preview_rectangles = []
        # Areas of the old tiles the images and the held window leave
        # uncovered, where windows not yet placed would show through.
        self.preview_covers = []
        # A gap between two tiles as they are: the covers take its colour.
        self.preview_gap = None
        # Lifecycle events seen during a gesture (a window opened, closed,
        # shown or hidden elsewhere): no rescan while it lasts, one at the
        # release; and the windows that were in the grid when it started.
        self._gesture_lifecycle = False
        self._gesture_windows = set()
        self._pointer_driven = False
        # A linked resize being released: windows already in their tiles are
        # left alone, no placement ghosts over the images.
        self._live_release = False
        # The gesture previewed on a beat: the window held, the pointer when
        # it started, the edges of the held window it has moved, the last
        # sample (held rect, pointer) and the rect last previewed. The UI
        # drives the beat itself, a frame at a time, when it says so.
        self.preview_driven = False
        self._driving = False
        self._preview_dirty = False
        self._preview_hwnd = None
        self._pointer_origin = None
        self._held_edges = set()
        self._preview_sample = None
        self._preview_after = None
        # The pointer confined (ClipCursor) to where the held edges can go,
        # so the held window stops at the limit of the linked resize: the
        # rectangle applied, the edges it was computed for and since when.
        self._cursor_clip = None
        self._clip_edges = None
        self._clip_since = 0.0
        # UI guides drawn by Qt: drag target with its
        # Swap/Move label, the last space switch for the OSD, swap arrows.
        self.drag_guide = None
        self.space_event = None
        self.motion_events = []
        self.swap_event = None
        self._tile_rects = {}
        # Slot guard: apps that grow back out of their tile after placement
        # (GTK, Qt, Electron) are clamped again. Correction times per window;
        # a window that never stays in its tile is left alone until placed again.
        self._guard_fixed = {}
        self._guard_released = set()
        # Tiled windows maximized: how, as the event told, and whether handled.
        self._maximized = {}
        # The one to check again: (hwnd, foreground before, steps left, since,
        # whether it has had the foreground).
        self._raise_check = None
        # The window in front as each space was left.
        self._space_front = {}
        # The display a space switch emptied under the keyboard: [display,
        # the window Windows activated instead, when]. Shortcuts keep that
        # display until the user focuses another window.
        self._space_target = None
        # The window just raised, when to make sure it is not always on top,
        # and how many more times.
        self._topmost_check = None
        # Windows in a native move or resize (start time), known as soon as
        # Windows reports it: the guard never clamps a window the user has
        # just grabbed, even before the runtime has handled the gesture.
        self._native_gestures = {}
        self._last_guard = 0.0
        self._last_realign = 0.0
        # A move seen during a window's cooldown is checked again at its end.
        self._guard_recheck = None
        self._last_display_change = 0.0
        # An automatic arrangement held while the displays settle.
        self._reflow_due = False
        self._screens_changed = 0.0
        self._closed = False
        self._last_reconcile = 0.0
        self._last_preview = 0.0
        self._interaction_minimums = {}
        session=repository.load_session()
        self.active_spaces.update(session.get('active_spaces',{}))
        for entry in session.get('pending',[]):
            key=(entry['display_id'],entry['space'],entry['index'])
            profile=self.profiles.get(key[:2])
            if profile and key[2]<len(profile.assignments) and profile.assignments[key[2]] and profile.assignments[key[2]].app_id==entry['app_id']:
                self._pending[key]={'app_id':entry['app_id'],'generation':self._generation,
                    'created_utc':entry['created_utc'],'created':time.monotonic()-max(0,time.time()-entry['created_utc'])}
        self._session_signature=None
        self._desktop_id=getattr(backend,'desktop_id',None)
        # The windows of the tiles are not written before they are found again.
        self._session_ready = False
        self.refresh(auto=False)
        self._bind_restored_profiles(session.get('windows',[]))
        self._session_ready = True
        try: self._save_session()
        except OSError as error:
            self.last_error='Cannot save the runtime session: '+str(error)
            log.exception('Unable to save runtime session')

    @staticmethod
    def _process_key(ref):
        """The process of a window, the same for every run of SmartGrid; '' when
        Windows did not tell when it was created."""
        key = ref.generation.rpartition(':')[0]
        return '' if key.endswith(':') else key

    def _bind_same_windows(self, entries):
        """SmartGrid was restarted and these windows stayed open: each returns to
        its tile. The entries of other windows are ignored."""
        bound=set()
        for entry in entries:
            window=self._window(entry['hwnd'])
            if (window is None or window.ref.pid!=entry['pid'] or self._process_key(window.ref)!=entry['process']
                    or window.app_id!=entry['app_id'] or not self._eligible(window,placed=True)
                    or entry['display_id'] not in (window.display_id,window.display_id.split('@desktop:',1)[0])):
                continue
            profile=self.profiles.get((window.display_id,entry['space']))
            if profile is None or entry['index']>=len(profile.assignments): continue
            assignment=profile.assignments[entry['index']]
            if (assignment is None or assignment.window_id or assignment.app_id!=window.app_id
                    or any(a and a.window_id==window.ref.hwnd for a in profile.assignments)):
                continue
            assignment.window_id=window.ref.hwnd;bound.add(window.ref.hwnd)
        for hwnd in bound:
            window=self._window(hwnd)
            space=self.active_spaces.get(window.display_id,0)
            active=self.profiles.get((window.display_id,space))
            if active and any(a and a.window_id==hwnd for a in active.assignments):
                continue
            if window.state=="minimized":
                # Quitting leaves the windows of hidden spaces minimized: they are
                # parked again, so showing their space brings them back.
                self._parked.add(hwnd)
                continue
            # Shown again meanwhile, through the taskbar: it joins the displayed
            # space at the next arrangement, as it does while SmartGrid runs.
            for (display_id,other),profile in self.profiles.items():
                if display_id==window.display_id and other!=space:
                    for assignment in profile.assignments:
                        if assignment and assignment.window_id==hwnd:
                            assignment.window_id=None
        return bound

    def _bind_restored_profiles(self, entries=()):
        """Rebind persisted occupants after a restart; forget apps that are closed.

        Profiles are stored without HWNDs. A regular occupant whose application
        is no longer open is not a launch request (only pins and
        real pending launches stay reserved), so it must not become OPENS ON APPLY.
        The windows that stayed open return to their tiles. Then, in the active
        space, the pins choose first; a hidden space must not take the windows
        of the displayed one.
        """
        with self._lock:
            same=self._bind_same_windows(entries)
            pending={(key[0].split('@desktop:',1)[0],key[1],key[2]) for key in self._pending}
            for (display_id,space),profile in self.profiles.items():
                used={a.window_id for a in profile.assignments if a and a.window_id}|same
                if space==self.active_spaces.get(display_id,0):
                    for index,assignment in enumerate(profile.assignments):
                        if not assignment or assignment.window_id or not assignment.pinned:
                            continue
                        window=self._free_window(assignment.app_id,display_id,used)
                        if window:
                            used.add(window.ref.hwnd)
                            # A pending launch binds its window at the start.
                            if (display_id.split('@desktop:',1)[0],space,index) not in pending:
                                assignment.window_id=window.ref.hwnd
                for index,assignment in enumerate(profile.assignments):
                    if not assignment or assignment.window_id or assignment.pinned:
                        continue
                    if (display_id.split('@desktop:',1)[0],space,index) in pending:
                        continue
                    window=next((w for w in self.windows if w.app_id==assignment.app_id and w.display_id==display_id
                                 and self._eligible(w) and w.ref.hwnd not in used),None)
                    if window:
                        assignment.window_id=window.ref.hwnd;used.add(window.ref.hwnd)
                    else:
                        profile.assignments[index]=None
                if self.settings.compact_close:
                    profile.assignments=compact_assignments(profile.assignments)
                while profile.assignments and profile.assignments[-1] is None:
                    profile.assignments.pop()

    def _free_window(self, app_id, display_id, used):
        """A window of the app on this display that is not in `used`."""
        candidates=[w for w in self.windows if w.app_id==app_id and w.display_id==display_id
                    and self._eligible(w) and w.ref.hwnd not in used]
        return next((w for w in candidates if w.state=='normal'),next(iter(candidates),None))

    def _migrate_hotkeys(self):
        """Replace retired default shortcuts that the user never changed, and
        drop the shortcuts of actions that no longer exist."""
        from smartgrid.platform.windows.hotkeys import parse_shortcut
        changed = False
        for action in REMOVED_HOTKEYS:
            if self.settings.hotkeys.pop(action, None) is not None:
                changed = True
        for action, old in RETIRED_HOTKEYS.items():
            value = self.settings.hotkeys.get(action)
            try:
                same = bool(value) and parse_shortcut(value.replace('Meta+', 'Win+')) == parse_shortcut(old)
            except ValueError:
                same = False
            if same:
                self.settings.hotkeys[action] = DEFAULT_HOTKEYS[action]
                changed = True
        if changed and not self.repository.read_only:
            self.repository.save_settings(self.settings)

    def subscribe(self, callback):
        self._callbacks.append(callback)

    def subscribe_guides(self, callback):
        """Called when only the drag guides changed (drop target, resize preview)."""
        self._guide_callbacks.append(callback)

    def subscribe_placing(self, callback):
        """Called when the focus outline must go at once: an arrangement
        starts placing windows, or the outlined window closes."""
        self._placing_callbacks.append(callback)

    def _notify_guides(self):
        for callback in list(self._guide_callbacks):
            try:
                callback()
            except Exception:
                log.exception("Guide subscriber failed")

    def subscribe_follow(self, callback):
        """Called with the window of every native move, straight from the
        event thread: the palette follows its edge without waiting for a rescan."""
        self._follow_callbacks.append(callback)

    def _notify_follow(self, hwnd):
        for callback in list(self._follow_callbacks):
            try:
                callback(hwnd)
            except Exception:
                log.exception("Follow subscriber failed")

    def subscribe_layout(self, callback):
        """Called when an arrangement has decided its tiles, before it places
        the windows: pinned-tile cards appear at once."""
        self._layout_callbacks.append(callback)

    # A one-off error stays this long; a condition error (set through
    # _condition_error) stays until its condition is resolved.
    ERROR_LIFETIME = 15.0
    # Without a new window from an application that already has one (s): a
    # pinned tile stays reserved anyway, an unpinned one loses its place.
    PINNED_LAUNCH_WAIT = 30.0
    UNPINNED_LAUNCH_WAIT = 120.0

    @property
    def last_error(self):
        return self._last_error

    @last_error.setter
    def last_error(self, message):
        self._last_error = message or ""
        self._last_error_at = time.monotonic()

    def _condition_error(self, source, message):
        self._condition_errors[source] = message
        if self._last_error != message:
            self.last_error = message

    def _resolve_error(self, source):
        message = self._condition_errors.pop(source, None)
        if message is not None and self._last_error == message:
            self.last_error = ""

    def _clear_stale_error(self):
        """Before an explicit arrangement: an older error must not read as its failure."""
        if self._last_error and self._last_error not in self._condition_errors.values():
            self.last_error = ""

    def _expire_error(self):
        if (self._last_error and self._last_error not in self._condition_errors.values()
                and time.monotonic() - self._last_error_at > self.ERROR_LIFETIME):
            self.last_error = ""

    def set_ui_action_handler(self, callback):
        self._ui_action = callback

    def _notify(self):
        try: self._save_session()
        except OSError as error:
            self.last_error='Cannot save the runtime session: '+str(error)
            log.exception('Unable to save runtime session')
        # Native arrangements must update a read-only/current Studio view, while
        # retaining every context the user is actively editing.
        for key,draft in list(self.drafts.items()):
            if not draft.dirty and key in self.profiles and draft.profile!=self.profiles[key]:
                draft.profile=deepcopy(self.profiles[key])
        for callback in list(self._callbacks):
            try:
                callback()
            except Exception:
                log.exception("Subscriber failed")

    def _window(self, hwnd):
        return next((w for w in self.windows if w.ref.hwnd == hwnd), None)

    def _display(self, display_id):
        result = next((d for d in self.displays if d.id == display_id), None)
        if result is None:
            raise ValueError("This display is no longer connected.")
        return result

    def _require_desktop(self):
        desktops=getattr(self.backend,'virtual_desktops',None)
        if desktops and desktops.available:
            current=desktops.current(self.backend.foreground())
            if current!=getattr(self.backend,'desktop_id',None) or not current:
                self.refresh(auto=False)
        if not getattr(self.backend,'desktop_known',True):
            raise ValueError('Cannot identify the current Windows desktop; arrangement is suspended.')

    def _ruled_out(self, window, placed=False):
        """Always floating, or a built-in exclusion whose Always floating box was not unticked."""
        if window.app_id in self.settings.included_apps:
            return False
        if window.app_id in self.settings.excluded_apps:
            return True
        if not self.settings.builtin_exclusions:
            return False
        if window.app_id in self.settings.overlay_apps_added:
            return True
        if getattr(self, '_app_names', (None,))[0] is not self.apps:
            self._app_names = (self.apps, {a.id: self._rule_name(a) for a in self.apps})
        name = self._app_names[1].get(window.app_id) or app_display_name(window.app_id)
        words = overlay_words(self.settings.overlay_words_added, self.settings.overlay_words_removed)
        # A window placed in a tile is never taken for a notification by its
        # size: a small tile (a display waking up, tiling turned off and on
        # again) must not rule it out.
        tiled = placed or self._assigned(window.ref.hwnd)
        width, height = (0, 10**6) if tiled else (window.rect.width, window.rect.height)
        reason = excluded_window(window.title, window.app_id, width, height, words)
        if reason == TEAMS_NOTIFICATION and self._fills_a_tile(window):
            # Its link to the tile was lost (a layout restored, a restart) but
            # it still stands in a tile of a dense grid: the main window.
            reason = excluded_window(window.title, window.app_id, 0, 10**6, words)
        return bool(excluded_app(name, words) or reason)

    def _fills_a_tile(self, window):
        """The window stands where a tile is: the one it was given, or one of
        the space displayed on its display."""
        if window.state != "normal":
            return False
        given = self._tile_rects.get(window.ref.hwnd)
        if given and self._close(window.rect, given[1], 8):
            return True
        profile = self.profiles.get((window.display_id, self.active_spaces.get(window.display_id, 0)))
        if profile is None or not any(d.id == window.display_id for d in self.displays):
            return False
        return any(self._close(window.rect, rect, 8) for rect in self._profile_rects(profile))

    @staticmethod
    def _rule_name(app):
        """The name the built-in exclusions are matched on: the Start menu
        name, else the executable's own name. The description of an executable
        missing from the Start menu ('OBS Studio' for obs64) names it for the
        user only: a keyword in it must not exclude the application."""
        if app.installed or not app.executable:
            return app.name
        name = app.executable.replace('/', '\\').rsplit('\\', 1)[-1]
        return name.rsplit('.', 1)[0] if name.lower().endswith(('.exe', '.com')) else name

    def always_floating(self, window):
        """Kept out of the grid by an application rule, not by the user."""
        return window.ref.hwnd not in self._floating and self._ruled_out(window)

    def _assigned(self, hwnd):
        """In a tile of some space, and not floated by the user."""
        return hwnd not in self._floating and any(
            a and a.window_id == hwnd for p in self.profiles.values() for a in p.assignments)

    def _eligible(self, window, placed=False):
        """placed: the window is known to have been in a tile (a restart)."""
        if not window.eligible or window.ref.hwnd in self._floating:
            return False
        # A small window is not taken into the grid; one already placed in a
        # small tile stays there, also once tiling was turned off and on again.
        if (window.state == "normal" and not placed and window.ref.hwnd not in self._tile_rects
                and min(window.rect.width, window.rect.height) <= SMALL_WINDOW
                and not self._assigned(window.ref.hwnd)):
            return False
        return not self._ruled_out(window, placed)

    def _covered(self, display_id, hwnd=None):
        """A maximized or fullscreen window (other than hwnd) hides the
        display's tiles: no drop target is offered there."""
        maximized=getattr(self.backend,'is_maximized',lambda h: False)
        return any(w.ref.hwnd!=hwnd and w.display_id==display_id and
                   (w.state=="fullscreen" or (self._eligible(w) and (w.state=="maximized" or maximized(w.ref.hwnd))))
                   for w in self.windows)

    def _focused_application(self):
        """The application window holding the keyboard, if any."""
        hwnd = getattr(self.backend, "foreground", lambda: None)()
        window = self._window(hwnd)
        if window and window.eligible and window.state != "minimized" and hwnd not in self._parked:
            return hwnd
        return None

    def _focus_moved(self):
        """The foreground changed, as Windows or the user decided."""
        foreground = getattr(self.backend, "foreground", lambda: None)()
        if (self._swap_snapshot is not None and foreground and foreground != self._swap_hwnd
                and not getattr(self.backend, "is_shell_surface", lambda h: False)(foreground)):
            # The swap keys are taken from every application: swap mode ends
            # with the swaps made as soon as the user works elsewhere.
            self.finish_swap(True)
        self._kept_display()

    def _kept_display(self):
        """The display a space switch emptied, while the keyboard is nowhere
        or on the window Windows activated just after the switch."""
        target = self._space_target
        if not target:
            return None
        focused = self._focused_application()
        if focused and target[1] is None and time.monotonic() - target[2] < 1:
            target[1] = focused
        if not any(d.id == target[0] for d in self.displays) or (focused and focused != target[1]):
            self._space_target = None
            return None
        return target[0]

    def current_display_id(self):
        kept = self._kept_display()
        if kept:
            return kept
        foreground = getattr(self.backend, "foreground", lambda: None)()
        window = self._window(foreground)
        if window and window.eligible and any(d.id==window.display_id for d in self.displays):
            return window.display_id
        if not self.displays:
            raise ValueError("No display available.")
        return next((d.id for d in self.displays if d.primary), self.displays[0].id)

    def profile(self, display_id, space):
        if space not in (0, 1, 2):
            raise ValueError("Space must be 1, 2 or 3.")
        key = (display_id, space)
        if key not in self.profiles:
            self.profiles[key] = SpaceProfile(display_id, space,ratio=self.settings.master_ratio)
        return self.profiles[key]

    def draft(self, display_id, space):
        key = (display_id, space)
        if key not in self.drafts:
            self.drafts[key] = Draft(deepcopy(self.profile(display_id, space)))
        return self.drafts[key]

    def _draft_checkpoint(self, display_id, space):
        key = (display_id, space)
        draft = self.draft(*key)
        if not draft.dirty:
            # The windows an edit starts from: the others arrive during it.
            self._draft_windows[key] = {a.window_id for a in draft.profile.assignments if a and a.window_id}
        self._draft_histories.setdefault(key, History(50)).push(draft.profile)

    def _draft_changed(self, display_id, space):
        draft = self.draft(display_id, space)
        draft.dirty = draft.profile != self.profile(display_id, space)
        self._notify()

    def _save(self):
        self.repository.save_layouts(self.templates, self.profiles)
        self._save_session()

    def _save_session(self):
        if not self._session_ready:
            return
        pending=[dict(display_id=key[0],space=key[1],index=key[2],app_id=value['app_id'],
                      created_utc=value.get('created_utc',time.time()-(time.monotonic()-value['created'])))
                 for key,value in sorted(self._pending.items())]
        # Store a wall-clock origin once; polling must not rewrite the file.
        for entry in pending:
            self._pending[(entry['display_id'],entry['space'],entry['index'])]['created_utc']=entry['created_utc']
        windows=[]
        for (display_id,space),profile in sorted(self.profiles.items()):
            for index,assignment in enumerate(profile.assignments):
                window=self._window(assignment.window_id) if assignment and assignment.window_id else None
                process=self._process_key(window.ref) if window else ''
                if process:
                    windows.append(dict(display_id=display_id,space=space,index=index,app_id=assignment.app_id,
                                        hwnd=window.ref.hwnd,pid=window.ref.pid,process=process))
        signature=(repr(pending),repr(windows),tuple(sorted(self.active_spaces.items())))
        if signature!=self._session_signature:
            self.repository.save_session(pending,self.active_spaces,windows)
            self._session_signature=signature

    def refresh_apps(self):
        with self._lock:
            self.apps = self.backend.discover_apps()
            self._apps_listed = True
            self._merge_window_apps()
            self._notify()
        return self.apps

    def _merge_window_apps(self):
        """Add the applications of the open windows missing from self.apps.

        The catalogue is a lazy snapshot: without this a window opened since,
        or one that is in no Start menu, has no name and no icon. The entry of
        such an application follows the backend (its name and icon are read
        after the scan that found it); a Start menu entry is never replaced.
        True when self.apps changed."""
        if getattr(self, '_app_ids', (None,))[0] is not self.apps:
            self._app_ids = (self.apps, {a.id: a for a in self.apps})
        known = self._app_ids[1]
        lookup = getattr(self.backend, 'application', None)
        if lookup is None:
            catalogue = getattr(getattr(self.backend, 'catalogue', None), 'apps', None)
            lookup = catalogue.get if isinstance(catalogue, dict) else None
        if lookup is None:
            return False
        aliases = getattr(self.backend, 'app_aliases', None)
        self.app_aliases = dict(aliases()) if aliases else {}
        wanted = {w.app_id for w in self.windows}
        # A former identity, or an executable in no Start menu (a portable app
        # not running since a restart), still in an arrangement keeps a name,
        # an icon and a launch target.
        wanted |= {a.app_id for p in (*self.profiles.values(), *(d.profile for d in self.drafts.values()), *self.templates)
                   for a in p.assignments if a and (a.app_id in self.app_aliases or a.app_id.startswith('exe:'))}
        apps = None
        for app_id in sorted(wanted):
            current = known.get(app_id)
            if current is not None and current.installed:
                continue
            fresh = lookup(app_id)
            if fresh is None or fresh == current:
                continue
            if apps is None:
                apps = dict(known)
            apps[app_id] = deepcopy(fresh)
        if apps is None:
            return False
        # A new list: the caches keyed on the list identity are rebuilt.
        self.apps = list(apps.values())
        return True

    def _look_for_apps(self, app_ids):
        """Before an action takes the lock: the files of the portable
        executables it may launch are looked for here, so that one on a dead
        share never holds the scans (the action then finds the result)."""
        resolve = getattr(self.backend, 'resolve_application', None)
        if resolve is None:
            return
        known = {a.id for a in self.apps}
        for app_id in dict.fromkeys(app_ids):
            if app_id.startswith('exe:') and app_id not in known:
                resolve(app_id)

    def _resolve_app(self, app_id):
        """An application missing from self.apps, looked for now (a portable
        executable the scan has not found yet), added to self.apps."""
        resolve = getattr(self.backend, 'resolve_application', None)
        app = resolve(app_id) if resolve else None
        if app is not None:
            # A new list: the caches keyed on the list identity are rebuilt.
            self.apps = [a for a in self.apps if a.id != app.id] + [app]
        return app

    def refresh(self, auto=True):
        with self._lock:
            previous = {w.ref.hwnd: w for w in self.windows}
            previous_profiles=deepcopy(self.profiles)
            previous_error=self.last_error
            previous_pending=set(self._pending)
            self._expire_error()
            old_displays = {d.id: (d.work_area, d.dpi) for d in self.displays}
            self.displays = self.backend.discover_displays()
            desktop=getattr(self.backend,'desktop_id',None)
            if desktop!=self._desktop_id:
                self._desktop_id=desktop
                self.history.clear();self._hide_overlay();self._clear_border()
                self._last_tiled_selection=None
                self._interacting.clear();self._free_moving.clear();self._free_origins.clear();self._move_origins.clear();self._resize_snapshot=None
                self._free_cursor()
                if self._swap_snapshot is not None:
                    # Never roll an old-desktop snapshot onto the new desktop.
                    self._swap_snapshot=None;self._swap_hwnd=None
                    if self._hotkeys:
                        self.hotkey_conflicts=self._hotkeys.register(DEFAULT_HOTKEYS | self.settings.hotkeys)
            self.windows = self.backend.discover_windows()
            apps_changed = self._merge_window_apps()
            for window in self.windows:
                window.floating = window.ref.hwnd in self._floating or self._ruled_out(window)
            live = {w.ref.hwnd: w for w in self.windows}
            for display in self.displays:
                base=display.id.split('@desktop:',1)[0]
                if base!=display.id:
                    if base in self.active_spaces:
                        self.active_spaces.setdefault(display.id,self.active_spaces.pop(base))
                    for old_key in [key for key in self.profiles if key[0]==base]:
                        profile=self.profiles.pop(old_key);profile.display_id=display.id
                        self.profiles[(display.id,old_key[1])]=profile
                    for old_key,value in list(self.repository.variants.items()):
                        if value.get('display_id')==base:
                            profile=SpaceProfile.from_dict(value);profile.display_id=display.id
                            self.repository.variants.pop(old_key)
                            self.repository.remember_variant(profile)
                self.active_spaces.setdefault(display.id, 0)
                self.profile(display.id, self.active_spaces[display.id])
            changed = old_displays != {d.id: (d.work_area, d.dpi) for d in self.displays}
            # A virtual desktop switch renames the displays: not a change of the screens.
            screens = lambda displays: {i.split('@desktop:', 1)[0]: v for i, v in displays.items()}
            if old_displays and screens(old_displays) != screens({d.id: (d.work_area, d.dpi) for d in self.displays}):
                self._last_display_change = self._screens_changed = time.monotonic()
            settling = time.monotonic() - self._screens_changed < DISPLAY_SETTLE
            layout_changed = changed or (self._reflow_due and not settling)
            closed = set(previous) - set(live)
            created = set(live) - set(previous)
            # HWND reuse must never restore a different application/process generation.
            replaced = {h for h in previous.keys() & live.keys() if previous[h].ref != live[h].ref}
            # A window hidden before it is destroyed (Electron apps such as Bruno)
            # is already ineligible when it closes: its tile still counts.
            assigned = {a.window_id for p in self.profiles.values() for a in p.assignments if a and a.window_id}
            for hwnd in closed | replaced:
                self._originals.pop(hwnd, None)
                self._tile_rects.pop(hwnd, None)
                self._guard_fixed.pop(hwnd, None);self._guard_released.discard(hwnd)
                self._maximized.pop(hwnd, None)
                self._free_moving.discard(hwnd)
                self._floating.discard(hwnd)
                self._leave_cascade(hwnd)
                self._late_unmanaged.discard(hwnd)
                self._launch_grace.pop(hwnd, None)
                self._parked.discard(hwnd)
                self._hidden_by_template.discard(hwnd)
                self._manual_minimized.discard(hwnd)
                for profile in self.profiles.values():
                    for index, assignment in enumerate(profile.assignments):
                        if assignment and assignment.window_id == hwnd:
                            assignment.window_id = None
                            if not assignment.pinned and self.settings.compact_close:
                                profile.assignments[index] = None
            changed |= bool(closed or created or replaced)
            states = {}
            layout_changed |= any(self._eligible(previous[h]) for h in closed|replaced) or bool((closed|replaced) & assigned) or any(self._eligible(live[h]) for h in created|replaced)
            # Hidden, shown, cloaked or excluded by a new title: the window
            # leaves or joins the grid without being closed or created.
            layout_changed |= self._unmaximize_launched()
            flipped = sorted(h for h in previous.keys() & live.keys() if self._eligible(previous[h]) != self._eligible(live[h]))
            layout_changed |= bool(flipped)
            if flipped:
                states.update({h: ('eligible' if self._eligible(previous[h]) else live[h].exclusion_reason or 'excluded',
                                   'eligible' if self._eligible(live[h]) else live[h].exclusion_reason or 'excluded') for h in flipped})
            for hwnd, window in live.items():
                old = previous.get(hwnd)
                if window.state == "normal":
                    if hwnd in self._maximized and not getattr(self.backend, "is_maximized", lambda h: False)(hwnd):
                        self._maximized.pop(hwnd, None)
                elif window.state == "maximized" and old and old.state == "normal":
                    # Its own event may be late or lost.
                    self._front_maximized(hwnd)
                elif window.state == "maximized":
                    self._maximized.setdefault(hwnd, {"handled": True})["handled"] = True
                if old and window.state != old.state:
                    changed = True
                    states[hwnd] = (old.state, window.state)
                    layout_changed |= self._eligible(window) or self._eligible(old)
                    if window.state == "minimized" and hwnd not in self._parked and hwnd not in self._hidden_by_template:
                        context = (window.display_id, self.active_spaces.get(window.display_id, 0))
                        self._minimize_snapshots[hwnd] = (context, deepcopy(self.profile(*context)),
                                                        {a.window_id for a in self.profile(*context).assignments if a and a.window_id})
                        self._manual_minimized.add(hwnd)
                    elif window.state == "normal" and hwnd in self._manual_minimized:
                        self._manual_minimized.discard(hwnd)
                        saved = self._minimize_snapshots.pop(hwnd, None)
                        if saved and self.active_spaces.get(saved[0][0], 0) == saved[0][1]:
                            current = self.profile(*saved[0])
                            occupants = {a.window_id for a in current.assignments if a and a.window_id} | {hwnd}
                            if saved[2] == occupants and all(h in live for h in occupants):
                                self.profiles[saved[0]] = saved[1]
                    if window.state == "normal" and hwnd in self._parked:
                        self._parked.discard(hwnd)
                        # Restoring manually through taskbar brings the window into active space.
                        profile = self.profile(window.display_id, self.active_spaces.get(window.display_id, 0))
                        if not any(a and a.window_id == hwnd for a in profile.assignments):
                            profile.assignments.append(Assignment(window.app_id, hwnd))
            # A tile is only released when the arrangement below can follow.
            released = self._bind_pending(auto and not self._interacting and self._swap_snapshot is None)
            layout_changed |= released
            changed |= previous_pending != set(self._pending)
            if auto and self.running and not self.paused and layout_changed and settling:
                # A display waking up goes through transient modes and work
                # areas: arranged once it has settled, never on the way.
                if not self._reflow_due:
                    log.info('Automatic arrangement held while the displays settle')
                self._reflow_due = True
            elif auto and self.running and not self.paused and layout_changed and not self._interacting and self._swap_snapshot is None:
                log.info('Automatic arrangement: closed %s, created %s, replaced %s, states %s',
                         sorted(closed), sorted(created), sorted(replaced), states)
                # A window closed with "Close gaps when closing" off leaves its
                # gap: the compaction for minimized windows must not fill it.
                self._reflow_all(include_new=True, compact=bool((closed or released) and self.settings.compact_close),
                                 keep_gaps=bool(closed & assigned) and not self.settings.compact_close)
            elif auto and layout_changed:
                # Said in the log: windows that changed and were not arranged.
                log.info('No automatic arrangement (closed %s, created %s): %s', sorted(closed), sorted(created),
                         'not running' if not self.running else 'paused' if self.paused else
                         f'window {sorted(self._interacting)} held' if self._interacting else 'swap mode')
            self._update_border()
            if changed or apps_changed or previous!=live or previous_profiles!=self.profiles or previous_error!=self.last_error:
                self._notify()
        return self.windows

    def start_runtime(self):
        if self._thread and self._thread.is_alive():
            return
        self._stop_event.clear()
        self.backend.start_events(self._enqueue_event)
        self._thread = threading.Thread(target=self._event_loop, name="SmartGrid-controller", daemon=True)
        self._thread.start()
        try:
            from smartgrid.platform.windows.hotkeys import HotkeyManager
            if getattr(self.backend, "is_fake", False):
                self._hotkeys = None
            else:
                self._hotkeys = HotkeyManager(lambda action: self._queue.put({"type": "hotkey", "action": action}))
                self.hotkey_conflicts = self._hotkeys.register(DEFAULT_HOTKEYS | self.settings.hotkeys)
        except (OSError, RuntimeError, ImportError):
            log.exception("Global hotkeys unavailable")
            self.last_error = "Global shortcuts are unavailable; the tray menu remains available."

    def _enqueue_event(self, event):
        """Queue a native event; location events are coalesced per window, so a
        drag never waits behind a backlog of positions already out of date."""
        kind = event.get("type")
        if kind == "display_change":
            self._last_display_change = time.monotonic()
        if kind in ("move_start", "resize_start", "movesize_start") and event.get("hwnd"):
            self._native_gestures[event["hwnd"]] = time.monotonic()
        elif kind in ("move_end", "resize_end", "movesize_end", "destroyed"):
            self._native_gestures.pop(event.get("hwnd"), None)
        if kind in ("destroyed", "hidden") and event.get("hwnd") in self._tile_rects:
            # A tiled window is gone: the outline (still drawn on it, or on a
            # window about to move) goes now, before the rescan finds it closed.
            self._notify_placing()
        if event.get("type") in ("location", "location_change") and event.get("hwnd"):
            self._notify_follow(event["hwnd"])
            if event["hwnd"] in self._tile_rects:
                try:
                    self._note_maximized(event["hwnd"])
                    note = self._maximized.get(event["hwnd"])
                    # Brought to the front from here too, before the queue: its
                    # neighbours are seen in front of it until then.
                    if note and not note["handled"] and note["by_hand"] and self._lock.acquire(blocking=False):
                        try:
                            self._front_maximized(event["hwnd"])
                        finally:
                            self._lock.release()
                except Exception:
                    log.exception("Maximized window could not be read")
            # A tiled window resizing itself is clamped from here, before the
            # queue, when nothing else holds the runtime (no arrangement, rescan
            # or gesture handling); otherwise the queued event clamps it.
            if event["hwnd"] in self._tile_rects and event["hwnd"] not in self._native_gestures and self._lock.acquire(blocking=False):
                try:
                    self._guard_slots(only=event["hwnd"])
                except Exception:
                    log.exception("Slot guard failed")
                finally:
                    self._lock.release()
            with self._pending_lock:
                queued = event["hwnd"] in self._pending_locations
                self._pending_locations[event["hwnd"]] = event
            if queued:
                return
        self._queue.put(event)

    def _event_loop(self):
        last_event = time.monotonic()
        while not self._stop_event.is_set():
            recheck = self._guard_recheck
            wait = .2 if recheck is None else min(.2, max(0.0, recheck - time.monotonic()))
            if self._preview_hwnd is not None and not self.preview_driven:
                wait = min(wait, max(0.0, self._last_preview + PREVIEW_INTERVAL - time.monotonic()))
            try:
                event = self._queue.get(timeout=wait)
                last_event = time.monotonic()
            except queue.Empty:
                event = None
            if time.monotonic() - self._last_guard >= .2 or (recheck is not None and time.monotonic() >= recheck):
                self._guard_recheck = None
                try:
                    self._guard_slots()
                except Exception:
                    log.exception("Slot guard failed")
            self._realign_surfaces()
            self._end_stale_gestures()
            if (self._reflow_due and time.monotonic() - self._screens_changed >= DISPLAY_SETTLE and self.running
                    and not self.paused and not self._interacting and self._swap_snapshot is None):
                try:
                    self.refresh(auto=True)
                except Exception:
                    self._reflow_due = False
                    log.exception("Held arrangement failed")
            if self._raise_check is not None and time.monotonic() >= self._raise_check[3] + self._raise_check[2][0]:
                try:
                    self._recheck_front()
                except Exception:
                    self._raise_check = None
                    log.exception("Maximized window could not be checked")
            if self._topmost_check is not None and time.monotonic() >= self._topmost_check[1]:
                try:
                    self._recheck_topmost()
                except Exception:
                    self._topmost_check = None
                    log.exception("Raised window could not be checked")
            if self._cursor_clip is not None and (not self._interacting or time.monotonic() - self._clip_since > 120):
                # Never a pointer trapped without a gesture.
                with self._lock:
                    self._free_cursor()
            if self._preview_hwnd is not None and not self.preview_driven and time.monotonic() - self._last_preview >= PREVIEW_INTERVAL:
                # The gesture goes on between events (a slow application, the
                # pointer past its minimum size): previewed from the pointer.
                try:
                    self._tick_preview()
                except Exception:
                    log.exception("Gesture preview failed")
            if event is None:
                if time.monotonic() - last_event < 1.0:
                    continue
                last_event = time.monotonic()
                event = {"type": "reconcile"}
            try:
                if event.get("type") in ("location", "location_change") and event.get("hwnd"):
                    with self._pending_lock:
                        event = self._pending_locations.pop(event["hwnd"], event)
                if event.get("type") == "hotkey":
                    self.handle_action(event["action"])
                else:
                    self._handle_event(event)
            except Exception as error:
                log.exception("Runtime command failed")
                self.last_error = str(error)
                self._notify()

    def _realign_surfaces(self):
        """Every 0.2 s, have the backend put the rendering surface of each
        tiled window back in its frame (Chromium leaves it offset after a
        display change). Apart from the slot guard, which often has nothing
        to do: this holds whatever the guard decides."""
        now = time.monotonic()
        if (not self.running or self.paused or self._interacting or self._native_gestures
                or now - self._last_realign < .2):
            return
        self._last_realign = now
        realign = getattr(self.backend, "realign_surfaces", None)
        if realign is None:
            return
        # Tiles change on other threads: a copy is read.
        for hwnd in list(self._tile_rects):
            try:
                realign(hwnd)
            except Exception:
                log.exception("Surfaces of %s could not be realigned", hwnd)

    def _guard_slots(self, only=None):
        """Clamp tiled windows that grew or moved out of their tile on their
        own: no window can be stopped from resizing itself, but it goes back
        at once. Runs on each move of a tiled window (only) and every 0.2 s
        as a safety net. Only with Force windows into their tiles: a window
        kept at its minimum size is meant to overflow."""
        with self._lock:
            now = time.monotonic()
            if only is None:
                self._last_guard = now
                # A gesture whose end was never reported (window destroyed
                # meanwhile) does not disable the guard for good.
                for hwnd, started in list(self._native_gestures.items()):
                    if now - started > 120 or not self.backend.alive(hwnd):
                        self._native_gestures.pop(hwnd, None)
            if (not self.running or self.paused or not self.settings.force_resize or self._interacting
                    or self._native_gestures
                    or self._swap_snapshot is not None or now - self._last_display_change < 1.0
                    or not getattr(self.backend, 'desktop_known', True)):
                return
            maximized = getattr(self.backend, "is_maximized", lambda h: False)
            minimized = getattr(self.backend, "is_minimized", lambda h: False)
            for display in self.displays:
                profile = self.profile(display.id, self.active_spaces.get(display.id, 0))
                for assignment in profile.assignments:
                    hwnd = assignment.window_id if assignment else None
                    if only is not None and hwnd != only:
                        continue
                    tile = self._tile_rects.get(hwnd)
                    window = self._window(hwnd)
                    if (not tile or tile[0] != display.id or not window or window.state != "normal"
                            or hwnd in self._floating or hwnd in self._manual_minimized or not self._eligible(window)
                            or hwnd in self._guard_released):
                        continue
                    due = self._guard_fixed.get(hwnd, (0.0,))[-1] + self._guard_cooldown(hwnd, now)
                    if now < due:
                        if only is not None:
                            # Moved again during its cooldown: checked at its end,
                            # not up to 0.2 s later.
                            self._guard_recheck = min(due, self._guard_recheck or due)
                        continue
                    rect = self.backend.window_rect(hwnd)
                    if not rect or (abs(rect.x - tile[1].x) <= 8 and abs(rect.y - tile[1].y) <= 8 and
                                    abs(rect.width - tile[1].width) <= 8 and abs(rect.height - tile[1].height) <= 8):
                        continue
                    if (maximized(hwnd) or minimized(hwnd) or not self.backend.alive(hwnd)
                            or not getattr(self.backend, "is_visible", lambda h: True)(hwnd)):
                        # Hidden (an app going to the tray) is left alone too.
                        continue
                    moved = abs(rect.x - tile[1].x) > 8 or abs(rect.y - tile[1].y) > 8
                    if moved and getattr(self.backend, "mouse_down", lambda: False)():
                        # Moved while the mouse button is held: a window dragged
                        # by the application's own code (no native move
                        # reported) is never pulled back under the cursor; it is
                        # checked again once released. Growing in place is
                        # clamped at once.
                        continue
                    monitor = getattr(self.backend, "window_monitor", lambda h: None)(hwnd)
                    if monitor and (monitor[1] != display.work_area or (
                            abs(rect.width - monitor[0].width) <= 2 and abs(rect.height - monitor[0].height) <= 2)):
                        # Displays changing (not rescanned yet: the tile may be
                        # stale or off screen), or a video or game going
                        # fullscreen: never pulled back into the tile.
                        continue
                    self._guard_fixed[hwnd] = tuple(t for t in self._guard_fixed.get(hwnd, ()) if now - t < 3) + (now,)
                    # Growing back right after each clamp (10 times in 3 s), not
                    # now and then like an app reacting to clicks: let it be.
                    if len(self._guard_fixed[hwnd]) >= 10:
                        # It grows back whatever we do: no endless flicker; it
                        # overflows as before until an arrangement places it.
                        self._guard_released.add(hwnd)
                        log.info("Slot guard released %s (%s): it keeps resizing itself", hwnd, window.app_id)
                        continue
                    log.info("Re-clamp %s (%s) to its tile: %s -> %s", hwnd, window.app_id, rect, tile[1])
                    # Direct clamp, no wait for stability: if the window grows
                    # back, its next move event clamps it again.
                    clamp = getattr(self.backend, "clamp", None)
                    if clamp:
                        clamp(hwnd, tile[1])
                    else:
                        self.backend.place(hwnd, tile[1], timeout=min(self.settings.tile_timeout, .5),
                                           retries=1, force=True)
            for hwnd in [h for h in self._guard_fixed if now - self._guard_fixed[h][-1] > 3]:
                self._guard_fixed.pop(hwnd)

    def _note_maximized(self, hwnd):
        """Read as soon as a tiled window is maximized, on the event thread: the
        runtime may handle it later, the pointer gone. By hand when the pointer
        is where the title bar of its tile was: an application maximizing
        itself in the background is left where it is."""
        if not getattr(self.backend, "is_maximized", lambda h: False)(hwnd):
            self._maximized.pop(hwnd, None)
            return
        if hwnd in self._maximized or not hasattr(self.backend, "windows_above"):
            return
        tile, window, pointer = self._tile_rects.get(hwnd), self._window(hwnd), self._pointer()
        display = next((d for d in self.displays if tile and d.id == tile[0]), None)
        by_hand = False
        if tile and display and pointer and hwnd not in self._interacting and hwnd not in self._native_gestures:
            # A window kept at its minimum size overflows its tile.
            rects = [tile[1]] + ([window.rect] if window and window.state == "normal" else [])
            by_hand = self.backend.window_at(pointer) == hwnd and any(
                r.contains(*pointer) and pointer[1] - r.y <= TITLE_BAR * display.dpi / 96 for r in rects)
        # Never over a note the other thread has just taken.
        self._maximized.setdefault(hwnd, {"by_hand": by_hand, "time": time.monotonic(), "handled": False,
                                          "foreground": self.backend.foreground()})

    def _covering(self, hwnd):
        """The tiled windows of its display in front of a tiled window, still
        maximized; none when it is not to be brought to the front."""
        tile = self._tile_rects.get(hwnd)
        if (not tile or self._swap_snapshot is not None or not getattr(self.backend, "desktop_known", True)
                or not self._is_tiled(hwnd) or not self.backend.is_maximized(hwnd)):
            return []
        tiled = {w.ref.hwnd for w in self.windows if w.display_id == tile[0] and w.state == "normal"
                 and self._is_tiled(w.ref.hwnd)}
        return [h for h in self.backend.windows_above(hwnd) if h in tiled]

    def _front_maximized(self, hwnd):
        """A tiled window maximized from its own title bar comes to the front.
        Windows raises a window on the click that activates it, but an
        application drawing its own buttons (GitHub Copilot) may be maximized
        without being raised: its neighbours stayed in front of it."""
        self._note_maximized(hwnd)
        note = self._maximized.get(hwnd)
        if not note or note["handled"]:
            return
        if self._interacting and hwnd not in self._interacting:
            # Another window is held: at the rescan that follows its release.
            return
        # Once per maximization: by a drag to the top of the screen, it is not
        # brought to the front at a later event either.
        note["handled"] = True
        if not note["by_hand"] or hwnd in self._interacting or time.monotonic() - note["time"] > 2:
            return
        before = note["foreground"]
        foreground = self.backend.foreground()
        if foreground and foreground not in (hwnd, before):
            return  # Another window was activated since.
        covering = self._covering(hwnd)
        if covering:
            if foreground == hwnd:
                self._raise_covered(hwnd, covering)
            else:
                accepted = self.backend.activate(hwnd)
                log.info("Maximized %s was left behind %s: activated after %.0f ms (%s, foreground was %s)", hwnd, covering,
                         (time.monotonic() - note["time"]) * 1000, "accepted" if accepted else "refused", foreground)
        self._raise_check = (hwnd, before, (.2, .5, 1.0), time.monotonic(), self.backend.foreground() == hwnd)

    def _front_recalled(self, hwnd, before):
        """The window of a clicked card or of a space shown again, minimized while
        maximized, comes back maximized and shown without being activated: the windows used meanwhile
        stayed in front of it."""
        if not hasattr(self.backend, "windows_above") or not self.backend.is_maximized(hwnd):
            return
        # Not once more for its own event.
        self._maximized[hwnd] = {"handled": True}
        accepted = self.backend.activate(hwnd)
        log.info("Recalled %s is maximized: activated (%s, foreground was %s)", hwnd,
                 "accepted" if accepted else "refused", before)
        self._raise_check = (hwnd, before, (.2, .5, 1.0), time.monotonic(), accepted)

    def _raise_covered(self, hwnd, covering):
        raised = self.backend.raise_window(hwnd)
        self._topmost_check = (hwnd, time.monotonic() + .2, 10)
        log.info("Maximized %s active but behind %s: raised (%s)", hwnd, covering, "accepted" if raised else "refused")

    def _recheck_front(self):
        """Active but still behind a moment later: raised. Never when the
        keyboard is in another window, which it would cover, nor once another
        window was activated."""
        with self._lock:
            hwnd, before, steps, since, active = self._raise_check
            self._raise_check = None
            foreground = self.backend.foreground()
            if self._interacting or foreground and foreground != hwnd and (active or foreground != before):
                return
            covering = self._covering(hwnd)
            if covering and foreground == hwnd:
                self._raise_covered(hwnd, covering)
            elif covering and foreground and (len(steps) == 3 or self._pointer() and
                                              self.backend.window_at(self._pointer()) == hwnd):
                # Refused the first time (seen with Copilot): asked again, the
                # foreground has not changed since the click. Later, only with
                # the pointer still on it: gone to a tile, the user gave up.
                active = accepted = self.backend.activate(hwnd)
                log.info("Maximized %s still behind %s, foreground is %s: activated again (%s)", hwnd, covering, foreground,
                         "accepted" if accepted else "refused")
            if steps[1:] and self.backend.is_maximized(hwnd):
                self._raise_check = (hwnd, before, steps[1:], since, active or foreground == hwnd)

    def _recheck_topmost(self):
        """Windows handles the two requests of raise_window later, in the
        window's own thread: read again that it is back to normal."""
        with self._lock:
            hwnd, _, tries = self._topmost_check
            self._topmost_check = None
            if self.backend.alive(hwnd) and self.backend.is_topmost(hwnd):
                self.backend.drop_topmost(hwnd)
                # A window that does not answer handles it once it does.
                self._topmost_check = (hwnd, time.monotonic() + .5, tries - 1) if tries > 1 else None
                log.warning("Raised %s was left always on top: put back", hwnd)
                if not self._topmost_check:
                    log.error("Raised %s does not answer: still always on top", hwnd)

    def _guard_cooldown(self, hwnd, now):
        """Corrected again at once, unless the window keeps growing back
        (5 corrections in 1 s): then at most every 0.22 s, no fight."""
        recent = [t for t in self._guard_fixed.get(hwnd, ()) if now - t < 1]
        return .22 if len(recent) >= 5 else .03

    def _read_held(self, hwnd):
        """The held window's record brought up to date without a rescan:
        where it is, on which display, and whether Windows maximized or
        minimized it at the release (a drop on the top of the screen)."""
        live, held = self.backend.window_rect(hwnd), self._window(hwnd)
        if not live or not held:
            return
        x, y = live.x + live.width / 2, live.y + live.height / 2
        display = next((d for d in self.displays if d.work_area.contains(x, y)), None)
        state = "maximized" if getattr(self.backend, "is_maximized", lambda h: False)(hwnd) else \
            "minimized" if getattr(self.backend, "is_minimized", lambda h: False)(hwnd) else held.state
        held = replace(held, rect=live, display_id=display.id if display else held.display_id, state=state)
        self.windows = [held if w.ref == held.ref else w for w in self.windows]

    def _end_stale_gestures(self):
        """A gesture whose end Windows never reported is ended after two
        minutes without the mouse button held: nothing is rescanned or
        arranged while one lasts. A long resize still held goes on."""
        now = time.monotonic()
        stale = [h for h in list(self._interacting) if now - self._interaction_started.get(h, now) > 120]
        if stale and getattr(self.backend, "mouse_down", lambda: False)():
            return
        for hwnd in stale:
            log.warning("Gesture on %s never ended: ended now", hwnd)
            try:
                self._handle_event({"type": "move_end", "hwnd": hwnd})
            except Exception:
                log.exception("Gesture end failed")

    def _handle_event(self, event):
        kind, hwnd = event.get("type", ""), event.get("hwnd")
        if kind == "display_change":
            self._last_display_change = time.monotonic()
        with self._lock:
            if kind == "apps":
                # The name or the icon of a running application was read.
                if self._merge_window_apps():
                    self._notify()
                return
            if kind in ("move_start", "resize_start", "movesize_start") and hwnd:
                # Start following the gesture at once: no full rescan here.
                # Only an unknown window needs one.
                if self._window(hwnd) is None:
                    self.refresh(auto=False)
                # Moving a floating or unmanaged window is an ordinary move: no
                # drop target, no snapping, and its reserved tile is kept.
                if not self._is_tiled(hwnd):
                    self._free_moving.add(hwnd)
                    if self._in_cascade(hwnd):
                        self._free_origins[hwnd] = event.get("rect") or getattr(self.backend, "window_rect", lambda h: None)(hwnd)
                    return
                self._interacting.add(hwnd)
                self._interaction_started[hwnd]=time.monotonic()
                self._last_preview=0.0
                self._preview_sample=self._preview_after=None
                self._held_edges=set()
                self._interaction_minimums.clear()
                self._gesture_lifecycle = False
                self._gesture_windows = {w.ref.hwnd for w in self.windows if self._eligible(w)}
                w = self._window(hwnd)
                if w:
                    # Where the window and the pointer were when Windows
                    # started the gesture, as the event tells (read on the
                    # event thread at once): the runtime may handle it a few
                    # pixels later, which would be lost or, on Escape, not
                    # be seen as a cancel.
                    rect = event.get("rect") or getattr(self.backend, "window_rect", lambda h: None)(hwnd) or w.rect
                    self._move_origins[hwnd] = (rect, w.display_id)
                    self._pointer_origin = event.get("cursor") or self._pointer()
                    self._preview_hwnd = hwnd
                    # Windows reports every move or resize loop as move_start.
                    kind = "resize" if kind == "resize_start" else \
                        getattr(self.backend, "gesture_kind", lambda h: None)(
                            hwnd, **({"pressed": event["pressed"]} if "pressed" in event else {}))
                    # The edges held, as the window tells (an edge inside the
                    # frame of an application drawing its own, too): the
                    # neighbours follow from the first pixel, before it moved.
                    edges = getattr(self.backend, "grab_edges", lambda h: None)(hwnd)
                    if edges:
                        kind = "resize"
                        self._held_edges = set(edges)
                    self._gesture_kinds[hwnd] = kind
                    # Followed from the pointer only when it holds an edge: from
                    # the keyboard (Alt+Space, Size) Windows puts it in the
                    # middle, then on the edge sized.
                    self._pointer_driven = kind == "resize"
                    # Its own state for undo; the full snapshot is taken only for a resize.
                    state = self.backend.snapshot(hwnd)
                    live = getattr(self.backend, "window_rect", lambda h: None)(hwnd)
                    if state and live and event.get("rect") and live != rect and state.get("rect"):
                        # Read a few pixels into the gesture: as it was when
                        # the gesture started.
                        moves = (rect.x - live.x, rect.y - live.y, rect.right - live.right, rect.bottom - live.bottom)
                        state = {**state, "rect": [rect.x, rect.y, rect.width, rect.height]}
                        if state.get("placement"):
                            state["placement"] = {**state["placement"], "normal": [a + d for a, d in zip(state["placement"]["normal"], moves)]}
                    self._gesture_states[hwnd] = (w.ref, state)
                    log.info("Gesture %s on %s (%s) from %s", kind or "unknown", hwnd, w.app_id, rect)
                    if kind != "move":
                        # Minimum sizes asked here, not on the UI's beat: a
                        # busy application takes up to 100 ms to answer.
                        profile = self.profile(w.display_id, self.active_spaces.get(w.display_id, 0))
                        for assignment in profile.assignments:
                            if assignment and assignment.window_id and assignment.window_id not in self._interaction_minimums:
                                self._interaction_minimums[assignment.window_id] = self.backend.min_size(assignment.window_id)
                        index = next((i for i, a in enumerate(profile.assignments) if a and a.window_id == hwnd), None)
                        if index is not None:
                            rects = self._profile_rects(profile)
                            # Where the covers take their colour: read before
                            # anything moves.
                            self.preview_gap = self._gap_sample(w.display_id, rects, index)
                            if edges:
                                self._confine_pointer(rects, index, self._gesture_minimums(profile, rects))
                    # The UI starts its own beat for the gesture.
                    self._notify_guides()
                return
            if kind in ("move_end", "resize_end", "movesize_end") and hwnd:
                if hwnd in self._free_moving:
                    # One rescan at release: display and size of the moved window.
                    self._free_moving.discard(hwnd)
                    origin = self._free_origins.pop(hwnd, None)
                    # Moved or resized by hand: its place is the user's now. A
                    # click on its title bar moves nothing and keeps it.
                    if origin is not None and getattr(self.backend, "window_rect", lambda h: None)(hwnd) != origin:
                        self._leave_cascade(hwnd)
                    self.refresh(auto=True)
                    return
                if hwnd not in self._interacting:
                    return
                self._interacting.discard(hwnd)
                self._preview_hwnd = None
                original = self._move_origins.pop(hwnd, None)
                gesture = self._gesture_kinds.pop(hwnd, None)
                start_state = self._gesture_states.pop(hwnd, None)
                # A size change made by SmartGrid itself during the gesture (an
                # arrangement running meanwhile) is not a user resize or drop.
                if self._placed_at.get(hwnd,0)>=self._interaction_started.pop(hwnd,time.monotonic()):
                    log.info('Gesture on %s ignored: SmartGrid placed it meanwhile', hwnd)
                    original=None
                # Whatever the arrangement does (or fails to do), the live
                # images go.
                try:
                    if self._gesture_lifecycle:
                        # Windows opened or closed meanwhile: the resize is
                        # made on the layout the preview showed, then they
                        # join or leave the grid.
                        self._read_held(hwnd)
                    else:
                        self.refresh(auto=False)
                    window = self._window(hwnd)
                    if original and window:
                        log.info("Gesture %s on %s ended: %s -> %s", gesture or "unknown", hwnd, original[0], window.rect)
                    if original and window and not (self.running and not self.paused and original[1] in {d.id for d in self.displays} and window.state == "normal"):
                        log.info('Gesture on %s: no drop or resize (%s)', hwnd,
                                 'not running' if not self.running else 'paused' if self.paused else
                                 f'window {window.state}' if window.state != 'normal' else 'its display is gone')
                    if self.running and not self.paused and original and original[1] in {d.id for d in self.displays} and window and window.state == "normal":
                        before, display_id = original
                        if gesture is None and self._travelled(before, window.rect):
                            gesture = "move"
                        after = self._released_rect(window.rect, before) if self.preview_rectangles else window.rect
                        threshold = self._resize_thresholds(gesture)[0]
                        resized = abs(after.width - before.width) > threshold or abs(after.height - before.height) > threshold
                        if window.rect != before or display_id != window.display_id:
                            # Snapshot for undo, taken only now that the gesture
                            # changes something: the current state, with this
                            # window as it was before the gesture.
                            self._resize_snapshot = self._snapshot()
                            if start_state:
                                self._resize_snapshot["windows"][hwnd] = start_state
                        if display_id!=window.display_id:
                            self._native_drop(hwnd,display_id,window.display_id)
                        elif resized and gesture != "move":
                            self._native_resize(hwnd, before, after, self._resize_snapshot, kind=gesture)
                        elif window.rect != before or display_id != window.display_id:
                            self._native_drop(hwnd, display_id, window.display_id)
                    if self._gesture_lifecycle:
                        self.refresh(auto=False)
                    if self.running and not self.paused and \
                            {w.ref.hwnd for w in self.windows if self._eligible(w)} != self._gesture_windows:
                        # Windows opened or closed during the gesture join or
                        # leave the grid now.
                        self._reflow_all(include_new=True, compact=self.settings.compact_close)
                finally:
                    self._gesture_lifecycle = False
                    self._resize_snapshot = None
                    self._interaction_minimums.clear()
                    self._pointer_origin = self._preview_after = None
                    self._free_cursor()
                    self._hide_overlay()
                return
            if kind == "destroyed" and hwnd in self._interacting:
                # Closed while held: its gesture never ends.
                self._interacting.discard(hwnd)
                self._preview_hwnd = None
                for state in (self._move_origins, self._gesture_kinds, self._gesture_states, self._interaction_started):
                    state.pop(hwnd, None)
                self._interaction_minimums.clear()
                self._pointer_origin = self._preview_after = None
                self._free_cursor()
                self._hide_overlay()
            if kind in ("location", "location_change") and hwnd in self._interacting:
                now=time.monotonic()
                if not self.preview_driven and now-self._last_preview>=PREVIEW_INTERVAL:
                    self._last_preview=now
                    self._preview_native_drag(hwnd)
                return
            if kind in ("location", "location_change") and hwnd in self._free_moving:
                # The palette follows from the event thread; a full rescan here
                # would hold Python and make it stutter.
                return
            if kind in ("location", "location_change") and hwnd in self._tile_rects:
                # A tiled window resizing itself goes back before anything else.
                self._guard_slots(only=hwnd)
                self._front_maximized(hwnd)
            # While a window is dragged nothing is rescanned: a rescan holds the
            # runtime and the images stop. Lifecycle events are kept for the
            # release.
            if self._interacting and kind not in ("foreground", "display_change"):
                if kind in ("created", "destroyed", "shown", "hidden", "minimized", "restored"):
                    if not self._gesture_lifecycle:
                        held = sorted(self._interacting)
                        log.info('Window changes kept for the release of %s (held %.1f s)', held,
                                 time.monotonic() - min(self._interaction_started.get(h, time.monotonic()) for h in held))
                    self._gesture_lifecycle = True
                return
            if time.monotonic() < self._suppress_events_until and kind not in ("foreground", "destroyed", "display_change"):
                return
            if kind == "foreground":
                self._focus_moved()
                self._update_border()
                return
            now = time.monotonic()
            if kind in ("location", "location_change", "title", "changed") and now-self._last_reconcile < self.settings.debounce_ms/1000:
                return
            self._last_reconcile = now
            self.refresh(auto=True)

    def _capture(self, hwnd):
        window = self._window(hwnd)
        if window and hwnd not in self._originals:
            self._originals[hwnd] = (window.ref, self.backend.snapshot(hwnd))

    def _in_cascade(self, hwnd):
        return any(hwnd in members for members in self._cascade.values())

    def _leave_cascade(self, hwnd):
        """The others keep their place: the cascade closes up only when the
        next window joins it."""
        self._free_origins.pop(hwnd, None)
        self._cascade_given.pop(hwnd, None)
        self._drop_member(hwnd)

    def _drop_member(self, hwnd):
        for key, members in list(self._cascade.items()):
            if hwnd in members:
                members.remove(hwnd)
                if not members:
                    del self._cascade[key]

    def _floats(self, hwnd):
        window = self._window(hwnd)
        return bool(window) and (hwnd in self._floating or self._ruled_out(window))

    def _prune_cascade(self):
        """Windows that are tiled again (an undo) are no longer members."""
        for hwnd in [h for members in self._cascade.values() for h in members] + list(self._cascade_given):
            if not self._floats(hwnd):
                self._leave_cascade(hwnd)

    def _still_member(self, hwnd, key, area):
        """Whether a member is still where SmartGrid put it. Read live: a move
        without a move loop (Win+Shift+Arrow, a snap, the application itself)
        only tells its new location, and the state held may be out of date."""
        window, given = self._window(hwnd), self._cascade_given.get(hwnd)
        if not window or not given or not self.backend.alive(hwnd) or not self._floats(hwnd):
            self._leave_cascade(hwnd)
            return False
        if (getattr(self.backend, "is_maximized", lambda h: False)(hwnd)
                or getattr(self.backend, "is_minimized", lambda h: False)(hwnd)):
            # Out of the cascade, but it comes back where it was given: that
            # place stays taken (see _taken_places).
            self._drop_member(hwnd)
            return False
        live = getattr(self.backend, "window_rect", lambda h: None)(hwnd)
        if (window.display_id != key[1] or live is None or not self._close(live, given[1])
                or not area.contains(live.x + live.width // 2, live.y + live.height // 2)):
            self._leave_cascade(hwnd)
            return False
        return True

    def _taken_places(self, key, members):
        """Where the floating windows of a display that are not in its
        cascade stand, or will stand again once restored."""
        minimized = getattr(self.backend, "is_minimized", lambda h: False)
        maximized = getattr(self.backend, "is_maximized", lambda h: False)
        taken = []
        for window in self.windows:
            hwnd = window.ref.hwnd
            if hwnd in members or window.display_id != key[1] or not self._floats(hwnd) or not self.backend.alive(hwnd):
                continue
            if minimized(hwnd) or maximized(hwnd):
                given = self._cascade_given.get(hwnd)
                rect = given[1] if given else None
            else:
                rect = getattr(self.backend, "window_rect", lambda h: None)(hwnd)
            if rect:
                taken.append(rect)
        return taken

    @staticmethod
    def _cascade_rects(area, count, minimum=(1, 1), step=CASCADE_STEP):
        """count rectangles of one size (CASCADE_SHARE of the work area, or the
        minimum when larger, never more than the area), each a step down and
        right of the one before, the whole centred on area. A cascade
        reaching the edge starts again from the top, half a step to the right."""
        width = min(max(area.width * CASCADE_SHARE[0] // CASCADE_SHARE[1], minimum[0]), area.width)
        height = min(max(area.height * CASCADE_SHARE[0] // CASCADE_SHARE[1], minimum[1]), area.height)
        per = min(area.width - width, area.height - height) // step + 1
        span = (min(count, per) - 1) * step
        x, y = area.x + (area.width - width - span) // 2, area.y + (area.height - height - span) // 2
        rects = []
        for i in range(count):
            lap, index = divmod(i, per)
            rects.append(Rect(min(x + index * step + lap * (step // 2), area.right - width),
                              y + index * step, width, height))
        return rects

    def _cascade_display(self, window):
        """The display of a window, one on another Windows desktop included:
        its display is then known under the current desktop."""
        base = window.display_id.split("@desktop:", 1)[0]
        return next((d for d in self.displays if d.id == window.display_id), None) or \
            next((d for d in self.displays if d.id.split("@desktop:", 1)[0] == base), None)

    def _place_floating(self, hwnds):
        """Give windows that stop being tiled their place in the cascade of
        their display: the styles from before tiling come back, the size and
        the position do not (after a restart they are those of the tile). A
        window that had no resizable frame keeps its size from before tiling.
        The members already there move to keep the whole centred; one moved,
        minimized or maximized meanwhile is no longer a member. Returns the
        windows that refused."""
        failures, joining, areas = [], {}, {}
        for hwnd in hwnds:
            window = self._window(hwnd)
            if not window:
                continue
            self._leave_cascade(hwnd)
            display = self._cascade_display(window)
            if display is None:
                # Display unknown: back as it was before tiling, at least.
                saved = self._originals.get(hwnd)
                if saved and saved[0] == window.ref and not self.backend.restore(hwnd, saved[1]):
                    failures.append(hwnd)
                continue
            scope = window.display_id.split("@desktop:", 1)
            key = (scope[1] if len(scope) > 1 else self._desktop_id, window.display_id)
            joining.setdefault(key, []).append(hwnd)
            areas[key] = (display.work_area, max(1, round(CASCADE_STEP * display.dpi / 96)))
        minimum = getattr(self.backend, "min_size", None)
        restore_at = getattr(self.backend, "restore_at", None)
        fixed_size = getattr(self.backend, "fixed_size", None)
        unforce = getattr(self.backend, "unforce", None)
        realign = getattr(self.backend, "realign_surfaces", None)
        live_rect = getattr(self.backend, "window_rect", lambda h: None)
        for key, new in joining.items():
            area, step = areas[key]
            members = [h for h in list(self._cascade.get(key, [])) if self._still_member(h, key, area)] + new
            self._cascade[key] = members
            sizes = [minimum(h) for h in members] if minimum else [(1, 1)]
            smallest = (max(s[0] for s in sizes), max(s[1] for s in sizes))
            # Never exactly on a floating window that is not in the cascade:
            # it would be hidden.
            taken = self._taken_places(key, members)
            for extra in range(len(taken) + 1):
                rects = [r for r in self._cascade_rects(area, len(members) + extra, smallest, step)
                         if not any(self._close(t, r) or (t.x, t.y) == (r.x, r.y) for t in taken)]
                if len(rects) >= len(members):
                    break
            else:
                rects = self._cascade_rects(area, len(members), smallest, step)
            for hwnd, slot in zip(members, rects):
                window = self._window(hwnd)
                saved = self._originals.get(hwnd)
                state = saved[1] if saved and saved[0] == window.ref else None
                # Without a resizable frame before tiling: its own size.
                size = fixed_size(hwnd, state) if fixed_size and state else None
                rect = slot
                if size:
                    width, height = min(size[0], area.width), min(size[1], area.height)
                    rect = Rect(min(slot.x, area.right - width), min(slot.y, area.bottom - height), width, height)
                if hwnd not in new:
                    # Asked for that place already, or close enough to it: a
                    # window that never lands exactly is not placed again.
                    if rect != self._cascade_given[hwnd][0] and not self._close(live_rect(hwnd), rect):
                        self._placed_at[hwnd] = time.monotonic()
                        self.backend.place(hwnd, rect, retries=1)
                        self._cascade_given[hwnd] = (rect, live_rect(hwnd) or rect)
                        self._realign(realign, hwnd)
                    continue
                # No longer a tile: the slot guard must not take it back.
                self._tile_rects.pop(hwnd, None)
                self._guard_fixed.pop(hwnd, None)
                self._placed_at[hwnd] = time.monotonic()
                if not (state and restore_at and restore_at(hwnd, state, rect)):
                    if state and unforce:
                        unforce(hwnd, state)
                    if window.state != "normal":
                        self.backend.show(hwnd)
                    if not self.backend.place(hwnd, rect, retries=1):
                        failures.append(hwnd)
                self._cascade_given[hwnd] = (rect, live_rect(hwnd) or rect)
                # Off its tile, the beat no longer realigns its surfaces.
                self._realign(realign, hwnd)
        if joining:
            # These moves are SmartGrid's: not a move by the user.
            self._suppress_events_until = max(self._suppress_events_until, time.monotonic() + .6)
        return failures

    @staticmethod
    def _realign(realign, hwnd):
        if realign is None:
            return
        try:
            realign(hwnd)
        except Exception:
            log.exception("Surfaces of %s could not be realigned", hwnd)

    def _snapshot(self):
        return {"profiles": deepcopy(self.profiles), "spaces": dict(self.active_spaces),
                "parked": set(self._parked), "manual": set(self._manual_minimized),
                "hidden": set(self._hidden_by_template), "floating": set(self._floating),
                "pending": deepcopy(self._pending), "running": self.running, "paused": self.paused,
                "focus": getattr(self.backend, "foreground", lambda: None)(),
                "references": {w.ref.hwnd:w.ref for w in self.windows},
                "windows": {w.ref.hwnd: (w.ref, self.backend.snapshot(w.ref.hwnd)) for w in self.windows if w.eligible}}

    def _restore_snapshot(self, snapshot):
        self._generation += 1
        self.profiles = deepcopy(snapshot["profiles"])
        self.active_spaces = dict(snapshot["spaces"])
        self._parked = set(snapshot["parked"])
        self._manual_minimized = set(snapshot["manual"])
        self._hidden_by_template = set(snapshot["hidden"])
        self._floating = set(snapshot["floating"])
        self._prune_cascade()
        self._cancel_pending()
        self._pending = deepcopy(snapshot["pending"])
        restored={(p["app_id"],p["created"]) for p in self._pending.values()}
        self._cancelled_launches=[p for p in self._cancelled_launches if (p["app_id"],p["created"]) not in restored]
        self.running, self.paused = snapshot["running"], snapshot["paused"]
        valid_references = {w.ref.hwnd: w.ref for w in self.windows}
        for profile in self.profiles.values():
            for assignment in profile.assignments:
                if assignment and assignment.window_id:
                    expected = snapshot["windows"].get(assignment.window_id)
                    reference=snapshot.get("references",{}).get(assignment.window_id) or (expected[0] if expected else None)
                    if not reference or valid_references.get(assignment.window_id) != reference:
                        assignment.window_id = None
        self._suppress_events_until = time.monotonic() + 0.5
        failures = []
        # The windows of the tiles displayed go back into their tile, placed
        # as an arrangement places them: a window kept below its minimum size
        # is not put back by its saved state alone, and the slot guard would
        # then return it to the tile it had before the undo.
        tiles = self._restored_tiles(snapshot)
        moved = {}
        for hwnd, (reference, state) in snapshot["windows"].items():
            window = self._window(hwnd)
            if window and window.ref == reference and self.backend.alive(hwnd):
                held = hwnd in tiles and tiles[hwnd][4]
                if held and self._only_moved(hwnd, state):
                    # Nothing but its position to put back: moved once, into
                    # its tile, below.
                    moved[hwnd] = state
                elif not self.backend.restore(hwnd, state):
                    if hwnd in tiles:
                        # Forced into its tile, below; that placement tells.
                        moved[hwnd] = None
                    else:
                        failures.append(hwnd)
                elif hwnd in self._tile_rects and not held:
                    # Put back where it was, out of a tile or of its own: for
                    # the slot guard, its tile is where it now is.
                    rect = self.backend.window_rect(hwnd)
                    if rect:
                        self._tile_rects[hwnd] = (self._tile_rects[hwnd][0], rect)
        if snapshot["focus"] and self.backend.alive(snapshot["focus"]):
            self.backend.focus(snapshot["focus"])
        current_displays={display.id for display in self.displays}
        for key in list(self.drafts):
            if key[0] in current_displays:
                self.drafts.pop(key);self._draft_histories.pop(key,None)
        self._save()
        self.refresh(auto=False)
        if tiles:
            placed, refused = self._place_restored(tiles, moved)
            failures += refused
            if placed:
                self.refresh(auto=False)
        self.status = "Arrangement restored." if not failures else "Partially restored: some windows refused placement."
        self._notify()

    def _restored_tiles(self, snapshot):
        """For an undo or a redo, each window of the arrangements displayed:
        its display, its tile, its reference, where the snapshot has it, and
        whether that is in its tile. None while tiling is off or paused. A
        window that was elsewhere (moved since its arrangement) goes back
        where it was by its saved state, and into its tile only when that
        state is refused."""
        if not self.running or self.paused or not getattr(self.backend, 'desktop_known', True):
            return {}
        tiles = {}
        for display in self.displays:
            profile = self.profiles.get((display.id, self.active_spaces.get(display.id, 0)))
            if profile is None or any(w.display_id == display.id and w.state == "fullscreen" for w in self.windows):
                continue
            for assignment, rect in zip(profile.assignments, self._profile_rects(profile)):
                hwnd = assignment.window_id if assignment else None
                window = self._window(hwnd)
                if (window and hwnd not in self._floating and hwnd not in self._manual_minimized
                        and hwnd not in self._hidden_by_template and self._eligible(window)):
                    state = (snapshot["windows"].get(hwnd) or (None, None))[1]
                    saved = Rect(*state["rect"]) if state and state.get("rect") else None
                    tiles[hwnd] = (display.id, rect, window.ref, saved, bool(saved and self._close(saved, rect, 8)))
        return tiles

    def _only_moved(self, hwnd, state):
        """The window differs from its saved state by its position and size only."""
        current = self.backend.snapshot(hwnd)
        if not current or not state:
            return False
        expected = {**state, "rect": current.get("rect")}
        if state.get("placement") and current.get("placement"):
            expected["placement"] = {**state["placement"], "normal": current["placement"].get("normal")}
        return expected == current

    def _place_restored(self, tiles, moved):
        """Place the windows of an undo or a redo in their tiles. moved: the
        saved state of those not put back yet, None for one that refused it.
        Returns whether a window was moved, and the windows that refused."""
        placed, refused = False, []
        maximized = getattr(self.backend, "is_maximized", lambda h: False)
        minimized = getattr(self.backend, "is_minimized", lambda h: False)
        self._placing += 1
        self._notify_placing()
        try:
            for hwnd, (display_id, rect, reference, saved, held) in tiles.items():
                if not held and hwnd not in moved:
                    # Back where it was, out of its tile, by its saved state.
                    continue
                window = self._window(hwnd)
                if not window or window.ref != reference or not self.backend.alive(hwnd):
                    continue
                state = moved.get(hwnd)
                failed = hwnd in moved and state is None
                if not failed and (window.state != "normal" or maximized(hwnd) or minimized(hwnd)):
                    # Minimized or maximized, as it was: its state is enough.
                    if state and not self.backend.restore(hwnd, state):
                        refused.append(hwnd)
                    continue
                self._tile_rects[hwnd] = (display_id, rect)
                current = self.backend.window_rect(hwnd)
                if self._close(current, rect):
                    self._guard_released.discard(hwnd);self._guard_fixed.pop(hwnd, None)
                    continue
                if saved and self._close(current, saved) and window.state == "normal" and not maximized(hwnd) and not minimized(hwnd):
                    # A few pixels off its tile, as it was: not moved again.
                    continue
                placed = True
                self._placed_at[hwnd] = time.monotonic()
                self._guard_released.discard(hwnd);self._guard_fixed.pop(hwnd, None)
                if self.backend.place(hwnd, rect, timeout=self.settings.tile_timeout,
                                      retries=self.settings.tile_retries, force=self.settings.force_resize):
                    continue
                # Not forced into its tile (an application minimum size): back
                # where it was, as far as its saved state goes.
                if not (state and self.backend.restore(hwnd, state)):
                    last = getattr(self.backend, 'last_result', None)
                    log.warning('Undo: placement of %s refused: %s', hwnd, getattr(last, 'reason', '') or 'unknown')
                    refused.append(hwnd)
        finally:
            self._placing -= 1
        # The moves made here are not taken for the user's.
        self._suppress_events_until = time.monotonic() + .6
        return placed, refused

    def start(self):
        with self._lock:
            self._require_desktop()
            if self.running:
                return self.resume()
            self.refresh(auto=False)
            self.history.push(self._snapshot())
            self.running, self.paused = True, False
            self._bind_pending()
            self._reflow_all(include_new=True, explicit=True)
            self.status = self.last_result.summary
            self._notify()

    def pause(self):
        with self._lock:
            self.paused = True
            self.status = "Paused — layout kept."
            self._free_cursor()
            self._hide_overlay()
            self._notify()

    def resume(self):
        with self._lock:
            self._require_desktop()
            if not self.running:
                return self.start()
            self.paused = False
            self._reflow_all(include_new=True, explicit=True)
            self.status = self.last_result.summary
            self._notify()

    def stop(self):
        """Tiling off: every window stays where it is, in its tile or minimized
        for a hidden space. What is known of the windows is kept, so tiling
        turned on again carries on."""
        with self._lock:
            self._generation += 1
            self._cancel_pending()
            self._free_cursor()
            self._hide_overlay()
            if self._swap_snapshot is not None:
                self.finish_swap(False)
            self.refresh(auto=False)
            # Only the resizable frame SmartGrid gave a window is taken back.
            unforce = getattr(self.backend, "unforce", None)
            for hwnd, (reference, state) in self._originals.items() if unforce else ():
                window = self._window(hwnd)
                if window and window.ref == reference and self.backend.alive(hwnd):
                    try:
                        unforce(hwnd, state)
                    except Exception:
                        log.exception("Frame of %s could not be put back", hwnd)
            if self._topmost_check is not None:
                # Settled now: on quitting, nothing reads it again later.
                hwnd = self._topmost_check[0]
                self._topmost_check = None
                if self.backend.alive(hwnd) and self.backend.is_topmost(hwnd):
                    self.backend.drop_topmost(hwnd)
            # No window is raised, so none made always on top, after this.
            self._raise_check = None
            self._tile_rects.clear()
            self._space_target = None
            self.running, self.paused = False, False
            self.history.clear()
            self._clear_border()
            self.status = "Tiling off — windows left in place."
            self._save()
            self._notify()

    def _original_kept_out_of_sight(self, window, snapshot):
        """The state from before tiling, for a window given back to the user.
        A window the user minimized, or its application hid (closed to the
        notification area), gets its size and styles back but stays out of
        sight: shown again, a hidden one stayed blank and took an empty tile
        at the next start. Windows SmartGrid parked or hid do come back."""
        hwnd = window.ref.hwnd
        if window.exclusion_reason == "Not visible":
            return minimized_snapshot(snapshot, hidden=True)
        if window.state == "minimized" and hwnd not in self._parked and hwnd not in self._hidden_by_template:
            return minimized_snapshot(snapshot)
        return snapshot

    def quit(self):
        if self._closed:
            return
        self._closed = True
        self._stop_event.set()
        try:
            self.stop()
        finally:
            try:
                if self._hotkeys:
                    self._hotkeys.unregister()
                    self._hotkeys.stop()
            finally:
                self.backend.stop()
        if self._thread and self._thread is not threading.current_thread():
            self._thread.join(timeout=3)

    def _resolve_assignments(self, profile, include_new=False, allow_cross_display=False, allow_maximized=False, keep_reservations=False):
        used = set()
        assignments = deepcopy(profile.assignments)
        protected = {a.window_id for a in assignments if a and a.window_id
                     and self._window(a.window_id) and self._window(a.window_id).app_id == a.app_id
                     and self._eligible(self._window(a.window_id))}
        for slot_index, assignment in enumerate(assignments):
            if assignment is None:
                continue
            candidate = self._window(assignment.window_id)
            if candidate and candidate.ref.hwnd in self._floating:
                if assignment.pinned:
                    used.add(candidate.ref.hwnd)
                else:
                    assignments[slot_index] = None
                continue
            if candidate and (candidate.app_id != assignment.app_id or candidate.ref.hwnd in used or not self._eligible(candidate)):
                candidate = None
            if candidate is None:
                candidates = [w for w in self.windows if w.app_id == assignment.app_id and self._eligible(w)
                              and w.ref.hwnd not in used and w.ref.hwnd not in protected
                              and (allow_cross_display or w.display_id == profile.display_id)]
                candidate = next((w for w in candidates if w.state == "normal"), next(iter(candidates), None))
            assignment.window_id = candidate.ref.hwnd if candidate else None
            if candidate:
                used.add(candidate.ref.hwnd)
            elif not (assignment.pinned or keep_reservations or (profile.display_id, profile.space, slot_index) in self._pending):
                # A window hidden, cloaked or excluded (Teams call windows) is
                # not closed: its tile must not stay reserved as an empty slot.
                assignments[slot_index] = None
        if include_new:
            inactive = {a.window_id for (d, s), p in self.profiles.items()
                        if d == profile.display_id and s != self.active_spaces.get(d, 0)
                        for a in p.assignments if a and a.window_id}
            for window in self.windows:
                hwnd = window.ref.hwnd
                if window.display_id == profile.display_id and self._eligible(window) and (window.state == "normal" or (allow_maximized and window.state == "maximized")) and hwnd not in used and hwnd not in inactive and hwnd not in self._hidden_by_template:
                    empty = next((i for i, a in enumerate(assignments) if a is None), None)
                    value = Assignment(window.app_id, hwnd)
                    if empty is None:
                        assignments.append(value)
                    else:
                        assignments[empty] = value
                    used.add(hwnd)
        return assignments

    @staticmethod
    def _fit_custom(assignments, capacity):
        """Bring a list longer than a custom layout back inside its tiles.

        After an overflow (a window opened, then closed) or in a template with
        empty entries at the end, the list is longer than the tiles although
        its occupants fit. The occupants beyond the tiles take the free tiles;
        those already inside keep their tile. A pinned or pending entry beyond
        the tiles does not move: the list is returned unchanged and the layout
        stays in overflow."""
        tail = [a for a in assignments[capacity:] if a is not None]
        if any(a.pinned or a.window_id is None for a in tail):
            return assignments
        head = list(assignments[:capacity])
        free = [i for i, a in enumerate(head) if a is None]
        if len(tail) > len(free):
            return assignments
        for index, assignment in zip(free, tail):
            head[index] = assignment
        return head

    def _profile_rects(self, profile, assignments=None):
        display = self._display(profile.display_id)
        slots = profile.assignments if assignments is None else assignments
        padding = self.settings.margins if self.settings.independent_padding else self.settings.padding
        preset, tiles, total = effective_layout(profile, runtime=True, assignments=slots)
        return resolve_layout(display.work_area, total, preset=preset, gap=self.settings.gap,
                              padding=padding, ratio=profile.ratio, tiles=tiles, adaptive=False)

    def resolved_rects(self, display_id, space, draft=False):
        profile = self.draft(display_id, space).profile if draft else self.profile(display_id, space)
        return self._profile_rects(profile)

    def _notify_placing(self):
        for callback in list(self._placing_callbacks):
            try:
                callback()
            except Exception:
                log.exception("Placing subscriber failed")

    def _apply_profile(self, *args, **kwargs):
        self._placing += 1
        # Hide the focus outline now, not at the next 100 ms tick.
        self._notify_placing()
        try:
            return self._place_profile(*args, **kwargs)
        finally:
            self._placing -= 1

    def _place_profile(self, profile, include_new=False, launch_missing=False, hide_surplus=False, compact=False, explicit=False, launch_only=None, waiting=None, keep_gaps=False):
        """launch_only: index of the only tile whose application may be launched.
        waiting: launches in progress, given to the empty tiles of their app
        instead of launching it again; those used are removed from the list."""
        self._display(profile.display_id)
        if not getattr(self.backend,'desktop_known',True):
            raise ValueError('Cannot identify the current Windows desktop; arrangement is suspended.')
        result = ApplyResult()
        # The live state too: a window maximized since the last scan must not
        # be restored by an automatic arrangement.
        maximized=getattr(self.backend,'is_maximized',lambda h: False)
        blockers=[w for w in self.windows if w.display_id==profile.display_id and
                  (w.state=="fullscreen" or (not explicit and self._eligible(w) and (w.state=="maximized" or maximized(w.ref.hwnd))))]
        if not hide_surplus and blockers:
            log.info('Arrangement of %s skipped: %s', profile.display_id,
                     ', '.join(f'{w.ref.hwnd} ({w.app_id}) {"fullscreen" if w.state == "fullscreen" else "maximized"}' for w in blockers))
            if explicit:
                result.failures={w.ref.hwnd:"A fullscreen window occupies this display. Leave fullscreen before arranging." for w in blockers}
            self.last_result=result
            return result
        assignments = self._resolve_assignments(profile, include_new=include_new, allow_cross_display=hide_surplus, allow_maximized=explicit,
                                                keep_reservations=launch_missing and launch_only is None)
        # Custom layouts keep tile positions (no compaction) while their tiles can
        # hold the windows; an overflowing custom layout falls back to Auto, which
        # grows, shrinks and compacts like any classic layout.
        if profile.preset == "custom" and len(assignments) > len(profile.tiles):
            assignments = self._fit_custom(assignments, len(profile.tiles))
        custom_fits = profile.preset == "custom" and len(assignments) <= len(profile.tiles)
        if not custom_fits and (compact or (self.settings.compact_minimize and include_new and not keep_gaps)):
            assignments = compact_assignments([
                None if a and not a.pinned and a.window_id in self._manual_minimized else a
                for a in assignments])
        # Custom definitions retain their exact slot geometry unless they overflow.
        if profile.preset == "custom" and len(assignments) <= len(profile.tiles):
            assignments += [None] * (len(profile.tiles) - len(assignments))
        rectangles = self._profile_rects(profile, assignments)
        collapsed = any(t.width < .03 or t.height < .03 for t in profile.resize_tiles)
        if profile.resize_tiles and profile.preset != 'custom' and (collapsed or (
                not self.settings.force_resize and self._resize_too_small(assignments, rectangles))):
            # A stored linked resize that no longer fits these windows is dropped;
            # the normal adaptive layout is used instead.
            log.info('Dropping resized geometry of %s space %s: below application minimum sizes', profile.display_id, profile.space)
            profile.resize_tiles = []
            rectangles = self._profile_rects(profile, assignments)
        log.info('Arrange %s space %s: %s, %s',profile.display_id,profile.space,
                 effective_layout(profile,runtime=True,assignments=assignments)[0],
                 [(a.window_id if a else None,(r.x,r.y,r.width,r.height)) for a,r in zip(assignments,rectangles)])
        while assignments and assignments[-1] is None and not custom_fits:
            assignments.pop()
        if len(rectangles) < len(assignments):
            raise ValueError("This layout does not have enough tiles.")
        selected = {a.window_id for a in assignments if a and a.window_id}
        if hide_surplus:
            for window in self.windows:
                hwnd = window.ref.hwnd
                if window.display_id == profile.display_id and window.state == "normal" and self._eligible(window) and hwnd not in selected:
                    self._capture(hwnd)
                    if self.backend.minimize(hwnd):
                        self._hidden_by_template.add(hwnd)
                        result.hidden.append(hwnd)
        self._suppress_events_until = time.monotonic() + .6
        profile.assignments = assignments
        for callback in list(self._layout_callbacks):
            try:
                callback()
            except Exception:
                log.exception("Layout subscriber failed")
        if self._live_release:
            self._land_live(assignments, rectangles)
        # Applications that could not be opened for a pinned tile.
        reserved = []
        for index, assignment in enumerate(assignments):
            if assignment is None:
                continue
            hwnd = assignment.window_id
            if hwnd is None:
                key = (profile.display_id, profile.space, index)
                if launch_missing and launch_only in (None, index) and key not in self._pending:
                    if self._use_waiting(waiting, key, assignment):
                        continue
                    app = next((a for a in self.apps if a.id == assignment.app_id), None) or self._resolve_app(assignment.app_id)
                    if app is None:
                        result.unavailable.append(assignment.app_id)
                        if assignment.pinned:
                            reserved.append(assignment.app_id)
                    else:
                        self._pending[key] = {"app_id": app.id, "generation": self._generation, "created": time.monotonic(), "created_utc":time.time()}
                        self._save()
                        if self.backend.launch(app):
                            result.launched.append(app.id)
                        else:
                            self._pending.pop(key, None)
                            result.unavailable.append(app.id)
                            if assignment.pinned:
                                reserved.append(app.id)
                continue
            window = self._window(hwnd)
            if not window or not self.backend.alive(hwnd):
                assignment.window_id = None
                continue
            if window.state == "fullscreen":
                result.failures[hwnd] = "Fullscreen window: placement skipped."
                continue
            # Placing many windows takes a moment: one the user maximizes or
            # minimizes meanwhile is left as it is, not restored and tiled.
            if (not explicit and not hide_surplus and window.state == "normal"
                    and (maximized(hwnd) or getattr(self.backend, "is_minimized", lambda h: False)(hwnd))):
                continue
            if hwnd in self._floating:
                continue
            if hwnd in self._manual_minimized and not hide_surplus:
                continue
            self._capture(hwnd)
            self._floating.discard(hwnd)
            self._leave_cascade(hwnd)
            self._parked.discard(hwnd)
            self._hidden_by_template.discard(hwnd)
            if hide_surplus:
                self._manual_minimized.discard(hwnd)
            if window.state in ("minimized", "maximized", "hidden"):
                self.backend.show(hwnd)
            if window.display_id != profile.display_id:
                for (display_id, _), other in self.profiles.items():
                    if display_id != profile.display_id:
                        for j, a in enumerate(other.assignments):
                            if a and a.window_id == hwnd:
                                other.assignments[j] = None
            rectangle = rectangles[index]
            self._placed_at[hwnd] = time.monotonic()
            previous_tile = self._tile_rects.get(hwnd)
            if previous_tile and previous_tile[0] == profile.display_id and self.settings.animations and not self._live_release and \
                    any(abs(a - b) > 2 for a, b in zip(asdict(previous_tile[1]).values(), asdict(rectangle).values())):
                # A ghost travels from the old tile to the new one; for a window
                # the user dropped, from where it was released.
                start = previous_tile[1]
                if window.display_id == profile.display_id and any(
                        abs(a - b) > 8 for a, b in zip(asdict(window.rect).values(), asdict(start).values())):
                    start = window.rect
                self.motion_events = (self.motion_events + [(profile.display_id, start, rectangle,
                                                              window.app_id, time.monotonic(), hwnd)])[-16:]
                self._notify_guides()
            self._tile_rects[hwnd] = (profile.display_id, rectangle)
            self._guard_released.discard(hwnd);self._guard_fixed.pop(hwnd, None)
            if self._live_release and self._close(self.backend.window_rect(hwnd), rectangle):
                # Already in its tile (unchanged, the held window, or landed
                # at the release): nothing to wait for.
                result.placed.append(hwnd)
            # Windows jump to their tile; the placement ghost animates the move.
            elif self.backend.place(hwnd, rectangle,
                                    timeout=self.settings.tile_timeout, retries=self.settings.tile_retries,
                                    force=self.settings.force_resize):
                result.placed.append(hwnd)
            else:
                last=getattr(self.backend,'last_result',None)
                log.warning('Placement of %s refused: %s',hwnd,getattr(last,'reason','') or 'unknown')
                result.failures[hwnd] = "The window refused the requested size or placement."
        profile.assignments = assignments
        self.last_result = result
        if result.unavailable:
            name = lambda app_id: next((a.name for a in self.apps if a.id == app_id), app_display_name(app_id))
            names = ', '.join(dict.fromkeys(map(name, result.unavailable)))
            kept = ', '.join(dict.fromkeys(map(name, reserved)))
            # Only a pinned tile stays reserved: an unpinned one is released
            # at the next arrangement.
            self.last_error = f"Could not open: {names}." + (
                "" if not kept else " Their tiles remain reserved." if kept == names
                else f" Tiles remain reserved for: {kept}.")
        return result

    def _reflow_all(self, include_new=False, compact=False, explicit=False, keep_gaps=False):
        self._reflow_due = False
        if not getattr(self.backend,'desktop_known',True):
            self._condition_error('desktop','Cannot identify the current Windows desktop; arrangement is suspended.')
            return
        self._resolve_error('desktop')
        combined = ApplyResult()
        for display in self.displays:
            space = self.active_spaces.get(display.id, 0)
            profile = self.profile(display.id, space)
            result = self._apply_profile(profile, include_new=include_new, compact=compact, explicit=explicit, keep_gaps=keep_gaps)
            for field in ("placed", "hidden", "launched", "unavailable"):
                getattr(combined, field).extend(getattr(result, field))
            combined.failures.update(result.failures)
            self.repository.remember_variant(profile)
            key = (display.id, space)
            if key in self.drafts and not self.drafts[key].dirty:
                self.drafts[key] = Draft(deepcopy(profile))
        self.last_result = combined
        self.status = combined.summary
        self._save()
        self._update_border()

    def arrange(self, display_id=None):
        with self._lock:
            self._require_desktop()
            self.refresh(auto=False)
            before = self._snapshot()
            self.running, self.paused = True, False
            display_id = display_id or self.current_display_id()
            profile = self.profile(display_id, self.active_spaces.get(display_id, 0))
            profile.resize_tiles = []
            for hwnd in list(self._late_unmanaged):
                window=self._window(hwnd)
                if window and window.display_id==display_id:
                    self._floating.discard(hwnd)
                    self._late_unmanaged.discard(hwnd)
            # Explicit Arrange open windows brings back windows hidden by a template.
            for hwnd in list(self._hidden_by_template):
                window = self._window(hwnd)
                if window and window.display_id == display_id:
                    self.backend.show(hwnd)
                    self._hidden_by_template.discard(hwnd)
            self.refresh(auto=False)
            self._clear_stale_error()
            self._apply_profile(profile, include_new=True, compact=True, explicit=True)
            # Undone only when it changed something: arranging windows already
            # in place must not empty Redo.
            if self._snapshot() != before:
                self.history.push(before)
            self.repository.remember_variant(profile)
            self._save()
            self.status = self.last_result.summary
            self._notify()
            return self.last_result

    def set_assignment(self, display_id, space, index, assignment):
        with self._lock:
            if index < 0 or index >= 128:
                raise ValueError("Tile index out of range.")
            self._draft_checkpoint(display_id, space)
            profile = self.draft(display_id, space).profile
            while len(profile.assignments) <= index:
                profile.assignments.append(None)
            if assignment and assignment.window_id:
                window = self._window(assignment.window_id)
                if window is None or not window.eligible:
                    raise ValueError("This window is no longer available.")
                for i, a in enumerate(profile.assignments):
                    if i != index and a and a.window_id == assignment.window_id:
                        profile.assignments[i] = None
            profile.assignments[index] = deepcopy(assignment)
            self._draft_changed(display_id, space)

    def set_preset(self, display_id, space, preset):
        with self._lock:
            self._draft_checkpoint(display_id, space)
            draft = self.draft(display_id, space)
            profile = draft.profile
            if preset != "auto" and preset != "custom" and capacity(preset) < sum(a is not None for a in profile.assignments):
                raise ValueError("This preset does not have enough tiles for the assigned apps.")
            variant = self.repository.get_variant(display_id, space, preset)
            if variant is not None and not draft.dirty:
                draft.profile = variant
            else:
                profile.preset = preset
                profile.resize_tiles = []
                if preset == "custom" and not profile.tiles:
                    profile.tiles = [Tile(uuid.uuid4().hex, 0, 0, 1, 1)]
                elif preset != "custom":
                    profile.tiles = []
            self._draft_changed(display_id, space)

    def set_draft_geometry(self, display_id, space, tiles, assignments=None):
        with self._lock:
            if not valid_tiles(tiles):
                raise ValueError("Tiles must cover the screen without gaps or overlaps.")
            profile = deepcopy(self.draft(display_id, space).profile)
            profile.preset, profile.tiles, profile.resize_tiles = "custom", deepcopy(tiles), []
            if assignments is not None:
                profile.assignments = deepcopy(assignments)
            if len(profile.assignments) > len(tiles):
                if any(a for a in profile.assignments[len(tiles):]):
                    raise ValueError("Merged tile: keep which app?")
                profile.assignments = profile.assignments[:len(tiles)]
            profile.assignments += [None] * (len(tiles) - len(profile.assignments))
            SpaceProfile.from_dict(asdict(profile))
            self._draft_checkpoint(display_id, space)
            self.drafts[(display_id, space)].profile = profile
            self._draft_changed(display_id, space)

    def set_draft_profile(self, display_id, space, profile):
        with self._lock:
            value = deepcopy(profile)
            value.display_id, value.space = display_id, space
            SpaceProfile.from_dict(asdict(value))
            self._profile_rects(value)
            self._draft_checkpoint(display_id, space)
            self.drafts[(display_id, space)].profile = value
            self._draft_changed(display_id, space)

    def reset_draft(self, display_id, space):
        with self._lock:
            self.drafts[(display_id, space)] = Draft(deepcopy(self.profile(display_id, space)))
            self._draft_histories.setdefault((display_id, space), History(50)).clear()
            self._notify()

    def set_shared_spaces(self, display_id, space, index, spaces):
        with self._lock:
            if any(s not in (0, 1, 2) for s in spaces):
                raise ValueError("Invalid shared space.")
            source = self.draft(display_id, space).profile
            if not (0 <= index < len(source.assignments)) or source.assignments[index] is None:
                raise ValueError("Choose an app for this tile first.")
            assignment = source.assignments[index]
            if not assignment.window_id:
                raise ValueError("Sharing needs an open window.")
            updated = {}
            for target_space in (0, 1, 2):
                profile = deepcopy(self.draft(display_id, target_space).profile)
                matches = [i for i, a in enumerate(profile.assignments) if a and a.window_id == assignment.window_id]
                if target_space in set(spaces) | {space} and not matches:
                    size = len(self._profile_rects(profile))
                    profile.assignments += [None] * max(0, size - len(profile.assignments))
                    free = index if index < len(profile.assignments) and profile.assignments[index] is None else next((i for i, a in enumerate(profile.assignments) if a is None), None)
                    if free is None:
                        if profile.preset != "auto":
                            raise ValueError(f"Space {target_space + 1} has no free tile.")
                        profile.assignments.append(deepcopy(assignment))
                    else:
                        profile.assignments[free] = deepcopy(assignment)
                elif target_space not in spaces and target_space != space:
                    for i in matches:
                        profile.assignments[i] = None
                updated[target_space] = profile
            for target_space, profile in updated.items():
                if profile != self.draft(display_id, target_space).profile:
                    self._draft_checkpoint(display_id, target_space)
                    self.drafts[(display_id, target_space)].profile = profile
                    self._draft_changed(display_id, target_space)

    def swap_draft(self, display_id, space, a, b):
        with self._lock:
            profile = self.draft(display_id, space).profile
            count = len(self._profile_rects(profile))
            if not (0 <= a < count and 0 <= b < count):
                raise ValueError("Tile unavailable.")
            self._draft_checkpoint(display_id, space)
            profile.assignments += [None] * max(0, count - len(profile.assignments))
            profile.assignments[a], profile.assignments[b] = profile.assignments[b], profile.assignments[a]
            self._draft_changed(display_id, space)

    def clear_space(self, display_id, space):
        with self._lock:
            self._draft_checkpoint(display_id, space)
            profile = self.draft(display_id, space).profile
            profile.assignments = [None] * len(profile.assignments)
            self._draft_changed(display_id, space)

    def undo_draft(self, display_id, space):
        with self._lock:
            draft = self.draft(display_id, space)
            value = self._draft_histories.setdefault((display_id, space), History(50)).undo(draft.profile)
            if value is not None:
                draft.profile = value
                self._draft_changed(display_id, space)

    def redo_draft(self, display_id, space):
        with self._lock:
            draft = self.draft(display_id, space)
            value = self._draft_histories.setdefault((display_id, space), History(50)).redo(draft.profile)
            if value is not None:
                draft.profile = value
                self._draft_changed(display_id, space)

    def apply_drafts(self, contexts=None):
        with self._lock:
            self._require_desktop()
            self.refresh(auto=False)
            dirty = {key: deepcopy(draft.profile) for key, draft in self.drafts.items()
                     if draft.dirty and (contexts is None or key in contexts)
                     and (contexts is not None or key[0] in {d.id for d in self.displays})}
            if not dirty:
                self.last_result=ApplyResult()
                self.status="Nothing to apply. Turn Tiling on to arrange open windows."
                self._notify()
                return self.last_result
            # Validate all contexts first: invalid draft must not half-apply earlier ones.
            for profile in dirty.values():
                self._profile_rects(profile)
            self.history.push(self._snapshot())
            self._generation += 1
            self.running, self.paused = True, False
            combined = ApplyResult()
            for key, profile in dirty.items():
                old = self.profile(*key)
                waiting = self._take_pending(key)
                self._keep_arrived(old, profile, self._draft_windows.pop(key, set()))
                removed = {a.window_id for a in old.assignments if a and a.window_id} - {a.window_id for a in profile.assignments if a and a.window_id}
                self.profiles[key] = profile
                other_memberships = {a.window_id for k, p in self.profiles.items() if k != key for a in p.assignments if a and a.window_id}
                leaving = []
                for hwnd in removed - other_memberships:
                    window = self._window(hwnd)
                    on_tile = hwnd in self._tile_rects and hwnd not in self._floating and window and window.state == "normal"
                    self._floating.add(hwnd)
                    self._parked.discard(hwnd)
                    if self.backend.alive(hwnd):
                        self.backend.show(hwnd)
                        if on_tile:
                            leaving.append(hwnd)
                # Left on its tile it would lie under the windows placed next.
                self._place_floating(leaving)
                if profile.space == self.active_spaces.get(profile.display_id, 0):
                    try:
                        result = self._apply_profile(profile, launch_missing=True, explicit=True, waiting=waiting)
                    finally:
                        self._settle_waiting(waiting, profile)
                    for field in ("placed", "hidden", "launched", "unavailable"):
                        getattr(combined, field).extend(getattr(result, field))
                    combined.failures.update(result.failures)
                else:
                    self._settle_waiting(waiting, profile)
                self.repository.remember_variant(profile)
                self.drafts[key] = Draft(deepcopy(profile))
                self._draft_histories.setdefault(key, History(50)).clear()
            self._save()
            self.last_result = combined
            self.status = combined.summary if dirty else "Nothing to apply."
            self._notify()
            return self.last_result

    def switch_space(self, display_id, space):
        with self._lock:
            self._require_desktop()
            self._display(display_id)
            if space not in (0, 1, 2):
                raise ValueError("Invalid space.")
            old_space = self.active_spaces.get(display_id, 0)
            if old_space == space:
                return
            self.refresh(auto=False)
            keyboard_here = self.current_display_id() == display_id
            self.history.push(self._snapshot())
            # Read before anything is minimized: Windows then activates another.
            foreground = getattr(self.backend, "foreground", lambda: None)()
            old, new = self.profile(display_id, old_space), self.profile(display_id, space)
            old_ids = {a.window_id for a in old.assignments if a and a.window_id}
            new.assignments = self._resolve_assignments(new)
            new_ids = {a.window_id for a in new.assignments if a and a.window_id}
            for hwnd in old_ids - new_ids:
                window = self._window(hwnd)
                if window and window.state != "minimized" and hwnd not in self._floating:
                    self._capture(hwnd)
                    if self.backend.minimize(hwnd):
                        self._parked.add(hwnd)
            self.active_spaces[display_id] = space
            left = {h for h in old_ids - new_ids if h in self._parked}
            self._space_front[(display_id, old_space)] = foreground if foreground in old_ids else None
            returning = [a.window_id for a in new.assignments if a and a.window_id in self._parked
                         and a.window_id not in self._manual_minimized]
            # The one coming back maximized last, in front of the others; of
            # several, the one in front as the space was left.
            returns = getattr(self.backend, "returns_maximized", lambda h: False)
            maximized = {h for h in returning if returns(h)}
            front = self._space_front.get((display_id, space))
            # Left with one of its tiles in front of it: not brought in front.
            behind = front in returning and front not in maximized
            returning.sort(key=lambda h: ((h in maximized) != behind, h == front))
            last = returning[-1] if maximized and not behind else None
            here = self._window(foreground) if foreground else None
            # The window the user works in (in both spaces, floating, excluded)
            # keeps the keyboard and stays in front; on another display it
            # keeps the keyboard only. One of the space left is minimized now.
            activates = (not foreground or foreground in left
                         or getattr(self.backend, "is_shell_surface", lambda h: False)(foreground))
            elsewhere = bool(not activates and here and here.display_id != display_id)
            for hwnd in returning:
                if hwnd != last or not activates or not self.backend.recall_maximized(hwnd):
                    self.backend.show(hwnd)
                self._parked.discard(hwnd)
            self.refresh(auto=False)
            if self.running and not self.paused:
                self._apply_profile(new)
            if last and elsewhere and self.backend.is_maximized(last):
                covering = self._covering(last)
                if covering:
                    self._raise_covered(last, covering)
            elif last and activates:
                self._front_recalled(last, self.backend.foreground())
            # Minimizing the focused window lets Windows activate one of
            # another display: the shortcuts stay on this display.
            self._space_target = [display_id, self._focused_application(), time.monotonic()] if keyboard_here else None
            self._save()
            self.space_event = (display_id, space, time.monotonic())
            index = next((i for i, d in enumerate(self.displays) if d.id == display_id), 0)
            self.status = f"Space {space + 1} · Display {index + 1}"
            self._notify()

    def save_profile_template(self, name, profile, template_id=None):
        with self._lock:
            name = name.strip()
            if not name or len(name) > 60:
                raise ValueError("Enter a layout name.")
            if any(t.name.casefold() == name.casefold() and t.id != template_id for t in self.templates):
                raise ValueError("A layout with this name already exists.")
            template = LayoutTemplate(template_id or uuid.uuid4().hex, name, "custom" if profile.resize_tiles else profile.preset,
                                      deepcopy(profile.resize_tiles or profile.tiles), deepcopy(profile.assignments), profile.ratio)
            for assignment in template.assignments:
                if assignment:
                    assignment.window_id = None
            # A space holding more windows than its tiles is arranged with the
            # Auto fallback: the layout saved is the grid shown, with every window.
            tiles = capacity(template.preset, template.tiles)
            used = len(template.assignments)
            while used and template.assignments[used - 1] is None:
                used -= 1
            if tiles and used > tiles:
                template.preset, template.tiles = auto_preset(used), []
            elif tiles:
                del template.assignments[tiles:]
            LayoutTemplate.from_dict(asdict(template))
            self.templates = [t for t in self.templates if t.id != template.id] + [template]
            self._save()
            self.status = "Layout saved. The desktop is unchanged."
            self._notify()
            return template

    def save_template(self, name, display_id, space, template_id=None):
        return self.save_profile_template(name, self.draft(display_id, space).profile, template_id)

    def load_template_draft(self, template_id, display_id, space):
        template = next((t for t in self.templates if t.id == template_id), None)
        if not template:
            raise ValueError("Layout not found.")
        assignments = deepcopy(template.assignments)
        # Templates saved up to 2.0.43 may carry empty entries beyond their tiles.
        while template.preset == 'custom' and len(assignments) > len(template.tiles) and assignments[-1] is None:
            assignments.pop()
        # Saved under a former identity: the windows report the current one.
        for assignment in assignments:
            if assignment and assignment.app_id in self.app_aliases:
                assignment.app_id = self.app_aliases[assignment.app_id]
        return SpaceProfile(display_id, space, template.preset, deepcopy(template.tiles),
                            assignments, template.ratio)

    def preview_template(self, template_id, display_id, space):
        with self._lock:
            profile = self.load_template_draft(template_id, display_id, space)
            assignments = self._resolve_assignments(profile, allow_cross_display=True, keep_reservations=True)
            selected = {a.window_id for a in assignments if a and a.window_id}
            known = {a.id for a in self.apps}
            missing = [a.app_id for a in assignments if a and not a.window_id]
            reuse = len(selected)
            # Launches in progress that Restore keeps are not opened again.
            waiting = self._recent_launches((display_id, space))
            opened = 0
            for app_id in missing:
                if app_id in waiting:
                    waiting.remove(app_id)
                elif app_id in known:
                    opened += 1
            absent = sum(app_id not in known for app_id in missing)
            hidden = sum(w.display_id == display_id and w.state == "normal" and self._eligible(w) and w.ref.hwnd not in selected for w in self.windows)
            return {"reuse": reuse, "open": opened, "hide": hidden, "unavailable": absent,
                    "profile": profile, "assignments": assignments}

    def restore_template(self, template_id, display_id, space):
        with self._lock:
            return self.restore_profile(self.load_template_draft(template_id,display_id,space))

    def restore_profile(self, profile):
        """Restore a saved or edited template with the same reuse/open/hide policy."""
        self._look_for_apps(a.app_id for a in profile.assignments if a)
        with self._lock:
            self._require_desktop()
            self.refresh(auto=False)
            if not self._apps_listed:
                self.refresh_apps()
            profile=deepcopy(profile)
            display_id,space=profile.display_id,profile.space
            self._profile_rects(profile)
            before = self._snapshot()
            drafts, draft_histories, status = dict(self.drafts), dict(self._draft_histories), self.status
            self._generation += 1
            waiting = self._take_pending((display_id, space))
            self.running, self.paused = True, False
            self.profiles[(display_id, space)] = profile
            self.active_spaces[display_id] = space
            self._clear_stale_error()
            try:
                self._apply_profile(profile, launch_missing=True, hide_surplus=True, compact=True, explicit=True, waiting=waiting)
            except Exception:
                # A template that cannot be placed must not stay the live
                # layout, nor leave the desktop half arranged: the profiles,
                # the launches in progress and the windows already hidden or
                # moved go back as they were. An older error is not put back.
                waiting.clear()
                try:
                    # Also takes back the launches in progress it had set aside
                    # or cancelled; an application it opened is not awaited.
                    self._restore_snapshot(before)
                except Exception:
                    # The windows could not all be put back: Undo still can.
                    log.exception("A failed restore could not be rolled back")
                    self.history.push(before)
                self.drafts, self._draft_histories = drafts, draft_histories
                self.status = status
                raise
            finally:
                self._settle_waiting(waiting, profile)
            self.history.push(before)
            self.repository.remember_variant(profile)
            self.drafts[(display_id, space)] = Draft(deepcopy(profile))
            self._save()
            self.status = self.last_result.summary
            self._notify()
            return self.last_result

    def rename_template(self, template_id, name):
        profile = self.load_template_draft(template_id, self.current_display_id(), 0)
        return self.save_profile_template(name, profile, template_id)

    def delete_template(self, template_id):
        with self._lock:
            template = next((t for t in self.templates if t.id == template_id), None)
            if template:
                self._deleted_template = deepcopy(template)
                self.templates.remove(template)
                self._save()
                self._notify()

    def undo_delete_template(self):
        with self._lock:
            if self._deleted_template:
                template = self._deleted_template
                self._deleted_template = None
                if any(t.name.casefold() == template.name.casefold() for t in self.templates):
                    template.name = template.name[:45] + " (restored)"
                self.templates.append(template)
                self._save()
                self._notify()

    def _cancel_pending(self, context=None):
        for key,pending in list(self._pending.items()):
            if context is None or key[:2]==context:
                self._cancelled_launches.append(dict(pending))
                self._pending.pop(key,None)
        self._warn_slow_launches()

    def _take_pending(self, context):
        """The launches in progress of a space whose arrangement is replaced.
        Older ones are cancelled: their app is launched again."""
        recent = self._recent_pending(context)
        for key in recent:
            del self._pending[key]
        self._cancel_pending(context)
        return list(recent.values())

    def _recent_pending(self, context):
        now = time.monotonic()
        return {key: value for key, value in sorted(self._pending.items())
                if key[:2] == context and now - value["created"] < self.UNPINNED_LAUNCH_WAIT}

    def _recent_launches(self, context):
        return [value["app_id"] for value in self._recent_pending(context).values()]

    def launch_signature(self, display_id, space):
        """Changes with the launches in progress counted by preview_template."""
        return tuple((key[2], value["app_id"]) for key, value in self._recent_pending((display_id, space)).items())

    def opening_slots(self, display_id, space, profile):
        """Empty tiles of this arrangement (a Studio draft) whose app is being
        opened: the launch of a moved tile follows it, as it does on Apply."""
        empty = {i: a.app_id for i, a in enumerate(profile.assignments) if a and a.window_id is None}
        launches = sorted((key[2], value["app_id"]) for key, value in list(self._pending.items())
                          if key[:2] == (display_id, space))
        slots = {index for index, app_id in launches if empty.get(index) == app_id}
        for index, app_id in launches:
            if empty.get(index) != app_id:
                slots.update([i for i, a in sorted(empty.items()) if a == app_id and i not in slots][:1])
        return slots

    def _use_waiting(self, waiting, key, assignment):
        entry = next((p for p in waiting or () if p["app_id"] == assignment.app_id), None)
        if entry is None:
            return False
        waiting.remove(entry)
        self._pending[key] = entry
        return True

    def _settle_waiting(self, waiting, profile):
        """Launches not used by the arrangement (hidden space, fullscreen
        window): for the empty tiles of their app, else cancelled."""
        for index, assignment in enumerate(profile.assignments):
            key = (profile.display_id, profile.space, index)
            if assignment and assignment.window_id is None and key not in self._pending:
                self._use_waiting(waiting, key, assignment)
        self._cancelled_launches.extend(waiting)
        waiting.clear()
        self._warn_slow_launches()

    def _keep_arrived(self, old, profile, before):
        """A window that arrived in a tile while it was edited in the Studio
        goes to a tile of the edited arrangement still reserved for its app:
        its own first. A window the edit started from (`before`) does not come
        back if its tile was cleared, nor one whose awaited tile was: the edit
        then has no more empty tiles for the app than the arrangement."""
        def empty(arrangement, app_id):
            return [i for i, a in enumerate(arrangement.assignments) if a and a.window_id is None and a.app_id == app_id]
        for own in (True, False):
            for index, assignment in enumerate(old.assignments):
                window = self._window(assignment.window_id) if assignment and assignment.window_id else None
                if (window is None or window.ref.hwnd in before or not self._eligible(window)
                        or any(a and a.window_id == window.ref.hwnd for a in profile.assignments)):
                    continue
                slots = empty(profile, window.app_id)
                if len(slots) > len(empty(old, window.app_id)) and (index in slots or not own):
                    profile.assignments[index if own else slots[0]].window_id = window.ref.hwnd

    def _has_open_window(self, app_id, display_id=None):
        """A window of the app (on that display), floating and fullscreen ones
        included. Small, excluded and hidden windows (splash screens, tray) do
        not count."""
        return any(w.app_id == app_id and display_id in (None, w.display_id) and (w.state == "fullscreen" or w.eligible and w.ref.hwnd in self._floating
                                           or self._eligible(w)) for w in self.windows)

    def _bind_pending(self, expire=False):
        """Gives new windows to the tiles waiting for them. True when an
        unpinned tile was released: its application opened no new window."""
        released = False
        if not self.running or not getattr(self.backend,'desktop_known',True):
            self._warn_slow_launches();return released
        used = {a.window_id for p in self.profiles.values() for a in p.assignments if a and a.window_id}
        now=time.monotonic()
        self._cancelled_launches=[p for p in self._cancelled_launches if now-p["created"]<=120]
        for pending in list(self._cancelled_launches):
            candidate=next((w for w in self.windows if w.app_id==pending['app_id'] and w.ref.hwnd not in used and w.ref.hwnd not in self._late_unmanaged and self._eligible(w)),None)
            if candidate:
                self._late_unmanaged.add(candidate.ref.hwnd)
                self._floating.add(candidate.ref.hwnd)
                candidate.floating=True
                self._cancelled_launches.remove(pending)
        for key, pending in list(self._pending.items()):
            display_id, space, index = key
            if display_id not in {d.id for d in self.displays}: continue
            profile = self.profile(display_id, space)
            if index >= len(profile.assignments):
                self._pending.pop(key, None)
                continue
            assignment = profile.assignments[index]
            if not assignment or assignment.app_id != pending["app_id"]:
                self._pending.pop(key, None)
                continue
            window = next((w for w in self.windows if w.app_id == pending["app_id"] and self._eligible(w) and w.ref.hwnd not in used), None)
            if window is None:
                wait = self.PINNED_LAUNCH_WAIT if assignment.pinned else self.UNPINNED_LAUNCH_WAIT
                opened = self._has_open_window(pending["app_id"])
                # An open application is given up below, without a warning.
                pending["warned"] = not opened and now-pending["created"] > 120
                if not opened:
                    pending.pop("open_since", None)
                elif now-pending.setdefault("open_since", now) >= wait and expire:
                    # A single-instance application only showed the window it
                    # already had. Not a cancelled launch: a later window must
                    # still be tiled, and fill the tile if it is pinned.
                    log.info('No new window from %s: launch for %s space %s tile %s given up',
                             pending["app_id"], display_id, space, index+1)
                    self._pending.pop(key, None)
                    if not assignment.pinned:
                        profile.assignments[index] = None
                        released = True
                    self._save()
                continue
            assignment.window_id = window.ref.hwnd
            used.add(window.ref.hwnd)
            self._capture(window.ref.hwnd)
            self._pending.pop(key, None)
            # Its other launches may still be opening their windows.
            for other in self._pending.values():
                if other["app_id"] == pending["app_id"]:
                    other.pop("open_since", None)
            if self.active_spaces.get(display_id, 0) == space and self.running and not self.paused:
                # Restored at once, then up to 3 more times during 5 s.
                self._launch_grace[window.ref.hwnd] = [time.monotonic() + 5, 3 + (window.state == "maximized")]
                self._unmaximize_launched()
                self._apply_profile(profile)
            elif self.running and not self.paused and self.active_spaces.get(display_id, 0) != space and self.backend.minimize(window.ref.hwnd):
                self._parked.add(window.ref.hwnd)
            self._save()
        self._warn_slow_launches()
        return released

    def _unmaximize_launched(self):
        """An application launched by a layout that maximizes itself (its
        remembered state: at creation, or a moment later for Electron apps)
        is restored for its tile, instead of covering the display and
        suspending its arrangement. Only during the grace after its window was
        bound; maximizing it later is the user's choice. True when one was."""
        now, restored = time.monotonic(), False
        for hwnd, grace in list(self._launch_grace.items()):
            window = self._window(hwnd)
            if now > grace[0] or not grace[1] or not window:
                self._launch_grace.pop(hwnd, None)
                continue
            if window.state == "maximized" and hwnd in self._tile_rects:
                # Its event may be late or lost: read now whether it was by hand.
                self._note_maximized(hwnd)
            if window.state == "maximized" and (self._maximized.get(hwnd) or {}).get("by_hand"):
                # Maximized by the user from its title bar: kept, grace over.
                self._launch_grace.pop(hwnd, None)
            elif (self.running and not self.paused and window.state == "maximized" and self._eligible(window)
                    and hwnd not in self._floating and self.backend.show(hwnd)):
                grace[1] -= 1
                window.state = "normal"
                # Its note told this maximization, not the user's next one.
                self._maximized.pop(hwnd, None)
                restored = True
                log.info("Launched by a layout, %s (%s) maximized itself: restored for its tile", hwnd, window.app_id)
        return restored

    def _warn_slow_launches(self):
        """Names each application launched over 120 s ago that still has no
        window, with the tile kept for it; cleared once none is left."""
        displays=[d.id for d in self.displays]
        waiting=[]
        for (display_id,space,index),pending in sorted(self._pending.items()):
            if not pending.get('warned') or display_id not in displays: continue
            name=next((a.name for a in self.apps if a.id==pending['app_id']),None) or app_display_name(pending['app_id'])
            waiting.append(f'{name} (Display {displays.index(display_id)+1} · Space {space+1} · tile {index+1})')
        if waiting:
            self._condition_error('slow_launch',
                f"No window yet from {', '.join(waiting)}; "+('its tile stays' if len(waiting)==1 else 'their tiles stay')+
                ' reserved until it opens. Remove the application from the tile to release it.')
        else:
            self._resolve_error('slow_launch')

    def focus_direction(self, direction):
        with self._lock:
            self._require_desktop()
            if not self.running or self.paused or self._interacting or self._swap_snapshot:
                return
            hwnd = getattr(self.backend, "foreground", lambda: None)()
            display_id = self.current_display_id()
            profile = self.profile(display_id, self.active_spaces.get(display_id, 0))
            index = next((i for i, a in enumerate(profile.assignments) if a and a.window_id == hwnd), None)
            if index is None:
                return
            rects = self._profile_rects(profile)
            available = {i for i, a in enumerate(profile.assignments) if a and a.window_id and self._window(a.window_id) and self._window(a.window_id).state == "normal" and a.window_id not in self._floating}
            target = directional_neighbor(rects, index, direction, available)
            if target is not None:
                self.backend.focus(profile.assignments[target].window_id)
                self._update_border()

    def toggle_float(self, hwnd=None):
        with self._lock:
            self._require_desktop()
            hwnd = hwnd or getattr(self.backend, "foreground", lambda: None)()
            window = self._window(hwnd)
            if not window or not window.eligible:
                raise ValueError("Select an application window.")
            if self.always_floating(window):
                # Floating by its application rule: nothing to toggle or undo.
                return
            self.history.push(self._snapshot())
            if hwnd in self._floating:
                self._floating.remove(hwnd)
                self._leave_cascade(hwnd)
                self._reflow_all(include_new=True)
            else:
                self._capture(hwnd)
                self._floating.add(hwnd)
                self.backend.border(hwnd, None)
                # Its styles from before tiling, in the cascade of its display.
                self._place_floating([hwnd])
                self._reflow_all(include_new=False)
            self._notify()

    def window_action(self, action, reference):
        """Explicit palette actions target a generation, never a recycled HWND."""
        with self._lock:
            self._require_desktop()
            self.refresh(auto=False)
            window=self._window(reference.hwnd)
            if not self.running or not window or window.ref!=reference or not window.eligible:
                return False
            if action=='float':
                self.toggle_float(reference.hwnd)
                return True
            if action not in ('minimize','maximize','close'):
                raise ValueError('Unknown window action')
            self._capture(reference.hwnd)
            if action=='maximize':
                # Asked by the user: never restored as a launched app's own.
                self._launch_grace.pop(reference.hwnd,None)
            if action=='maximize' and window.state=='maximized':
                success=self.backend.show(reference.hwnd)
            else:
                success=getattr(self.backend,action)(reference.hwnd)
            if success:
                self.refresh(auto=True)
            else:
                self.last_error='Windows refused the window action.'
                self._notify()
            return success

    @property
    def focus_color(self):
        if self.settings.border_custom_color:
            return self.settings.border_color
        return getattr(self.backend,'system_accent_color',lambda:'#3584e4')()

    def include_application(self, app_id):
        with self._lock:
            if app_id not in self.settings.included_apps:
                self.settings.included_apps.append(app_id)
            self.settings.excluded_apps = [a for a in self.settings.excluded_apps if a != app_id]
            self.repository.save_settings(self.settings)
            if self.running and not self.paused:
                self._reflow_all(include_new=True)
            self._notify()

    def undo(self):
        with self._lock:
            self._require_desktop()
            snapshot = self.history.undo(self._snapshot())
            if snapshot is not None:
                self._restore_snapshot(snapshot)

    def redo(self):
        with self._lock:
            self._require_desktop()
            snapshot = self.history.redo(self._snapshot())
            if snapshot is not None:
                self._restore_snapshot(snapshot)

    def begin_swap(self):
        with self._lock:
            self._require_desktop()
            if self._swap_snapshot:
                return self.finish_swap(True)
            if not self.running or self.paused:
                raise ValueError("Turn Tiling on before swap mode.")
            self._swap_hwnd = getattr(self.backend, "foreground", lambda: None)()
            if self._window(self._swap_hwnd) is None:
                raise ValueError("Select a tiled window.")
            self._swap_snapshot = self._snapshot()
            if self._hotkeys:
                conflicts = self._hotkeys.register((DEFAULT_HOTKEYS | self.settings.hotkeys) | {
                    "swap_left": "Left", "swap_right": "Right", "swap_up": "Up", "swap_down": "Down",
                    "swap_confirm": "Enter", "swap_cancel": "Escape"})
                if any(k.startswith("swap_") for k in conflicts):
                    self.finish_swap(False)
                    raise ValueError("Swap mode keys are already in use.")
            self.status = "Swap: arrows move, Enter accepts, Escape cancels."
            self._update_border()
            self._notify()

    def _swap_context(self):
        window = self._window(self._swap_hwnd)
        if not window:
            return None
        profile = self.profile(window.display_id, self.active_spaces.get(window.display_id, 0))
        index = next((i for i, a in enumerate(profile.assignments) if a and a.window_id == self._swap_hwnd), None)
        if index is None:
            return None
        # Every tile holding a window, pinned or not; an empty (reserved) tile is not a target.
        available = {i for i, a in enumerate(profile.assignments) if a and a.window_id}
        return window, profile, index, available

    def swap_direction(self, direction):
        with self._lock:
            if self._swap_snapshot is None:
                return
            context = self._swap_context()
            if context is None:
                return self.finish_swap(False) if not self._window(self._swap_hwnd) else None
            window, profile, index, available = context
            # Only a window across that edge, never one further away.
            target = swap_neighbor(self._profile_rects(profile), index, direction, available)
            log.info('Swap %s from tile %s of %s: %s', direction, index, len(profile.assignments),
                     'tile %s' % target if target is not None else 'no neighbour')
            if target is not None:
                self._swap_tiles(window, profile, index, target)

    def _swap_tiles(self, window, profile, index, target):
        rects = self._profile_rects(profile)
        other = profile.assignments[target]
        app = next((a for a in self.apps if other and a.id == other.app_id), None)
        label = ('Swap · ' + (app.name if app else app_display_name(other.app_id))) if other and other.window_id else 'Move here'
        # Source and target guides with a label, 360 ms.
        self.swap_event = (window.display_id, rects[index], rects[target], label, time.monotonic())
        self._placing += 1
        try:
            profile.assignments[index], profile.assignments[target] = profile.assignments[target], profile.assignments[index]
            self._apply_profile(profile)
        finally:
            self._placing -= 1
        self.backend.focus(self._swap_hwnd)
        self._notify()

    def finish_swap(self, commit=True):
        with self._lock:
            if self._swap_snapshot is None:
                return
            snapshot = self._swap_snapshot
            self._swap_snapshot, self._swap_hwnd = None, None
            if commit:
                self.history.push(snapshot)
                self._save()
            else:
                self._restore_snapshot(snapshot)
            if self._hotkeys:
                self.hotkey_conflicts = self._hotkeys.register(DEFAULT_HOTKEYS | self.settings.hotkeys)
            self._update_border()
            self._notify()

    def resize_tiles(self, display_id, space, tiles):
        with self._lock:
            if not valid_tiles(tiles):
                raise ValueError("Invalid resized geometry.")
            self.history.push(self._snapshot())
            profile = self.profile(display_id, space)
            profile.resize_tiles = deepcopy(tiles)
            if self.running and not self.paused and self.active_spaces.get(display_id, 0) == space:
                self._apply_profile(profile)
            self._save()
            self._notify()

    def _resize_too_small(self, assignments, rectangles):
        minimum = getattr(self.backend, 'min_size', None)
        for assignment, rectangle in zip(assignments, rectangles):
            if not assignment or not assignment.window_id:
                continue
            # At the release of a linked resize, the minimums of its preview.
            width, height = self._interaction_minimums.get(assignment.window_id) or (minimum(assignment.window_id) if minimum else (1, 1))
            if rectangle.width < max(width, 40) or rectangle.height < max(height, 40):
                return True
        return False

    def _reachable_minimums(self, rects, minimums):
        """Minimum tile sizes for a linked resize.

        With forced tiling, application minimum sizes do not apply: tiles keep
        a small usable size. Otherwise the application minimum, and 40 px at
        least (below which the arrangement drops the resize); a tile already
        smaller never shrinks further, instead of refusing the whole gesture."""
        if self.settings.force_resize:
            minimums = [FORCED_MINIMUM] * len(minimums)
        else:
            minimums = [(max(m[0], 40), max(m[1], 40)) for m in minimums]
        # The Studio's 3 % of the inner area too: a smaller tile is never stored.
        floor = (-(-3 * (max(r.right for r in rects) - min(r.x for r in rects)) // 100),
                 -(-3 * (max(r.bottom for r in rects) - min(r.y for r in rects)) // 100))
        return [(min(max(m[0], floor[0]), r.width), min(max(m[1], floor[1]), r.height)) for r, m in zip(rects, minimums)]

    @staticmethod
    def _resize_thresholds(kind):
        """Size change that makes a gesture a resize, and movement of an edge
        that counts: from the first pixels when the cursor was on an edge; a
        gesture of unknown kind must not be a window adjusting itself."""
        return (2, 2) if kind == "resize" else (8, 5)

    @staticmethod
    def _travelled(before, after):
        """The window moved whole along an axis (both edges by as much): a
        resize never does, even when the application also changes its size."""
        return any(abs(first) > 2 and abs(first - last) <= 2 for first, last in (
            (after.x - before.x, after.right - before.right), (after.y - before.y, after.bottom - before.bottom)))

    @staticmethod
    def _edge_moves(before, after, threshold):
        return [(edge, delta) for edge, delta in (("left", after.x - before.x), ("right", after.right - before.right),
                                                  ("top", after.y - before.y), ("bottom", after.bottom - before.bottom))
                if abs(delta) > threshold]

    @staticmethod
    def _close(actual, expected, tolerance=2):
        return actual is not None and all(abs(a - b) <= tolerance for a, b in zip(
            (actual.x, actual.y, actual.width, actual.height), (expected.x, expected.y, expected.width, expected.height)))

    def _native_resize(self, hwnd, before, after, snapshot, kind=None):
        window = self._window(hwnd)
        if not window:
            return
        profile = self.profile(window.display_id, self.active_spaces.get(window.display_id, 0))
        index = next((i for i, a in enumerate(profile.assignments) if a and a.window_id == hwnd), None)
        if index is None:
            return
        rects = self._profile_rects(profile)
        # The minimums of the preview (asked once at the start): the windows
        # land where the images showed them.
        min_sizes = self._gesture_minimums(profile, rects)
        changed = rects
        for edge, delta in self._edge_moves(before, after, self._resize_thresholds(kind)[1]):
            changed = linked_resize(changed, index, edge, delta, min_sizes=min_sizes)
        if snapshot:
            self.history.push(snapshot)
        # Normalize shared virtual edges including gaps against the actual inner bounds.
        gap = self.settings.gap
        display = self._display(window.display_id)
        padding = self.settings.margins if self.settings.independent_padding else dict.fromkeys(("left", "right", "top", "bottom"), self.settings.padding)
        left, top = display.work_area.x + padding["left"], display.work_area.y + padding["top"]
        right, bottom = display.work_area.right - padding["right"], display.work_area.bottom - padding["bottom"]
        width, height = right - left, bottom - top
        tiles = []
        for i, rectangle in enumerate(changed):
            x = rectangle.x - left - (gap // 2 if rectangle.x > left else 0)
            y = rectangle.y - top - (gap // 2 if rectangle.y > top else 0)
            r = rectangle.right - left + (gap - gap // 2 if rectangle.right < right else 0)
            b = rectangle.bottom - top + (gap - gap // 2 if rectangle.bottom < bottom else 0)
            tiles.append(Tile(str(i), x / width, y / height, (r - x) / width, (b - y) / height))
        # Never store a collapsed geometry (a resize computed against stale slots
        # produced a 3 px tile): the Studio's 3 % minimum applies here too.
        if valid_tiles(tiles) and all(t.width >= .03 and t.height >= .03 for t in tiles):
            profile.resize_tiles = tiles
        # The live images already show the windows in their new tiles: no
        # placement ghosts on top of them, and no waiting for windows there.
        self._live_release = True
        try:
            self._apply_profile(profile)
        finally:
            self._live_release = False
        # The layout remembered for this preset is the resized one: back to
        # it after trying another preset.
        self.repository.remember_variant(profile)
        self._save()
        self._notify()

    def _native_drop(self, hwnd, old_display, target_display):
        window = self._window(hwnd)
        if not window:
            return
        target = self.profile(target_display, self.active_spaces.get(target_display, 0))
        source = self.profile(old_display, self.active_spaces.get(old_display, 0))
        source_index = next((i for i, a in enumerate(source.assignments) if a and a.window_id == hwnd), None)
        if source_index is None:
            return
        if self._covered(target_display, hwnd):
            # Dropped over a maximized window: the hidden arrangement keeps its
            # order; a window brought from another display goes back to its tile.
            log.info('Drop of %s on %s ignored: a maximized window covers it', hwnd, target_display)
            if old_display != target_display:
                self._apply_profile(source)
            self._hide_overlay()
            self._notify()
            return
        self.history.push(self._resize_snapshot or self._snapshot())
        if old_display != target_display:
            value = source.assignments[source_index]
            index = self._empty_drop_slot(target, window, self._profile_rects(target), self._pointer())
            for (display_id, _), profile in self.profiles.items():
                if display_id == old_display:
                    profile.assignments = [None if a and a.window_id == hwnd else a for a in profile.assignments]
            if index is None:
                target.assignments.append(value)
            else:
                target.assignments += [None] * (index + 1 - len(target.assignments))
                if target.assignments[index] is None:
                    target.assignments[index] = value
                else:  # reserved for this app: the tile keeps its own pin
                    target.assignments[index].window_id = hwnd
                    self._pending.pop((target_display, target.space, index), None)
            self._apply_profile(source, compact=True)
            self._apply_profile(target, include_new=True, compact=True)
        else:
            rects = self._profile_rects(target)
            x, y = self._drop_point(window, self._pointer())
            index = nearest_slot(rects, x, y)
            if index is not None and index != source_index:
                target.assignments += [None] * max(0, len(rects) - len(target.assignments))
                value, aimed = target.assignments[source_index], target.assignments[index]
                if (aimed and aimed.pinned and aimed.window_id is None and aimed.app_id == value.app_id
                        and not value.pinned):
                    self._fill_pinned_slot(target, source_index, index)
                else:
                    target.assignments[source_index], target.assignments[index] = aimed, value
                    # A launch waiting for the tile aimed at follows it.
                    waiting = self._pending.pop((target_display, target.space, index), None)
                    if waiting:
                        self._pending[(target_display, target.space, source_index)] = waiting
            self._apply_profile(target)
        self._hide_overlay()
        self._save()
        self._notify()

    def _fill_pinned_slot(self, profile, source, index):
        """An unpinned window takes the empty tile pinned for its app in the
        same arrangement. The tile it leaves stays in a custom layout; a
        classic one (or a custom one that overflows) loses it, or a hole
        would remain."""
        space = (profile.display_id, profile.space)
        profile.assignments[index].window_id = profile.assignments[source].window_id
        self._pending.pop((*space, index), None)
        if profile.preset == "custom" and len(profile.assignments) <= len(profile.tiles):
            profile.assignments[source] = None
            return
        del profile.assignments[source]
        moved = {key: value for key, value in self._pending.items() if key[:2] == space and key[2] > source}
        for key in moved:
            del self._pending[key]
        self._pending.update({(*space, key[2] - 1): value for key, value in moved.items()})

    def _empty_drop_slot(self, profile, window, rects, pointer):
        """Empty tile that takes a window dropped from another display: the one
        aimed at, unless it is reserved for another app; else the first pinned
        one of the app. None: the window is inserted after the others."""
        slots = profile.assignments + [None] * (len(rects) - len(profile.assignments))
        aimed = nearest_slot(rects, *self._drop_point(window, pointer))
        if aimed is not None:
            slot = slots[aimed]
            if slot is None or slot.window_id is None and slot.app_id == window.app_id:
                return aimed
        return next((i for i, a in enumerate(slots[:len(rects)]) if a and a.pinned and a.window_id is None
                     and a.app_id == window.app_id), None)

    def _is_tiled(self, hwnd):
        """A window placed in a tile of the active space of its display."""
        window = self._window(hwnd)
        if not window or not self.running or self.paused or hwnd in self._floating or not self._eligible(window):
            return False
        profile = self.profile(window.display_id, self.active_spaces.get(window.display_id, 0))
        return any(a and a.window_id == hwnd for a in profile.assignments)

    def _pointer(self):
        return getattr(self.backend, "cursor_position", lambda: None)()

    def _drop_point(self, window, pointer):
        """Where a dragged window is dropped: under the pointer, as SnapTess
        (the window's centre can be far from it, and stay in a wide tile of
        its own while the pointer is well into a narrow one); its centre when
        the pointer is unknown or on another display."""
        display = self._display(window.display_id)
        if pointer and display.work_area.contains(pointer[0], pointer[1]):
            return pointer
        return window.rect.x + window.rect.width / 2, window.rect.y + window.rect.height / 2

    def _tick_preview(self):
        with self._lock:
            hwnd = self._preview_hwnd
            if hwnd not in self._interacting:
                self._preview_hwnd = None
            elif hwnd is not None:
                self._last_preview = time.monotonic()
                self._preview_native_drag(hwnd)

    def drive_preview(self):
        """The UI's beat, a frame at a time: the gesture in progress is
        previewed from the pointer now, on the UI thread, with no signal to
        wait for. True when the guides changed and are to be drawn; False
        too when the runtime is busy (a rescan): the next frame will do."""
        if not self._lock.acquire(blocking=False):
            return False
        try:
            hwnd = self._preview_hwnd
            if hwnd not in self._interacting:
                self._preview_hwnd = None
                return False
            self._preview_dirty, self._driving = False, True
            try:
                self._preview_native_drag(hwnd)
            finally:
                self._driving = False
            return self._preview_dirty
        finally:
            self._lock.release()

    def _guides_changed(self):
        if self._driving:
            self._preview_dirty = True
        else:
            self._notify_guides()

    def _pointer_rect(self, rect, before, pointer):
        """The held window where the pointer has taken it. Windows moves its
        edges with the pointer, late for a slow application and not past its
        minimum size: the edges the gesture has moved (told from the rect)
        follow the pointer from where they started, as SnapTess reads the
        pointer each frame; the images lead a late window, never trail it."""
        origin = self._pointer_origin
        for edge, actual, start in (("left", rect.x, before.x), ("right", rect.right, before.right),
                                    ("top", rect.y, before.y), ("bottom", rect.bottom, before.bottom)):
            if abs(actual - start) > 2:
                self._held_edges.add(edge)
        if (not self._pointer_driven and self._held_edges and pointer is not None and origin is not None
                and self._gesture_kinds.get(self._preview_hwnd) is None):
            # A gesture of unknown kind (from the keyboard: the cursor in the
            # middle, then on the edge sized) is followed from the pointer
            # once its edges are known, from where the pointer is now; it is
            # held at the limit like any other.
            dx = max(rect.x - before.x, rect.right - before.right, key=abs)
            dy = max(rect.y - before.y, rect.bottom - before.bottom, key=abs)
            self._pointer_origin = origin = (pointer[0] - dx, pointer[1] - dy)
            self._pointer_driven = True
        if pointer is None or origin is None or not self._held_edges or not self._pointer_driven:
            return rect
        dx, dy = pointer[0] - origin[0], pointer[1] - origin[1]
        edges = self._held_edges
        x = before.x + dx if "left" in edges else rect.x
        right = before.right + dx if "right" in edges else rect.right
        y = before.y + dy if "top" in edges else rect.y
        bottom = before.bottom + dy if "bottom" in edges else rect.bottom
        if right - x < 1 or bottom - y < 1:
            return rect
        return Rect(x, y, right - x, bottom - y)

    def _released_rect(self, actual, before):
        """Where a linked resize ends: the held window where Windows left it
        (back at its start: cancelled), or where the pointer took an edge the
        application stopped following (its minimum size, with forced
        tiling), as the images showed."""
        if self._close(actual, before):
            return actual
        wanted = self._pointer_rect(actual, before, self._pointer())
        x, y, right, bottom = [a if abs(a - w) <= 8 else w for a, w in zip(
            (actual.x, actual.y, actual.right, actual.bottom), (wanted.x, wanted.y, wanted.right, wanted.bottom))]
        return Rect(x, y, right - x, bottom - y)

    def _gesture_minimums(self, profile, rects):
        """Minimum tile sizes of a linked resize, from the application
        minimums asked once per gesture."""
        minimums = []
        for assignment in profile.assignments:
            if assignment and assignment.window_id:
                handle = assignment.window_id
                if handle not in self._interaction_minimums:
                    # On the UI's beat nothing waits for an application (a
                    # window come into the layout since the start): no
                    # minimum known, the same at the release.
                    self._interaction_minimums[handle] = (1, 1) if self._driving else self.backend.min_size(handle)
                minimums.append(self._interaction_minimums[handle])
            else:
                minimums.append((3, 3))
        minimums += [(3, 3)] * (len(rects) - len(minimums))
        return self._reachable_minimums(rects, minimums)

    def _confine_pointer(self, rects, index, minimums):
        """Confine the pointer to where the held edges can go. Windows moves
        the held window with the pointer whatever the layout allows; the
        linked resize stops at the neighbours' minimum sizes (or its own),
        and the window would go on under their images. With the pointer
        stopped there, the window stops exactly at the limit, as the grabbed
        window of SnapTess is fitted to its tile. Each axis on its own: a
        corner keeps following the pointer along the free axis."""
        edges, origin = self._held_edges, self._pointer_origin
        if not edges or origin is None or edges == self._clip_edges or not self._pointer_driven:
            return
        tile = rects[index]
        far = 10 ** 5
        # An axis the gesture cannot change (an outer edge of the layout) is
        # not held still: the pointer stays free there, on its display (the
        # window is clipped to its tile by the covers meanwhile).
        area = self._display(self._window(self._preview_hwnd).display_id).work_area if self._window(self._preview_hwnd) else None
        free_x = (area.x, area.right - 1) if area else (-far, far)
        free_y = (area.y, area.bottom - 1) if area else (-far, far)
        low, high = free_x, free_y
        for edge in edges:
            try:
                least = linked_resize(rects, index, edge, -far, min_sizes=minimums)[index]
                most = linked_resize(rects, index, edge, far, min_sizes=minimums)[index]
            except ValueError:
                # A layout the resize cannot work with: nothing to confine to.
                return
            # Where the pointer takes the edge: its start plus the edge's travel.
            if least == most:
                continue
            if edge == "left":
                low = (origin[0] + least.x - tile.x, origin[0] + most.x - tile.x)
            elif edge == "right":
                low = (origin[0] + least.right - tile.right, origin[0] + most.right - tile.right)
            elif edge == "top":
                high = (origin[1] + least.y - tile.y, origin[1] + most.y - tile.y)
            else:
                high = (origin[1] + least.bottom - tile.bottom, origin[1] + most.bottom - tile.bottom)
        self._clip_edges = set(edges)
        self._clip_cursor(Rect(low[0], high[0], low[1] - low[0] + 1, high[1] - high[0] + 1))

    def _clip_cursor(self, rect):
        if rect == self._cursor_clip:
            return
        clip = getattr(self.backend, "clip_cursor", None)
        if clip:
            clip(rect)
        self._cursor_clip = rect
        self._clip_since = time.monotonic()

    def _free_cursor(self):
        self._clip_cursor(None)
        self._clip_edges = None

    def _gap_sample(self, display_id, rects, index):
        """A gap between two tiles as they are, away from the held one when
        there is one: the UI takes the colour of its covers from there."""
        gap = self.settings.gap
        nearby = None
        for i, a in enumerate(rects if gap > 0 else ()):
            for j, b in enumerate(rects):
                if i != j and b.x - a.right == gap and min(a.bottom, b.bottom) - max(a.y, b.y) > 0:
                    strip = Rect(a.right, max(a.y, b.y), gap, min(a.bottom, b.bottom) - max(a.y, b.y))
                elif i != j and b.y - a.bottom == gap and min(a.right, b.right) - max(a.x, b.x) > 0:
                    strip = Rect(max(a.x, b.x), a.bottom, min(a.right, b.right) - max(a.x, b.x), gap)
                else:
                    continue
                if index not in (i, j):
                    return display_id, strip
                nearby = nearby or (display_id, strip)
        # Every gap touches the held window (2x1): the margin along another
        # tile, away from its outline.
        area = self._display(display_id).work_area
        padding = self.settings.margins if self.settings.independent_padding else dict.fromkeys(("left", "right", "top", "bottom"), self.settings.padding)
        for i, tile in enumerate(rects):
            if i == index:
                continue
            for side, strip in (("top", Rect(tile.x, area.y, tile.width, padding["top"])),
                                ("bottom", Rect(tile.x, area.bottom - padding["bottom"], tile.width, padding["bottom"])),
                                ("left", Rect(area.x, tile.y, padding["left"], tile.height)),
                                ("right", Rect(area.right - padding["right"], tile.y, padding["right"], tile.height))):
                touching = {"top": tile.y - area.y, "bottom": area.bottom - tile.bottom,
                            "left": tile.x - area.x, "right": area.right - tile.right}[side] == padding[side]
                if touching and padding[side] >= 4:
                    return display_id, strip
        return nearby

    @staticmethod
    def _subtract(rect, holes):
        """rect minus holes, as rectangles."""
        pieces = [rect]
        for hole in holes:
            remaining = []
            for piece in pieces:
                if (hole.x >= piece.right or hole.right <= piece.x or hole.y >= piece.bottom or hole.bottom <= piece.y):
                    remaining.append(piece)
                    continue
                if hole.y > piece.y:
                    remaining.append(Rect(piece.x, piece.y, piece.width, hole.y - piece.y))
                if hole.bottom < piece.bottom:
                    remaining.append(Rect(piece.x, hole.bottom, piece.width, piece.bottom - hole.bottom))
                top, bottom = max(piece.y, hole.y), min(piece.bottom, hole.bottom)
                if hole.x > piece.x:
                    remaining.append(Rect(piece.x, top, hole.x - piece.x, bottom - top))
                if hole.right < piece.right:
                    remaining.append(Rect(hole.right, top, piece.right - hole.right, bottom - top))
            pieces = remaining
        return [p for p in pieces if p.width > 0 and p.height > 0]

    def _preview_native_drag(self, hwnd):
        if not self.running or self.paused:
            return
        window = self._window(hwnd)
        if not window:
            return
        rect=self.backend.window_rect(hwnd)
        if not rect:
            return
        pointer=self._pointer()
        # Nothing moved since the last beat: nothing to compute or redraw.
        if (rect,pointer)==self._preview_sample:
            return
        self._preview_sample=(rect,pointer)
        x,y=rect.x+rect.width/2,rect.y+rect.height/2
        display=next((d for d in self.displays if d.work_area.x<=x<d.work_area.right and d.work_area.y<=y<d.work_area.bottom),None)
        window=replace(window,rect=rect,display_id=display.id if display else window.display_id)
        self.windows=[window if w.ref==window.ref else w for w in self.windows]
        profile = self.profile(window.display_id, self.active_spaces.get(window.display_id, 0))
        rects = self._profile_rects(profile)
        original = self._move_origins.get(hwnd)
        kind=self._gesture_kinds.get(hwnd)
        if kind is None and original and self._travelled(original[0],rect):
            # Its size change is its own (its minimum size): a move.
            kind=self._gesture_kinds[hwnd]="move"
            self._held_edges=set();self._pointer_driven=False;self._preview_after=None
            self._free_cursor()
        resizing=kind!="move"
        threshold,edge_threshold=self._resize_thresholds(kind)
        after=self._pointer_rect(rect,original[0],pointer) if resizing and original else rect
        # Once neighbours follow, they keep following back to the start size.
        if resizing and original and original[1]==window.display_id and (self.preview_rectangles or abs(after.width-original[0].width)>threshold or abs(after.height-original[0].height)>threshold):
            index=next((i for i,a in enumerate(profile.assignments) if a and a.window_id==hwnd),None)
            if index is not None:
                if after==self._preview_after:
                    return
                self._preview_after=after
                before,base=original[0],rects
                minimums=self._gesture_minimums(profile,rects)
                self._confine_pointer(rects,index,minimums)
                for edge,delta in self._edge_moves(before,after,edge_threshold):
                    rects=linked_resize(rects,index,edge,delta,min_sizes=minimums)
                previews=[]
                for i,rect in enumerate(rects):
                    assignment=profile.assignments[i] if i<len(profile.assignments) else None
                    other=assignment.window_id if assignment and assignment.window_id!=hwnd else None
                    neighbour=self._window(other) if other else None
                    if (not neighbour or neighbour.state!="normal" or other in self._floating
                            or other in self._manual_minimized or not self.backend.alive(other)):
                        other=None
                    previews.append((window.display_id,rect,other if i!=index else None))
                self.preview_rectangles=previews
                # What the images and the held window leave uncovered of the
                # old tiles is covered too: the windows there, not placed
                # before the release, would show through at their old size
                # (in the new gaps, behind a late held window). The held window
                # is clipped to its future tile, as SnapTess scales it.
                images=[p[1] for p in previews if p[2]]
                covers=[]
                for i,(old,new) in enumerate(zip(base,rects)):
                    if i==index:
                        continue
                    if old==new or not previews[i][2]:
                        continue
                    covers+=[(window.display_id,piece) for piece in self._subtract(old,[new]+images+[window.rect])]
                # The held window: its old tile left, its new tile not reached
                # yet (a late window), and what it shows past its new tile (an
                # outer edge the layout keeps, where the pointer is free).
                old,new,held=base[index],rects[index],window.rect
                area=self._display(window.display_id).work_area
                past=Rect(max(held.x,area.x),max(held.y,area.y),min(held.right,area.right)-max(held.x,area.x),min(held.bottom,area.bottom)-max(held.y,area.y))
                for piece,holes in ((old,[new]),(new,[held]),(past,[new])):
                    if piece.width>0 and piece.height>0:
                        covers+=[(window.display_id,cut) for cut in self._subtract(piece,holes+images)]
                self.preview_covers=covers
                if self.preview_gap is None:
                    self.preview_gap=self._gap_sample(window.display_id,base,index)
                # The drop target of the first pixels (before the resize was
                # told from a move) would stay drawn on the start tile.
                self.drag_guide=None
                self._guides_changed()
                return
        self.preview_rectangles=[];self.preview_covers=[];self.preview_gap=None
        index = nearest_slot(rects, *self._drop_point(window, pointer))
        if self._covered(window.display_id, hwnd):
            # The tiles are hidden under a maximized window: nothing to aim at.
            guide = None
        elif original and original[1] != window.display_id:
            # From another display nothing is swapped: the empty tile that will
            # be filled, or the whole arrangement the window is inserted in.
            slot = self._empty_drop_slot(profile, window, rects, pointer)
            if slot is not None:
                guide = (window.display_id, rects[slot], 'Move here', window.app_id)
            else:
                area = self._display(window.display_id).work_area
                if rects:
                    x, y = min(r.x for r in rects), min(r.y for r in rects)
                    area = Rect(x, y, max(r.right for r in rects) - x, max(r.bottom for r in rects) - y)
                guide = (window.display_id, area, 'Insert', window.app_id)
        elif index is None:
            guide = None
        else:
            target = profile.assignments[index] if index < len(profile.assignments) else None
            if target and target.window_id == hwnd:
                label = None
            elif target and target.window_id:
                app = next((a for a in self.apps if a.id == target.app_id), None)
                label = 'Swap · ' + (app.name if app else app_display_name(target.app_id))
            else:
                label = 'Move here'
            guide = (window.display_id, rects[index], label, window.app_id)
        if guide != self.drag_guide:
            self.drag_guide = guide
            self._guides_changed()

    def _land_live(self, assignments, rectangles):
        """Release of a linked resize: every window is asked for its tile at
        once, asynchronously, and each image goes as its window arrives. The
        arrangement then waits only for the windows still missing, as usual."""
        place_live = getattr(self.backend, "place_live", None)
        pending = {}
        for index, assignment in enumerate(assignments):
            hwnd = assignment.window_id if assignment else None
            window = self._window(hwnd) if hwnd else None
            if (not window or window.state != "normal" or hwnd in self._floating or hwnd in self._manual_minimized
                    or index >= len(rectangles) or not self.backend.alive(hwnd)):
                continue
            minimum = self._interaction_minimums.get(hwnd)
            if self._close(self.backend.window_rect(hwnd), rectangles[index]):
                self._drop_image(hwnd)
            elif self.settings.force_resize and minimum and (rectangles[index].width < minimum[0] or rectangles[index].height < minimum[1]):
                # Below the application's minimum: an asynchronous request
                # would never land; the forced placement does it at once.
                continue
            elif place_live and place_live(hwnd, rectangles[index]):
                pending[hwnd] = rectangles[index]
        deadline = time.monotonic() + .25
        landed = set()
        while pending:
            for hwnd, rect in list(pending.items()):
                if not self._close(self.backend.window_rect(hwnd), rect):
                    landed.discard(hwnd)
                elif hwnd in landed:
                    # Seen there twice, a beat apart: time to paint the new size.
                    pending.pop(hwnd)
                    self._drop_image(hwnd)
                else:
                    landed.add(hwnd)
            if not pending or time.monotonic() >= deadline:
                break
            time.sleep(PREVIEW_INTERVAL)

    def _drop_image(self, hwnd):
        kept = [p for p in self.preview_rectangles if p[2] != hwnd]
        if len(kept) != len(self.preview_rectangles):
            self.preview_rectangles = kept
            self._notify_guides()

    def _hide_overlay(self):
        changed=bool(self.preview_rectangles) or bool(self.preview_covers) or self.drag_guide is not None
        self.preview_rectangles=[];self.preview_covers=[];self.preview_gap=None
        self.drag_guide=None
        if changed:
            self._notify_guides()

    def swap_hints(self):
        """(display_id, window rect, [(direction, target, x, y, primary)]) for the window in swap mode.

        One arrow per neighbouring window, centred on the edge they share, so
        every possible swap is shown, including several neighbours on one side.
        primary marks the neighbour the arrow key swaps with.
        """
        if self._swap_snapshot is None or not self._swap_hwnd:
            return None
        context = self._swap_context()
        if context is None or context[0].state != 'normal':
            return None
        window, profile, index, available = context
        rects = self._profile_rects(profile)
        source = rects[index]
        arrows = []
        for direction in ('left', 'right', 'up', 'down'):
            keyed = swap_neighbor(rects, index, direction, available)
            for target, centre in edge_neighbors(rects, index, direction, available):
                if direction in ('left', 'right'):
                    x, y = (source.x if direction == 'left' else source.right), centre
                else:
                    x, y = centre, (source.y if direction == 'up' else source.bottom)
                arrows.append((direction, target, x, y, target == keyed))
        return window.display_id, source, arrows

    def reserved_slots(self):
        """Empty pinned tiles and their state: MINIMIZED, FLOATING,
        OPENING, OPEN ELSEWHERE, NO WINDOW (the app is open here, without a
        window for this tile) or CLOSED. Kept while a maximized or fullscreen
        window covers the display: the card stays below it, already in place
        when it leaves."""
        result = []
        if not self.running or self.paused:
            return result
        for display in self.displays:
            space = self.active_spaces.get(display.id, 0)
            profile = self.profile(display.id, space)
            rectangles = self._profile_rects(profile)
            for index, assignment in enumerate(profile.assignments):
                if not assignment or not assignment.pinned or index >= len(rectangles):
                    continue
                window = self._window(assignment.window_id)
                if window is not None and window.state != 'minimized' and assignment.window_id not in self._floating:
                    continue
                if window is not None:
                    state = 'FLOATING' if assignment.window_id in self._floating else 'MINIMIZED'
                else:
                    state = self.empty_tile_state(display.id, space, index, assignment.app_id)
                result.append({"display_id": display.id, "space": space, "index": index, "rect": rectangles[index],
                               "app_id": assignment.app_id, "state": state})
        return result

    def empty_tile_state(self, display_id, space, index, app_id):
        """State of a tile pinned for an app, without a window: said the same
        way by its card and by the Studio."""
        pending = self._pending.get((display_id, space, index))
        if pending and pending["app_id"] == app_id:
            return 'OPENING'
        if self._open_elsewhere(app_id, display_id, space):
            return 'OPEN ELSEWHERE'
        return 'NO WINDOW' if self._has_open_window(app_id, display_id) else 'CLOSED'

    def _open_elsewhere(self, app_id, display_id, space):
        """A window of the app on another display or in another space of this one.
        Other windows of the same app tiled in this space do not count."""
        here = {a.window_id for a in self.profile(display_id, space).assignments if a and a.window_id}
        other_spaces = {a.window_id for s in range(3) if s != space
                        for a in self.profile(display_id, s).assignments if a and a.window_id}
        return any(w.app_id == app_id and self._eligible(w) and w.ref.hwnd not in here and
                   (w.display_id != display_id or w.ref.hwnd in other_spaces) for w in self.windows)

    def activate_reserved(self, display_id, space, index):
        with self._lock:
            assignments = self.profile(display_id, space).assignments
            assignment = assignments[index] if index < len(assignments) else None
        if assignment is not None:
            self._look_for_apps([assignment.app_id])
        with self._lock:
            self._require_desktop()
            profile = self.profile(display_id, space)
            assignment = profile.assignments[index] if index < len(profile.assignments) else None
            if assignment is None:
                return  # the card of a tile cleared meanwhile
            self.history.push(self._snapshot())
            # Only the clicked tile: its window returns, else a free window of
            # the app on this display is taken, else the app is opened.
            opens = assignment.window_id is None
            if opens and (display_id, space, index) not in self._pending:
                here = {a.window_id for a in profile.assignments if a and a.window_id}
                window = self._free_window(assignment.app_id, display_id, here)
                if window:
                    assignment.window_id = window.ref.hwnd
            recalled, before = assignment.window_id, getattr(self.backend, "foreground", lambda: None)()
            if recalled:
                self._floating.discard(recalled)
                self._manual_minimized.discard(recalled)
                # One minimized while maximized comes back in front at once.
                if not getattr(self.backend, "recall_maximized", lambda h: False)(recalled):
                    self.backend.show(recalled)
            if not self._apps_listed:
                self.refresh_apps()
            self._apply_profile(profile, launch_missing=opens, launch_only=index)
            if recalled:
                self._front_recalled(recalled, before)
            self._save()
            self._notify()

    def _clear_border(self):
        if self._last_border:
            self.backend.border(self._last_border, None)
        self._last_border = None

    def _update_border(self):
        if not self.running or self.paused or not getattr(self.backend,'desktop_known',True):
            return self._clear_border()
        focused = self._swap_hwnd or getattr(self.backend, "foreground", lambda: None)()
        # Opening the tray menu activates the taskbar and then SmartGrid's own
        # menu; the outline stays on the window that was focused.
        if focused and not self._swap_hwnd and getattr(self.backend, "is_shell_surface", lambda h: False)(focused):
            focused = self._last_border
        tiled = {a.window_id for d in self.displays for a in self.profile(d.id, self.active_spaces.get(d.id, 0)).assignments if a and a.window_id and a.window_id not in self._floating}
        if focused in tiled:
            self._last_tiled_selection = focused
        else:
            focused = None
        # Swap mode always outlines its window: the swap arrows are drawn on it.
        if not self._swap_snapshot and (not self.settings.border_width or not self.settings.active_border):
            focused = None
        color="#ff9b91" if self._swap_snapshot else self.focus_color
        if self._last_border != focused or getattr(self,'_last_border_color',None)!=color:
            self._clear_border()
            if focused:
                # The Qt outline (thickness, halo) replaces the 1 px DWM border when a UI is present.
                if getattr(self,'native_border',True):
                    self.backend.border(focused, color)
                self._last_border = focused
                self._last_border_color=color

    def update_settings(self, settings):
        with self._lock:
            settings = Settings.from_dict(asdict(settings))
            newly_excluded=(set(settings.excluded_apps)-set(settings.included_apps))-(set(self.settings.excluded_apps)-set(self.settings.included_apps))
            restore_failures=[]
            leaving=[]
            for window in self.windows:
                if window.app_id in newly_excluded:
                    saved=self._originals.get(window.ref.hwnd)
                    if not saved or saved[0]!=window.ref or window.ref.hwnd in self._floating:
                        # Never tiled, or floating already: left where it is.
                        continue
                    kept=self._original_kept_out_of_sight(window,saved[1])
                    if (kept is not saved[1] or window.state in ('maximized','fullscreen')
                            or getattr(self.backend,'is_maximized',lambda h: False)(window.ref.hwnd)):
                        # Out of sight: its styles come back, it is not shown.
                        # Maximized or fullscreen: back as before tiling, not
                        # shrunk into the cascade.
                        if not self.backend.restore(window.ref.hwnd,kept):
                            restore_failures.append(window.ref.hwnd)
                    else:
                        leaving.append(window.ref.hwnd)
            # Shown: off their tile, into the cascade of their display.
            restore_failures+=self._place_floating(leaving)
            if settings.master_ratio!=self.settings.master_ratio:
                for profile in self.profiles.values():
                    profile.ratio=settings.master_ratio
            self.settings = settings
            self.repository.save_settings(settings)
            if self._hotkeys and not self._hotkeys_suspended:
                self.hotkey_conflicts = self._hotkeys.register(DEFAULT_HOTKEYS | settings.hotkeys)
            self._clear_border()
            if self.running and not self.paused:
                self.refresh(auto=False)
                self._reflow_all()
            if restore_failures:
                self.last_error='Windows refused to restore floating applications: '+', '.join(map(str,restore_failures))
            self._notify()

    def suspend_hotkeys(self, suspended):
        """While Preferences records a shortcut: a combination SmartGrid holds
        would run its action and never reach the recorder."""
        with self._lock:
            if suspended and self._swap_snapshot is not None:
                self.finish_swap(True)
            self._hotkeys_suspended = bool(suspended)
            if self._hotkeys:
                if suspended:
                    self._hotkeys.unregister()
                else:
                    self.hotkey_conflicts = self._hotkeys.register(DEFAULT_HOTKEYS | self.settings.hotkeys)

    IMPORT_FAILED = "Import failed, nothing was changed."

    def export_archive(self, path):
        with self._lock:
            if not self.templates:
                raise ValueError("There is no named layout to export.")
            export_archive(path, self.templates)

    def preview_import(self, path):
        """What importing would do, without changing anything: the archive's
        layouts replace the whole list once apply_import confirms it."""
        with self._lock:
            try:
                preview = replace_archive(path, self.templates)
            except Exception as exc:
                raise ValueError(f"{self.IMPORT_FAILED} {exc}") from None
            preview["snapshot"] = [durable_template(t) for t in self.templates]
            return preview

    def apply_import(self, preview):
        with self._lock:
            if [durable_template(t) for t in self.templates] != preview["snapshot"]:
                raise ValueError(f"{self.IMPORT_FAILED} The layouts changed while the import waited for confirmation.")
            self.templates = deepcopy(preview["templates"])
            # Restoring a layout deleted before the import would bring it back.
            self._deleted_template = None
            self._save()
            self.status = f"Imported {len(self.templates)} layouts"
            self._notify()
            return preview

    def import_archive(self, path):
        """Replace the layouts with the archive's, without confirmation."""
        return self.apply_import(self.preview_import(path))

    def handle_action(self, action):
        if action in ("studio", "quick_switcher", "preferences", "quit"):
            if self._ui_action:
                self._ui_action(action)
            elif action == "quit":
                self.quit()
            return
        if self._interacting and (action in ("arrange", "swap", "float", "undo", "redo", "toggle", "pause")
                                  or action.startswith(("space", "swap_"))):
            # A shortcut pressed while a window is held would move windows
            # under the gesture (the held one minimized by a space switch,
            # all of them arranged on resuming): it waits for the release.
            log.info("Shortcut %s ignored during a window gesture", action)
            return
        if action == "toggle":
            return self.stop() if self.running and not self.paused else self.resume()
        if action == "pause":
            return self.pause()
        if action == "arrange":
            return self.arrange()
        if action == "swap":
            return self.begin_swap()
        if action == "float":
            return self.toggle_float()
        if action == "undo":
            return self.undo()
        if action == "redo":
            return self.redo()
        if action == "recycle_bin":
            import os
            if os.name == "nt":
                os.startfile("shell:RecycleBinFolder")
            return
        if action.startswith("focus_"):
            return self.focus_direction(action[6:])
        if action.startswith("space") and action[-1:] in "123":
            self._require_desktop()
            return self.switch_space(self.current_display_id(), int(action[-1]) - 1)
        if action.startswith("swap_"):
            if action == "swap_confirm":
                return self.finish_swap(True)
            if action == "swap_cancel":
                return self.finish_swap(False)
            return self.swap_direction(action[5:])
