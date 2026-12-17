"""Stable executable/AUMID identities, Start menu catalogue and cached native icons."""
from __future__ import annotations
import ctypes as C
import hashlib
import json
import logging
import ntpath
import os
from pathlib import Path
import queue
import re
import struct
import subprocess
import threading
import time
from .api import DWORD, UINT, WORD, FILETIME, SHFILEINFO, ICONINFO, BITMAP, BITMAPINFOHEADER
from smartgrid.core.models import ApplicationRef

log = logging.getLogger(__name__)

def application_id(executable='', aumid=''):
    if aumid:
        return 'aumid:' + aumid.casefold()
    return 'exe:' + ntpath.normpath(executable).casefold() if executable else ''

# Worker request: look for the file of an executable identity.
_FIND = object()

DOCUMENTS = ('.txt', '.pdf', '.chm', '.htm', '.html', '.url', '.rtf', '.md', '.ini', '.log', '.lnk')
# Get-StartApps lists File Explorer under an AppID that is neither a path nor a
# package, while its windows report the executable.
EXPLORER_APPID = 'microsoft.windows.explorer'
_UNINSTALL = re.compile(r'(uninstall|d\u00e9sinstall|desinstall|deinstall)', re.IGNORECASE)


def catalogue_entry_wanted(name, target):
    """Start menu entries that are applications, not uninstallers, help or web links."""
    base = ntpath.basename(target).lower()
    if _UNINSTALL.search(name) or base.startswith('unins') or base.startswith('uninst'):
        return False
    return True


class AppCatalogue:
    def __init__(self, api, cache_dir=None, background=False):
        self.api = api
        self.cache_dir = Path(cache_dir or Path(os.environ.get('LOCALAPPDATA', Path.home())) / 'SmartGrid' / 'icons')
        self.apps = {}
        self.process_cache = {}
        # background: the friendly name and the icon of a running application
        # are read on a worker thread, never inside a window scan (an
        # executable on a slow share would hold it). Off: read at once.
        self.background = background
        # Called, from the worker, once a ref of self.apps was completed.
        self.on_update = None
        self._describe_lock = threading.Lock()
        self._described = set()
        self._describe_queue = queue.SimpleQueue()
        self._worker = None
        # Executable identity -> when its file was last found missing.
        self._missing = {}
        # Executable identities whose file the worker is looking for.
        self._finding = set()

    @staticmethod
    def explorer_path():
        return ntpath.join(os.environ.get('windir') or os.environ.get('SystemRoot') or r'C:\Windows', 'explorer.exe')

    def aliases(self):
        """Former identity -> identity. Aliases are resolved by application(),
        never listed by discover()."""
        return {application_id(aumid=EXPLORER_APPID): application_id(self.explorer_path())}

    def application(self, app_id):
        """The ref of an identity, a former one included (under that former id)."""
        app = self.apps.get(app_id)
        if app is None:
            target = self.apps.get(self.aliases().get(app_id, ''))
            if target is not None:
                # A name, an icon and a launch target; not an installed app.
                return ApplicationRef(app_id, target.name, target.executable, '', target.icon_path, False)
            return self._executable_application(app_id)
        return app

    def resolve(self, app_id):
        """application(), with the file of an executable identity looked for
        now: for an explicit action (a layout applied), never inside a scan."""
        return self.application(app_id) or self._executable_application(app_id, wait=True)

    def _executable_application(self, app_id, wait=False):
        """Ref of an executable identity in no Start menu and not running (a
        portable app pinned before a restart), while its file exists.

        In background mode the file is looked for on the worker (an executable
        on a dead share would hold the window scan): None until it is found,
        then on_update. wait: looked for now, a recent miss included."""
        executable = app_id[4:] if app_id.startswith('exe:') else ''
        if not executable.endswith(('.exe', '.com')):
            return None
        # A missing file (an unplugged drive, a share) is looked for again a
        # minute later by the scans; by an action, unless it was just looked for
        # (outside the controller lock, before the action took it).
        missed = time.monotonic() - self._missing.get(app_id, float('-inf'))
        if missed < (2 if wait else 60):
            return None
        if not wait:
            if self.background:
                with self._describe_lock:
                    if app_id in self._finding:
                        return None
                    self._finding.add(app_id)
                self._enqueue((_FIND, app_id))
                return None
        self._find(app_id)
        return self.apps.get(app_id)

    def _find(self, app_id):
        """Store the ref of an executable identity whose file exists. True when added."""
        executable = app_id[4:]
        try:
            present = os.path.isfile(executable)
        except (OSError, ValueError):
            present = False
        with self._describe_lock:
            self._finding.discard(app_id)
            if not present:
                self._missing[app_id] = time.monotonic()
                return False
            self._missing.pop(app_id, None)
            if app_id in self.apps:
                return False
            stem = ntpath.splitext(ntpath.basename(executable))[0]
            self.apps[app_id] = ApplicationRef(app_id, stem, executable)
        self._request_description(app_id, 0, executable, '')
        return True

    def process_identity(self, pid):
        handle = self.api.OpenProcess(0x1000, False, pid)
        if not handle:
            return ApplicationRef(f'pid:{pid}', f'Process {pid}'), ''
        try:
            times = [FILETIME() for _ in range(4)]
            creation = ''
            if self.api.GetProcessTimes(handle, *(C.byref(item) for item in times)):
                creation = str((times[0].high << 32) | times[0].low)
            key = (pid, creation)
            if key in self.process_cache:
                return self.process_cache[key], creation
            path = C.create_unicode_buffer(32768)
            size = DWORD(len(path))
            executable = path.value if self.api.QueryFullProcessImageNameW(handle, 0, path, C.byref(size)) else ''
            length = UINT(0)
            aumid = ''
            if self.api.GetApplicationUserModelId(handle, C.byref(length), None) == 122 and length.value:
                buf = C.create_unicode_buffer(length.value)
                if self.api.GetApplicationUserModelId(handle, C.byref(length), buf) == 0:
                    aumid = buf.value
            identifier = application_id(executable, aumid) or f'pid:{pid}'
            app = self.apps.get(identifier)
            if app is None:
                # Built once per identity, named after the executable: this
                # runs inside the window scan, so nothing slow here. The stored
                # ref gets its friendly name and its icon from _describe.
                stem = ntpath.splitext(ntpath.basename(executable))[0]
                app = ApplicationRef(identifier, stem or f'Process {pid}', executable, aumid)
                self.apps[identifier] = app
                if executable or aumid:
                    self._request_description(identifier, pid, executable, aumid)
            if creation:
                self.process_cache[key] = app
            # Bound a long-running desktop session's process cache.
            if len(self.process_cache) > 2048:
                self.process_cache = {key: app}
            return app, creation
        finally:
            self.api.CloseHandle(handle)

    def _request_description(self, identifier, pid, executable, aumid):
        """One lookup per identity; a failed one is not tried again."""
        with self._describe_lock:
            if identifier in self._described:
                return
            self._described.add(identifier)
        if self.background:
            self._enqueue((identifier, pid, executable, aumid))
        else:
            self._describe(identifier, pid, executable, aumid)

    def _enqueue(self, request):
        """Hand a request to the worker thread, started when needed."""
        with self._describe_lock:
            self._describe_queue.put(request)
            if self._worker is None or not self._worker.is_alive():
                self._worker = threading.Thread(target=self._describe_loop, name='SmartGrid app names', daemon=True)
                self._worker.start()

    def _describe_loop(self):
        # The shell calls need COM on this thread (STA), for its whole life.
        com_result = -1
        try:
            com_result = self.api.CoInitializeEx(None, 2)
        except Exception:
            log.debug('COM unavailable on the application names thread', exc_info=True)
        try:
            changed = False
            while True:
                request = self._describe_queue.get()
                if request is None:
                    return
                try:
                    if request[0] is _FIND:
                        changed |= self._find(request[1])
                    else:
                        changed |= self._describe(*request)
                except Exception:
                    log.exception('Application %s could not be described', request[0])
                # One wake-up for a burst (a first scan asks for every application).
                callback = self.on_update
                if changed and self._describe_queue.empty():
                    changed = False
                    try:
                        if callback:
                            callback()
                    except Exception:
                        log.exception('Application update subscriber failed')
        finally:
            if com_result >= 0:
                self.api.CoUninitialize()

    def _describe(self, identifier, pid, executable, aumid):
        """Complete the stored ref of a running application. True when it changed."""
        described = self.describe_process(identifier, pid, executable, aumid)
        with self._describe_lock:
            app = self.apps.get(identifier)
            # A Start menu entry read meanwhile is the reference.
            if app is None or app.installed or (app.name, app.icon_path) == (described.name, described.icon_path):
                return False
            # In place: the process cache holds this same ref.
            app.name, app.icon_path = described.name, described.icon_path
            return True

    def close(self):
        """Stop the worker thread, if any; a later request starts one again."""
        with self._describe_lock:
            worker, self._worker = self._worker, None
        if worker is not None and worker.is_alive():
            self._describe_queue.put(None)

    def describe_process(self, identifier, pid, executable, aumid):
        """Ref of a running application that the Start menu catalogue does not list."""
        stem = ntpath.splitext(ntpath.basename(executable))[0]
        name = icon = ''
        for source, target in (('shell', 'shell:AppsFolder\\' + aumid if aumid else ''), ('file', executable)):
            if not target:
                continue
            try:
                name = name or (self.shell_name(target) if source == 'shell' else self.version_name(target))
            except Exception:
                log.debug('No display name for %s', target, exc_info=True)
            try:
                icon = icon or self.icon(target)
            except Exception:
                log.debug('No icon for %s', target, exc_info=True)
        return ApplicationRef(identifier, name or stem or f'Process {pid}', executable, aumid, icon)

    def version_name(self, executable):
        """FileDescription, else ProductName, of an executable's version resource."""
        if not executable:
            return ''
        handle = DWORD()
        size = self.api.GetFileVersionInfoSizeW(executable, C.byref(handle))
        if not size:
            return ''
        block = C.create_string_buffer(size)
        if not self.api.GetFileVersionInfoW(executable, 0, size, block):
            return ''
        value, length = C.c_void_p(), UINT()
        codepages = []
        start = C.addressof(block)
        if (self.api.VerQueryValueW(block, '\\VarFileInfo\\Translation', C.byref(value), C.byref(length)) and value.value
                and length.value >= 2 * C.sizeof(WORD) and start <= value.value <= start + size - 2 * C.sizeof(WORD)):
            pair = C.cast(value, C.POINTER(WORD))
            codepages.append(f'{pair[0]:04x}{pair[1]:04x}')
        for fallback in ('040904b0', '040904e4'):
            if fallback not in codepages:
                codepages.append(fallback)
        for field in ('FileDescription', 'ProductName'):
            for codepage in codepages:
                value, length = C.c_void_p(), UINT()
                if self.api.VerQueryValueW(block, f'\\StringFileInfo\\{codepage}\\{field}', C.byref(value), C.byref(length)) and value.value and length.value:
                    # The length comes from the resource: never read past the block.
                    if not start <= value.value < start + size:
                        continue
                    count = min(length.value, (start + size - value.value) // C.sizeof(C.c_wchar))
                    text = C.wstring_at(value.value, count).split('\0')[0].strip()
                    if text:
                        return text
        return ''

    def shell_name(self, target):
        """Display name of a shell item (shell:AppsFolder\\<AppID>)."""
        info = SHFILEINFO()
        pidl = C.c_void_p()
        attributes = DWORD()
        com_result = self.api.CoInitializeEx(None, 2)
        if com_result < 0 and com_result != -2147417850:  # existing MTA apartment is valid
            return ''
        try:
            if self.api.SHParseDisplayName(target, None, C.byref(pidl), 0, C.byref(attributes)) != 0:
                return ''
            # SHGFI_DISPLAYNAME | SHGFI_PIDL
            if not self.api.SHGetFileInfoW(C.cast(pidl, C.c_wchar_p), 0, C.byref(info), C.sizeof(info), 0x200 | 8):
                return ''
            return info.szDisplayName.strip()
        finally:
            if pidl:
                self.api.CoTaskMemFree(pidl)
            if com_result >= 0:
                self.api.CoUninitialize()

    def discover(self):
        """Start menu catalogue: Get-StartApps plus Start menu shortcuts, deduplicated.

        Desktop apps listed by Get-StartApps with a path AppID
        ({known-folder-GUID}\app.exe) become executable identities, so that a
        catalogue entry and a running window of the same app share one id.
        """
        # All calls are bounded; no command strings originate in user/archive data.
        script = r"""
$ErrorActionPreference='SilentlyContinue'; [Console]::OutputEncoding=[System.Text.UTF8Encoding]::new(); $out=@();
Get-StartApps | ForEach-Object { $out += [PSCustomObject]@{name=$_.Name; aumid=$_.AppID; executable=''} };
$ws=New-Object -ComObject WScript.Shell;
@([Environment]::GetFolderPath('StartMenu'),[Environment]::GetFolderPath('CommonStartMenu')) | ForEach-Object {
 Get-ChildItem $_ -Filter *.lnk -Recurse | ForEach-Object {
  $s=$ws.CreateShortcut($_.FullName); if($s.TargetPath -and (Test-Path $s.TargetPath)) {
   $out += [PSCustomObject]@{name=$_.BaseName; executable=$s.TargetPath; aumid=''}
  }
 }
}; ConvertTo-Json -InputObject @($out) -Compress
"""
        try:
            result = subprocess.run(['powershell.exe', '-NoLogo', '-NoProfile', '-NonInteractive', '-Command', script], capture_output=True, timeout=60, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if result.returncode:
                raise RuntimeError('Start menu catalogue query failed')
            rows = json.loads(result.stdout.decode('utf-8-sig', errors='replace') or '[]')
            entries = {}
            # Name -> id of the executable entry / ids of the plain (non-package) AppID entries.
            executables, plain = {}, {}
            for row in rows if isinstance(rows, list) else [rows]:
                name = str(row.get('name') or '').strip()
                executable = str(row.get('executable') or '')
                aumid = str(row.get('aumid') or '')
                if not name or not catalogue_entry_wanted(name, executable or aumid):
                    continue
                if aumid and not executable:
                    if aumid.casefold() == EXPLORER_APPID:
                        # The former AppID identity stays known to application().
                        executable, aumid = self.explorer_path(), ''
                    else:
                        resolved = self.resolve_path_appid(aumid)
                        if resolved is not None:
                            executable, aumid = resolved, ''
                # Only executable shortcuts are applications; never run documents or links.
                if executable and not executable.lower().endswith(('.exe', '.com')):
                    continue
                if aumid and ('://' in aumid or aumid.lower().endswith(DOCUMENTS)):
                    continue
                identifier = application_id(executable, aumid)
                if not identifier:
                    continue
                # One entry per identity; Get-StartApps rows come first, so their
                # (localized) name wins over a shortcut's file name.
                if identifier in entries:
                    continue
                # Prefer the executable identity of a desktop app that also has an
                # explicit Start menu AppID: running windows report the executable.
                # Packaged apps (Package!App) are never merged by name.
                key = name.casefold()
                if executable:
                    for twin in plain.pop(key, ()):
                        entries.pop(twin, None)
                    executables.setdefault(key, identifier)
                elif '!' not in aumid:
                    if key in executables:
                        continue
                    plain.setdefault(key, []).append(identifier)
                entries[identifier] = (name, executable, aumid)
            for identifier, (name, executable, aumid) in entries.items():
                icon = self.icon(executable or ('shell:AppsFolder\\' + aumid))
                with self._describe_lock:
                    self.apps[identifier] = ApplicationRef(identifier, name, executable, aumid, icon, True)
        except (OSError, subprocess.TimeoutExpired, ValueError, RuntimeError, AttributeError, TypeError):
            log.exception('Application catalogue incomplete; discovered running applications retained')
        return sorted(self.apps.values(), key=lambda app: (app.name.casefold(), app.id))

    def resolve_path_appid(self, appid):
        """{known-folder-GUID}\\relative\\app.exe or an absolute path to an executable path."""
        match = re.fullmatch(r'\{([0-9a-fA-F-]{36})\}\\(.+)', appid)
        if match:
            folder = self.known_folder(match.group(1))
            if not folder:
                return None
            path = ntpath.join(folder, match.group(2))
        elif re.match(r'^[a-zA-Z]:\\', appid):
            path = appid
        else:
            return None
        return path if os.path.isfile(path) else None

    def known_folder(self, guid):
        try:
            from .virtual_desktops import GUID
            shell32 = C.WinDLL('shell32')
            ole32 = C.WinDLL('ole32')
            shell32.SHGetKnownFolderPath.argtypes = [C.POINTER(GUID), DWORD, C.c_void_p, C.POINTER(C.c_wchar_p)]
            shell32.SHGetKnownFolderPath.restype = C.c_long
            ole32.CoTaskMemFree.argtypes = [C.c_void_p]
            path = C.c_wchar_p()
            if shell32.SHGetKnownFolderPath(C.byref(GUID.parse(guid)), 0, None, C.byref(path)) != 0:
                return None
            try:
                return path.value
            finally:
                ole32.CoTaskMemFree(C.cast(path, C.c_void_p))
        except (OSError, AttributeError, ValueError):
            return None

    def icon(self, executable):
        if not executable:
            return ''
        target = self.cache_dir / (hashlib.sha256(executable.casefold().encode()).hexdigest() + '.ico')
        if target.exists():
            return str(target)
        info = SHFILEINFO()
        pidl = C.c_void_p()
        attributes = DWORD()
        source = executable
        flags = 0x100
        com_result = self.api.CoInitializeEx(None, 2)
        if com_result < 0 and com_result != -2147417850:  # existing MTA apartment is valid
            return ''
        try:
            if executable.startswith('shell:'):
                if self.api.SHParseDisplayName(executable, None, C.byref(pidl), 0, C.byref(attributes)) != 0:
                    return ''
                source = C.cast(pidl, C.c_wchar_p)
                flags |= 8
            found = self.api.SHGetFileInfoW(source, 0, C.byref(info), C.sizeof(info), flags)
        finally:
            if pidl:
                self.api.CoTaskMemFree(pidl)
            if com_result >= 0:
                self.api.CoUninitialize()
        if not found:
            return ''
        icon = ICONINFO()
        try:
            if not self.api.GetIconInfo(info.hIcon, C.byref(icon)) or not icon.hbmColor:
                return ''
            bitmap = BITMAP()
            if not self.api.GetObjectW(icon.hbmColor, C.sizeof(bitmap), C.byref(bitmap)):
                return ''
            width, height = bitmap.bmWidth, abs(bitmap.bmHeight)
            if not (0 < width <= 256 and 0 < height <= 256):
                return ''
            header = BITMAPINFOHEADER(C.sizeof(BITMAPINFOHEADER), width, height, 1, 32, 0, width * height * 4, 0, 0, 0, 0)
            pixels = C.create_string_buffer(width * height * 4)
            dc = self.api.GetDC(None)
            try:
                if self.api.GetDIBits(dc, icon.hbmColor, 0, height, pixels, C.byref(header), 0) != height:
                    return ''
            finally:
                self.api.ReleaseDC(None, dc)
            mask_stride = ((width + 31) // 32) * 4
            mask_header = BITMAPINFOHEADER(40, width, height, 1, 1, 0, mask_stride * height, 0, 0, 2, 0)
            mask_info = C.create_string_buffer(bytes(mask_header) + b'\0\0\0\0\xff\xff\xff\0')
            mask = C.create_string_buffer(mask_stride * height)
            dc = self.api.GetDC(None)
            try:
                self.api.GetDIBits(dc, icon.hbmMask, 0, height, mask, mask_info, 0)
            finally:
                self.api.ReleaseDC(None, dc)
            header.biHeight = height * 2
            data = bytes(header) + pixels.raw + mask.raw
            self.cache_dir.mkdir(parents=True, exist_ok=True)
            # Whole or absent: another thread may look this icon up meanwhile.
            partial = target.with_name(f'{target.name}.{threading.get_ident()}.tmp')
            partial.write_bytes(struct.pack('<HHH', 0, 1, 1) + struct.pack('<BBBBHHII', width % 256, height % 256, 0, 0, 1, 32, len(data), 22) + data)
            os.replace(partial, target)
            return str(target)
        except OSError:
            log.exception('Could not cache application icon')
            return ''
        finally:
            if icon.hbmColor:
                self.api.DeleteObject(icon.hbmColor)
            if icon.hbmMask:
                self.api.DeleteObject(icon.hbmMask)
            if info.hIcon:
                self.api.DestroyIcon(info.hIcon)
