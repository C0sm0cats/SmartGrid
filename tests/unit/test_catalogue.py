"""Start menu catalogue parsing, without PowerShell or Win32."""
import ctypes as C
import json
import threading
import unittest
from types import SimpleNamespace
from unittest.mock import patch
from smartgrid.platform.windows import apps as catalogue


class CatalogueTests(unittest.TestCase):
    def discover(self, rows, files=()):
        result = catalogue.AppCatalogue(api=None, cache_dir='unused')
        result.icon = lambda target: ''
        result.known_folder = lambda guid: r'C:\Windows\System32'
        output = SimpleNamespace(returncode=0, stdout=json.dumps(rows).encode())
        with patch.object(catalogue.subprocess, 'run', return_value=output), \
             patch.object(catalogue.os.path, 'isfile', side_effect=lambda path: path in files):
            return {app.name: app for app in result.discover()}

    def test_desktop_appids_become_executables_and_duplicates_merge(self):
        apps = self.discover([
            {'name': 'Notepad', 'aumid': r'{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\notepad.exe', 'executable': ''},
            {'name': 'File Explorer', 'aumid': 'Microsoft.Windows.Explorer', 'executable': ''},
            {'name': 'File Explorer', 'aumid': '', 'executable': r'C:\Windows\explorer.exe'},
            {'name': 'Terminal', 'aumid': 'Microsoft.WindowsTerminal_8wekyb3d8bbwe!App', 'executable': ''},
        ], files={r'C:\Windows\System32\notepad.exe'})
        self.assertEqual(apps['Notepad'].id, r'exe:c:\windows\system32\notepad.exe')
        self.assertEqual(apps['File Explorer'].id, r'exe:c:\windows\explorer.exe')
        self.assertEqual(apps['Terminal'].id, 'aumid:microsoft.windowsterminal_8wekyb3d8bbwe!app')
        self.assertTrue(all(app.installed for app in apps.values()))

    def test_pinned_portable_executable_resolves_from_its_file(self):
        """A portable app in no Start menu, not running since a restart, stays launchable."""
        result = catalogue.AppCatalogue(api=None, cache_dir='unused')
        described = []
        result._request_description = lambda *args: described.append(args)
        path = r'c:\tools\vscode\code.exe'
        with patch.object(catalogue.os.path, 'isfile', side_effect=lambda p: p == path) as isfile:
            app = result.application('exe:' + path)
            self.assertEqual((app.id, app.name, app.executable, app.installed), ('exe:' + path, 'code', path, False))
            self.assertIs(result.application('exe:' + path), app)
            self.assertEqual(described, [('exe:' + path, 0, path, '')])
            # A missing file is not looked for at every scan...
            self.assertIsNone(result.application(r'exe:c:\gone\app.exe'))
            self.assertIsNone(result.application(r'exe:c:\gone\app.exe'))
            self.assertEqual(isfile.call_count, 2)
            # ...but by an action (a drive plugged back in), unless just looked for.
            self.assertIsNone(result.resolve(r'exe:c:\gone\app.exe'))
            self.assertEqual(isfile.call_count, 2)
            result._missing[r'exe:c:\gone\app.exe'] -= 3
            self.assertIsNone(result.resolve(r'exe:c:\gone\app.exe'))
            self.assertEqual(isfile.call_count, 3)
            self.assertIsNone(result.application(r'exe:c:\tools\notes.txt'))

    def test_scan_never_looks_for_a_pinned_file_itself(self):
        """Background mode: the file (maybe on a dead share) is looked for on the worker."""
        result = catalogue.AppCatalogue(api=SimpleNamespace(CoInitializeEx=lambda *a: -1), cache_dir='unused', background=True)
        result._describe = lambda *args: False
        path = r'c:\tools\vscode\code.exe'
        scanner, threads, updated = threading.current_thread(), [], threading.Event()
        def isfile(p):
            threads.append(threading.current_thread())
            return p == path
        result.on_update = updated.set
        try:
            with patch.object(catalogue.os.path, 'isfile', side_effect=isfile):
                self.assertIsNone(result.application('exe:' + path))
                self.assertIsNone(result.application('exe:' + path))
                self.assertTrue(updated.wait(5))
                self.assertEqual(result.application('exe:' + path).executable, path)
        finally:
            result.close()
        self.assertEqual(len(threads), 1)
        self.assertIsNot(threads[0], scanner)

    def test_uninstallers_documents_and_links_are_skipped(self):
        apps = self.discover([
            {'name': 'Uninstall Foo', 'aumid': '', 'executable': r'C:\Foo\unins000.exe'},
            {'name': 'Foo Help', 'aumid': r'C:\Foo\help.chm', 'executable': ''},
            {'name': 'Foo website', 'aumid': 'https://foo.example', 'executable': ''},
            {'name': 'Foo', 'aumid': '', 'executable': r'C:\Foo\foo.exe'},
        ])
        self.assertEqual(list(apps), ['Foo'])

    def test_packaged_apps_sharing_a_name_are_both_kept(self):
        result = catalogue.AppCatalogue(api=None, cache_dir='unused')
        result.icon = lambda target: ''
        rows = [
            {'name': 'Copilot', 'aumid': 'Microsoft.Copilot_8wekyb3d8bbwe!App', 'executable': ''},
            {'name': 'Copilot', 'aumid': 'Microsoft.MicrosoftOfficeHub_8wekyb3d8bbwe!Microsoft.MicrosoftOfficeHub', 'executable': ''},
        ]
        output = SimpleNamespace(returncode=0, stdout=json.dumps(rows).encode())
        with patch.object(catalogue.subprocess, 'run', return_value=output):
            apps = result.discover()
        self.assertEqual([(app.name, app.id) for app in apps], [
            ('Copilot', 'aumid:microsoft.copilot_8wekyb3d8bbwe!app'),
            ('Copilot', 'aumid:microsoft.microsoftofficehub_8wekyb3d8bbwe!microsoft.microsoftofficehub'),
        ])

    def test_explorer_appid_becomes_the_executable_named_as_the_start_menu_entry(self):
        result = catalogue.AppCatalogue(api=None, cache_dir='unused')
        icons = []
        result.icon = lambda target: icons.append(target) or 'explorer.ico'
        rows = [
            {'name': 'Explorateur de fichiers', 'aumid': 'Microsoft.Windows.Explorer', 'executable': ''},
            {'name': 'File Explorer', 'aumid': '', 'executable': r'C:\Windows\explorer.exe'},
        ]
        output = SimpleNamespace(returncode=0, stdout=json.dumps(rows).encode())
        with patch.object(catalogue.subprocess, 'run', return_value=output), \
             patch.dict(catalogue.os.environ, {'windir': r'C:\Windows'}):
            apps = {app.id: app for app in result.discover()}
        explorer = apps[r'exe:c:\windows\explorer.exe']
        self.assertEqual((explorer.name, explorer.executable, explorer.aumid, explorer.installed),
                         ('Explorateur de fichiers', r'C:\Windows\explorer.exe', '', True))
        self.assertEqual(icons, [r'C:\Windows\explorer.exe'])
        # A template saved under the former identity still has a name, an icon and a
        # launch target, by lookup only: it is no second application in the list.
        self.assertEqual(list(apps), [r'exe:c:\windows\explorer.exe'])
        self.assertNotIn('aumid:microsoft.windows.explorer', result.apps)
        with patch.dict(catalogue.os.environ, {'windir': r'C:\Windows'}):
            self.assertEqual(result.aliases(), {'aumid:microsoft.windows.explorer': r'exe:c:\windows\explorer.exe'})
            alias = result.application('aumid:microsoft.windows.explorer')
            self.assertIs(result.application(explorer.id), explorer)
        self.assertEqual((alias.id, alias.name, alias.executable, alias.aumid, alias.icon_path, alias.installed),
                         ('aumid:microsoft.windows.explorer', 'Explorateur de fichiers', r'C:\Windows\explorer.exe', '', 'explorer.ico', False))
        self.assertIsNone(result.application('aumid:unknown'))

    def test_desktop_appid_and_shortcut_sharing_a_name_still_merge(self):
        apps = self.discover([
            {'name': 'Remote Desktop', 'aumid': 'Microsoft.Windows.RemoteDesktop', 'executable': ''},
            {'name': 'Tool', 'aumid': 'Vendor.Tool', 'executable': ''},
            {'name': 'Tool', 'aumid': 'Vendor.Tool.Beta', 'executable': ''},
            {'name': 'Remote Desktop', 'aumid': '', 'executable': r'C:\Windows\System32\mstsc.exe'},
            {'name': 'remote desktop', 'aumid': 'Other.RemoteDesktop', 'executable': ''},
        ])
        self.assertEqual(apps['Remote Desktop'].id, r'exe:c:\windows\system32\mstsc.exe')
        self.assertNotIn('remote desktop', apps)
        result = catalogue.AppCatalogue(api=None, cache_dir='unused')
        result.icon = lambda target: ''
        rows = [{'name': 'Tool', 'aumid': 'Vendor.Tool', 'executable': ''}, {'name': 'Tool', 'aumid': 'Vendor.Tool.Beta', 'executable': ''}]
        with patch.object(catalogue.subprocess, 'run', return_value=SimpleNamespace(returncode=0, stdout=json.dumps(rows).encode())):
            self.assertEqual([app.id for app in result.discover()], ['aumid:vendor.tool', 'aumid:vendor.tool.beta'])


class ProcessApi:
    """Process queries of the scan; pid -> (executable, aumid)."""
    def __init__(self, processes):
        self.processes = processes
        self.creation = 7
        self.com = []

    def CoInitializeEx(self, reserved, model):
        self.com.append(('init', model, threading.current_thread().name))
        return 0

    def CoUninitialize(self):
        pass

    def OpenProcess(self, access, inherit, pid):
        return pid if pid in self.processes else 0

    def CloseHandle(self, handle):
        return 1

    def GetProcessTimes(self, handle, creation, *others):
        creation._obj.low = self.creation
        return 1

    def QueryFullProcessImageNameW(self, handle, flags, path, size):
        path.value = self.processes[handle][0]
        return bool(path.value)

    def GetApplicationUserModelId(self, handle, length, buffer):
        aumid = self.processes[handle][1]
        if not aumid:
            return 15700
        if buffer is None:
            length._obj.value = len(aumid) + 1
            return 122
        buffer.value = aumid
        return 0


class ProcessIdentityTests(unittest.TestCase):
    CODE = r'C:\Users\me\_Tools\VSCode\Code.exe'
    COPILOT = r'C:\Program Files\WindowsApps\Microsoft.Copilot\CopilotApp.exe'
    AUMID = 'Microsoft.Copilot_8wekyb3d8bbwe!App'

    def catalogue(self, icons=None, names=None, shell_names=None):
        result = catalogue.AppCatalogue(ProcessApi({10: (self.CODE, ''), 11: (self.CODE, ''), 20: (self.COPILOT, self.AUMID)}), cache_dir='unused')
        self.icon_calls, self.name_calls = [], []
        def icon(target):
            self.icon_calls.append(target)
            return (icons or {}).get(target, '')
        def version_name(target):
            self.name_calls.append(target)
            value = (names or {}).get(target, '')
            if isinstance(value, Exception):
                raise value
            return value
        result.icon = icon
        result.version_name = version_name
        result.shell_name = lambda target: (shell_names or {}).get(target, '')
        return result

    def test_unlisted_executable_gets_its_icon_and_file_description(self):
        result = self.catalogue(icons={self.CODE: 'code.ico'}, names={self.CODE: 'Visual Studio Code'})
        app, creation = result.process_identity(10)
        self.assertEqual((app.id, app.name, app.executable, app.icon_path, app.installed),
                         ('exe:' + self.CODE.casefold(), 'Visual Studio Code', self.CODE, 'code.ico', False))
        self.assertEqual(creation, '7')
        self.assertEqual(self.icon_calls, [self.CODE])

    def test_missing_or_failing_version_information_falls_back_to_the_stem(self):
        for names in ({}, {self.CODE: OSError('unreadable')}):
            result = self.catalogue(icons={self.CODE: 'code.ico'}, names=names)
            app, _ = result.process_identity(10)
            self.assertEqual((app.name, app.icon_path), ('Code', 'code.ico'))

    def test_packaged_process_tries_the_shell_item_before_the_executable(self):
        shell = 'shell:AppsFolder\\' + self.AUMID
        result = self.catalogue(icons={shell: 'shell.ico', self.COPILOT: 'exe.ico'}, shell_names={shell: 'Copilot'})
        app, _ = result.process_identity(20)
        self.assertEqual((app.id, app.name, app.aumid, app.icon_path), ('aumid:' + self.AUMID.casefold(), 'Copilot', self.AUMID, 'shell.ico'))
        self.assertEqual((self.icon_calls, self.name_calls), ([shell], []))

    def test_packaged_process_falls_back_to_the_executable(self):
        shell = 'shell:AppsFolder\\' + self.AUMID
        result = self.catalogue(icons={self.COPILOT: 'exe.ico'}, names={self.COPILOT: 'Microsoft Copilot'})
        app, _ = result.process_identity(20)
        self.assertEqual((app.name, app.icon_path), ('Microsoft Copilot', 'exe.ico'))
        self.assertEqual(self.icon_calls, [shell, self.COPILOT])

    def test_catalogue_entry_is_reused_without_another_icon_lookup(self):
        result = self.catalogue(icons={self.CODE: 'other.ico'}, names={self.CODE: 'Other'})
        listed = catalogue.ApplicationRef('exe:' + self.CODE.casefold(), 'VS Code', self.CODE, '', 'listed.ico', True)
        result.apps[listed.id] = listed
        app, _ = result.process_identity(10)
        self.assertIs(app, listed)
        self.assertEqual((self.icon_calls, self.name_calls), ([], []))

    def test_failed_lookup_is_not_retried_by_later_scans(self):
        result = self.catalogue()
        first, _ = result.process_identity(10)
        self.assertEqual((first.name, first.icon_path), ('Code', ''))
        self.assertEqual((self.icon_calls, self.name_calls), ([self.CODE], [self.CODE]))
        again, _ = result.process_identity(10)
        self.assertIs(again, first)
        # Neither for another process of that application, nor for a reused pid.
        self.assertIs(result.process_identity(11)[0], first)
        result.api.creation = 8
        self.assertIs(result.process_identity(10)[0], first)
        self.assertEqual((self.icon_calls, self.name_calls), ([self.CODE], [self.CODE]))

    def test_icon_failure_never_fails_the_scan(self):
        result = self.catalogue(names={self.CODE: 'Visual Studio Code'})
        result.icon = lambda target: 1 / 0
        with self.assertNoLogs(catalogue.log, 'INFO'):
            app, _ = result.process_identity(10)
        self.assertEqual((app.name, app.icon_path), ('Visual Studio Code', ''))

    def test_scan_gets_the_stem_and_the_worker_completes_the_ref(self):
        result = self.catalogue(icons={self.CODE: 'code.ico'}, names={self.CODE: 'Visual Studio Code'})
        result.background = True
        release, started, updated = threading.Event(), threading.Event(), threading.Event()
        described = result.describe_process
        def slow(*args):
            started.set()
            self.assertTrue(release.wait(5))
            self.threads.append(threading.current_thread())
            return described(*args)
        self.threads = []
        result.describe_process = slow
        result.on_update = updated.set
        try:
            # A slow share: the scan still returns at once, named after the executable.
            app, _ = result.process_identity(10)
            self.assertTrue(started.wait(5))
            self.assertEqual((app.name, app.icon_path, self.icon_calls, self.name_calls), ('Code', '', [], []))
            self.assertIs(result.process_identity(11)[0], app)
            release.set()
            self.assertTrue(updated.wait(5))
        finally:
            release.set()
            result.close()
        # The same ref, completed off the scanning thread, with COM of its own.
        self.assertEqual((app.name, app.icon_path), ('Visual Studio Code', 'code.ico'))
        self.assertIs(result.apps[app.id], app)
        self.assertNotIn(threading.current_thread(), self.threads)
        self.assertEqual((self.icon_calls, self.name_calls), ([self.CODE], [self.CODE]))
        self.assertEqual(result.api.com, [('init', 2, self.threads[0].name)])

    def test_description_never_replaces_a_start_menu_entry(self):
        result = self.catalogue(icons={self.CODE: 'other.ico'}, names={self.CODE: 'Other'})
        app, _ = result.process_identity(10)
        listed = catalogue.ApplicationRef(app.id, 'VS Code', self.CODE, '', 'listed.ico', True)
        result.apps[app.id] = listed
        self.assertFalse(result._describe(app.id, 10, self.CODE, ''))
        self.assertEqual((listed.name, listed.icon_path), ('VS Code', 'listed.ico'))

    def test_process_without_an_image_path_is_not_looked_up(self):
        result = self.catalogue()
        result.api.processes[30] = ('', '')
        app, _ = result.process_identity(30)
        self.assertEqual((app.id, app.name, app.icon_path), ('pid:30', 'Process 30', ''))
        self.assertEqual((self.icon_calls, self.name_calls), ([], []))


class VersionApi:
    """version.dll over a dictionary of version resource values."""
    SIZE = 1024

    def __init__(self, values, claimed=None):
        self.values = values
        self.claimed = claimed
        self.used = 0
        self.queries = []

    def GetFileVersionInfoSizeW(self, path, handle):
        return self.SIZE if self.values is not None else 0

    def GetFileVersionInfoW(self, path, handle, size, block):
        return 1

    def VerQueryValueW(self, block, name, value, length):
        self.queries.append(name)
        found = self.values.get(name)
        if found is None:
            return 0
        if isinstance(found, tuple):
            buffer = (catalogue.WORD * len(found))(*found)
            count = C.sizeof(buffer)
        else:
            buffer = C.create_unicode_buffer(found)
            count = len(found) + 1
        # As version.dll does: a pointer into the block.
        size = C.sizeof(buffer)
        if isinstance(found, str) and self.claimed:
            # The last characters of the block, not terminated.
            size = (len(found)) * C.sizeof(C.c_wchar)
            self.used = self.SIZE - size
        C.memmove(C.addressof(block) + self.used, buffer, size)
        value._obj.value = C.addressof(block) + self.used
        length._obj.value = self.claimed or count
        self.used += size
        return 1


class VersionNameTests(unittest.TestCase):
    def name(self, values, claimed=None):
        self.api = VersionApi(values, claimed)
        return catalogue.AppCatalogue(self.api, cache_dir='unused').version_name(r'C:\app.exe')

    def test_file_description_in_the_first_translation(self):
        self.assertEqual(self.name({
            r'\VarFileInfo\Translation': (0x040c, 0x04b0, 0x0409, 0x04b0),
            r'\StringFileInfo\040c04b0\FileDescription': ' Explorateur ',
            r'\StringFileInfo\040904b0\FileDescription': 'Explorer',
            r'\StringFileInfo\040c04b0\ProductName': 'Produit',
        }), 'Explorateur')

    def test_fallback_codepages_then_product_name(self):
        self.assertEqual(self.name({r'\StringFileInfo\040904e4\FileDescription': 'Legacy'}), 'Legacy')
        self.assertEqual(self.name({
            r'\VarFileInfo\Translation': (0x0409, 0x04b0),
            r'\StringFileInfo\040904b0\FileDescription': ' ',
            r'\StringFileInfo\040904b0\ProductName': 'Product',
        }), 'Product')
        self.assertEqual(self.api.queries.count(r'\StringFileInfo\040904b0\FileDescription'), 1)

    def test_resource_length_beyond_the_block_is_not_read(self):
        # A damaged resource: the length it gives runs past the version block.
        self.assertEqual(self.name({r'\StringFileInfo\040904b0\FileDescription': 'Edge'}, claimed=10**6), 'Edge')

    def test_no_version_resource(self):
        self.assertEqual(self.name(None), '')
        self.assertEqual(self.name({}), '')


if __name__ == '__main__':
    unittest.main()
