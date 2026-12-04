"""Run production transaction tests only in disposable directories, never install into Word."""
from pathlib import Path
import argparse
import json
import subprocess
import uuid
from project import ROOT, write_json
from build_installer import compile_exe

parser = argparse.ArgumentParser()
parser.add_argument('--isolated-desktop', action='store_true', help='Keep disposable fixture windows independent of open personal Word windows.')
args = parser.parse_args()
folder = ROOT / 'build/native-tests' / uuid.uuid4().hex
folder.mkdir(parents=True)
payload = folder / 'fixture-payload.bin'
payload.write_bytes(b'TorahPublishing native engine fixture; no VBA or client documents.\n')
sources = [ROOT / 'installer/native' / n for n in ('Setup.cs', 'PackageInfo.cs')]
test_exe = folder / 'NativeTests.exe'
compile_exe(sources + [ROOT / 'tests/delivery_native_installer.cs'], test_exe, payload, main='NativeTests', gui=False)
mock = folder / 'WINWORD.exe'
compile_exe([ROOT / 'tests/delivery_word_process_fixture.cs'], mock, payload, main='WordProcessFixture')
result_path = folder / 'results.json'
startup = None
desktop = None
if args.isolated_desktop:
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.WinDLL('user32', use_last_error=True)
    user32.CreateDesktopW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p]
    user32.CreateDesktopW.restype = wintypes.HANDLE
    user32.CloseDesktop.argtypes = [wintypes.HANDLE]
    user32.CloseDesktop.restype = wintypes.BOOL
    name = 'TorahPublishingQA-' + uuid.uuid4().hex
    desktop = user32.CreateDesktopW(name, None, None, 0, 0x1ff, None)
    if not desktop:
        raise ctypes.WinError(ctypes.get_last_error())
    import win32process
    startup = win32process.STARTUPINFO()
    startup.lpDesktop = name
try:
    command = [str(test_exe), str(folder / 'fixtures'), str(result_path), str(mock)]
    if startup is not None:
        import win32event
        process, thread, _, _ = win32process.CreateProcess(str(test_exe), subprocess.list2cmdline(command), None, None, False, 0, None, str(ROOT), startup)
        thread.Close()
        try:
            if win32event.WaitForSingleObject(process, 120000) != win32event.WAIT_OBJECT_0:
                win32process.TerminateProcess(process, 2)  # Only this owned fixture process.
                raise TimeoutError('Disposable native fixture timed out.')
            if win32process.GetExitCodeProcess(process) != 0:
                raise RuntimeError('Native fixture failed; inspect ' + str(result_path))
        finally:
            process.Close()
    else:
        subprocess.run(command, check=True, timeout=120)
finally:
    if desktop:
        user32.CloseDesktop(desktop)
result = json.loads(result_path.read_text(encoding='utf-8'))
result['isolatedFixtureDesktop'] = args.isolated_desktop
assert all(item['status'] == 'PASS' for item in result['results'])
write_json(ROOT / 'build/native-test-results.json', result)
print('PASS:', len(result['results']), 'native checks; only disposable fixture paths used.')
