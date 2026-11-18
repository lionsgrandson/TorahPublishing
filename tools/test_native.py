"""Run production transaction tests only in disposable directories, never install into Word."""
from pathlib import Path
import json
import subprocess
import uuid
from project import ROOT, write_json
from build_installer import compile_exe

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
subprocess.run([str(test_exe), str(folder / 'fixtures'), str(result_path), str(mock)], check=True)
result = json.loads(result_path.read_text(encoding='utf-8'))
assert all(item['status'] == 'PASS' for item in result['results'])
write_json(ROOT / 'build/native-test-results.json', result)
print('PASS:', len(result['results']), 'native checks; only disposable fixture paths used.')
