"""Regression check for VBE mis-importing LF-only FRM files as standard modules."""
from pathlib import Path
from tempfile import TemporaryDirectory
from build_word import stage_imports
from project import ROOT, source_code, digest, write_json

checks = {}
(ROOT / 'build').mkdir(exist_ok=True)
with TemporaryDirectory(prefix='staged-import-', dir=ROOT / 'build') as temporary:
    folder = Path(temporary)
    stage_imports(folder)
    for name in ('UserForm1', 'UserForm2', 'frmFileOrder'):
        frm = folder / (name + '.frm')
        raw = frm.read_bytes()
        checks[name + '_native_header'] = raw.startswith(b'VERSION 5.00\r\nBegin ')
        checks[name + '_crlf_only'] = b'\n' not in raw.replace(b'\r\n', b'')
        checks[name + '_source_preserved'] = source_code(frm.read_text(encoding='ascii')) == source_code(
            (ROOT / 'source/forms' / frm.name).read_text(encoding='utf-8'))
        checks[name + '_designer_preserved'] = digest(folder / (name + '.frx')) == digest(
            ROOT / 'source/forms' / (name + '.frx'))
assert all(checks.values()), checks
write_json(ROOT / 'build/import-staging-test-results.json', {'status': 'PASS', 'checks': checks})
print('PASS:', len(checks), 'VBE form-import staging checks.')
