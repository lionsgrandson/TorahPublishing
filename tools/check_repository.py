"""Validate source completeness, resource provenance and publication hygiene."""
import argparse
import json
from pathlib import Path
import re
import xml.etree.ElementTree as ET
from project import ROOT, source_modules, manual_bundle, digest, source_manifest, write_json


def check():
    modules = source_modules()
    assert len(modules) == 15, 'Unexpected VBA module inventory.'
    release = json.loads((ROOT / 'RELEASE.json').read_text(encoding='utf-8'))
    version = release['version'] + '.' + str(release['revision'])
    setup = (ROOT / 'installer/native/Setup.cs').read_text(encoding='utf-8')
    assert 'AssemblyVersion("' + version + '")' in setup
    assert 'AssemblyFileVersion("' + version + '")' in setup
    assert ET.parse(ROOT / 'installer/native/app.manifest').getroot().find('{urn:schemas-microsoft-com:asm.v1}assemblyIdentity').get('version') == version
    assert (ROOT / 'VERSION').read_text().strip() == release['version']
    manual_bundle()  # Fails if consolidation would be ambiguous.
    provenance = json.loads((ROOT / 'SOURCE-PROVENANCE.json').read_text(encoding='utf-8'))
    for name, expected in provenance['formResourceSha256'].items():
        assert digest(ROOT / 'source/forms' / (name + '.frx')) == expected, 'Form resource changed: ' + name
        text = (ROOT / 'source/forms' / (name + '.frm')).read_text(encoding='utf-8')
        assert text.startswith('VERSION 5.00\nBegin ')
        assert 'OleObjectBlob' in text and name + '.frx' in text
    callbacks = {n.lower() for code in modules.values() for n in re.findall(
        r'(?im)^\s*(?:(?:Public|Private)\s+)?(?:Sub|Function)\s+(\w+)', code)}
    ribbon = ET.parse(ROOT / 'source/ribbon/customUI.xml')
    for node in ribbon.iter():
        action = node.get('onAction')
        assert not action or action.lower() in callbacks, 'Missing Ribbon callback: ' + str(action)
    ignored = {'.git', '.venv', '__pycache__', 'build', 'out'}
    reviewed = []
    for p in ROOT.rglob('*'):
        rel = p.relative_to(ROOT)
        if not p.is_file() or any(part in ignored for part in rel.parts):
            continue
        assert p.suffix.lower() not in {'.dotm', '.docm', '.docx', '.doc', '.exe', '.zip', '.pfx', '.p12', '.key'}, 'Unexpected private/build artifact: ' + str(rel)
        if p.suffix not in {'.png', '.frx'}:
            text = p.read_text(encoding='utf-8')
            # Literal local profile paths and credential formats, not policy prose.
            assert not re.search(r'[A-Za-z]:[\\/](?:Users|Documents and Settings)[\\/]', text, re.I), 'Local profile path: ' + str(rel)
            assert not re.search(r'-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----|\bgh[pousr]_[A-Za-z0-9]{30,}\b|\bgithub_pat_[A-Za-z0-9_]{30,}\b', text), 'Credential-like content: ' + str(rel)
        reviewed.append(rel.as_posix())
    return {'status': 'PASS', 'vbaModules': len(modules), 'completeForms': 3,
            'reviewedFiles': reviewed, 'sourceFiles': source_manifest(),
            'limitations': 'Allowlisted preparation plus bounded secret/path checks; owner rights/license review remains required.'}


if __name__ == '__main__':
    result = check()
    write_json(ROOT / 'build/repository-check.json', result)
    print('PASS:', len(result['reviewedFiles']), 'files;', result['vbaModules'], 'VBA modules; 3 complete forms.')
