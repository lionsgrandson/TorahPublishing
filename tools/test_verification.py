"""Exercise verification with actual Office artifacts, including tampered copies."""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED
import io
import olefile
from project import ROOT, verify_template, finalize_template, digest, write_json

parser = argparse.ArgumentParser()
parser.add_argument('--template', required=True, type=Path)
args = parser.parse_args()
checks = {}
checks['source_and_designers_match'] = verify_template(args.template)['sourceVerified']
with TemporaryDirectory(prefix='verify-', dir=ROOT / 'build') as temporary:
    folder = Path(temporary)
    with ZipFile(args.template) as z:
        original = {n: z.read(n) for n in z.namelist()}
    def package(name, replacements, compress_ribbon=False):
        path = folder / name
        with ZipFile(path, 'w', ZIP_DEFLATED) as z:
            for n, content in (original | replacements).items():
                z.writestr(n, content, compress_type=ZIP_STORED if n.startswith('customUI/') and not compress_ribbon else ZIP_DEFLATED)
        return path
    def refused(path):
        try:
            verify_template(path)
            return False
        except ValueError:
            return True
    external = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="bad" Type="test" Target="https://example.invalid/" TargetMode="External"/></Relationships>'
    checks['external_link_refused'] = refused(package('external.dotm', {'word/_rels/review.xml.rels': external}))
    checks['changed_ribbon_refused'] = refused(package('changed-ribbon.dotm', {
        'customUI/customUI.xml': original['customUI/customUI.xml'].replace(b'TorahPublishing.com', b'Changed title')}))
    checks['deflated_ribbon_resources_refused'] = refused(package('deflated-ribbon.dotm', {}, compress_ribbon=True))
    import xml.etree.ElementTree as ET
    checks['prefixed_ribbon_image_relationships_refused'] = refused(package('prefixed-ribbon.dotm', {
        'customUI/_rels/customUI.xml.rels': ET.tostring(ET.fromstring(original['customUI/_rels/customUI.xml.rels']))}))
    binary = io.BytesIO(original['word/vbaProject.bin'])
    with olefile.OleFileIO(binary, write_mode=True) as ole:
        stream = ole.openstream(['frmFileOrder', 'f']).read()
        ole.write_stream(['frmFileOrder', 'f'], stream[:-1] + bytes([stream[-1] ^ 1]))
    checks['changed_designer_refused'] = refused(package('changed-form.dotm', {'word/vbaProject.bin': binary.getvalue()}))
    padding_binary = io.BytesIO(original['word/vbaProject.bin'])
    with olefile.OleFileIO(padding_binary, write_mode=True) as ole:
        stream = bytearray(ole.openstream(['frmFileOrder', 'f']).read())
        stream[86] ^= 1
        ole.write_stream(['frmFileOrder', 'f'], bytes(stream))
    checks['reviewed_alignment_padding_accepted'] = verify_template(package(
        'padding-only.dotm', {'word/vbaProject.bin': padding_binary.getvalue()}))['designerResourcesVerified']
    first, second = folder / 'first.dotm', folder / 'second.dotm'
    finalize_template(args.template, first)
    finalize_template(args.template, second)
    checks['deterministic_ooxml_assembly'] = digest(first) == digest(second)
    with ZipFile(first) as z:
        checks['personal_document_properties_omitted'] = not any(n.startswith('docProps/') for n in z.namelist())
        checks['ribbon_images_use_word_compatible_default_namespace'] = b'<Relationships xmlns=' in z.read('customUI/_rels/customUI.xml.rels')
        checks['ribbon_resources_stored_without_compression'] = all(z.getinfo(n).compress_type == ZIP_STORED for n in z.namelist() if n.startswith('customUI/'))
assert all(checks.values()), checks
write_json(ROOT / 'build/verification-test-results.json', {'status': 'PASS', 'checks': checks})
print('PASS:', len(checks), 'real-artifact source/resource/packaging checks.')
