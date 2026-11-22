"""Create the primary no-EXE client package from a previously compiled and verified DOTM."""
import argparse
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED

from project import ROOT, digest, verify_template


def bundle(template: Path, output: Path):
    details = verify_template(template)
    if not details['sourceVerified'] or not details['designerResourcesVerified']:
        raise ValueError('Source or forms do not match the reviewed repository.')
    doc = (ROOT / 'INSTALL_DOTM.md').read_bytes()
    checksums = (digest(template) + '  TorahPublishing.dotm\n').encode('ascii')
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, 'w', ZIP_DEFLATED, compresslevel=9) as zipfile:
        for name, data in sorted([
            ('TorahPublishing.dotm', template.read_bytes()),
            ('INSTALL_DOTM.md', doc),
            ('SHA256SUMS.txt', checksums),
        ]):
            entry = ZipInfo(name, (1980, 1, 1, 0, 0, 0))
            entry.compress_type = ZIP_DEFLATED
            entry.external_attr = 0o100644 << 16
            zipfile.writestr(entry, data, compress_type=ZIP_DEFLATED, compresslevel=9)
    return details['sha256']


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--template', type=Path, default=ROOT / 'out/TorahPublishing.dotm')
    parser.add_argument('--output', type=Path, default=ROOT / 'out/TorahPublishing-Word-Addin.zip')
    args = parser.parse_args()
    print('Verified template SHA-256:', bundle(args.template, args.output))
    print('ZIP:', args.output)
