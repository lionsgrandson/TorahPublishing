"""Prove EXE reproducibility for one fixed, source-verified template input."""
import argparse
from pathlib import Path
from build_installer import compile_exe
from project import ROOT, verify_template, write_json

parser = argparse.ArgumentParser()
parser.add_argument('--template', required=True, type=Path)
parser.add_argument('--output-name', default='TorahPublishing-Setup.exe')
args = parser.parse_args()
verification = verify_template(args.template)
sources = [ROOT / 'installer/native' / n for n in ('Setup.cs', 'PackageInfo.cs')]
if Path(args.output_name).name != args.output_name:
    parser.error('--output-name must be a basename')
results = [compile_exe(sources, ROOT / 'build/reproducibility' / label / args.output_name, args.template)
           for label in ('first', 'second')]
assert results[0]['sha256'] == results[1]['sha256'], 'Compiler output is not reproducible.'
report = {'status': 'PASS', 'sameExeSha256': results[0]['sha256'],
          'templateVerification': verification, 'builds': results,
          'scope': 'Two deterministic installer compilations of a fixed template, not a bit-reproducible Word compilation.'}
write_json(ROOT / 'build/reproducibility-results.json', report)
print('PASS: identical EXE bytes for fixed template input:', report['sameExeSha256'])
