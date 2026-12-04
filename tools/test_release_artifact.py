"""Exercise the exact release EXE's embedded payload and transaction engine."""
import argparse
import json
from pathlib import Path
import subprocess
import uuid
from build_installer import compile_exe
from project import ROOT, verify_template, write_json

parser = argparse.ArgumentParser()
parser.add_argument('--exe', type=Path, required=True)
parser.add_argument('--template', type=Path, required=True)
parser.add_argument('--previous-template', type=Path)
args = parser.parse_args()
verify_template(args.template)
folder = ROOT / 'build/release-artifact-tests' / uuid.uuid4().hex
folder.mkdir(parents=True)
test = folder / 'ReleaseArtifactTests.exe'
compile_exe([ROOT / 'tests/release_artifact.cs'], test, args.template, main='ReleaseArtifactTests', gui=False)
report = folder / 'results.json'
command = [str(test), str(args.exe.resolve()), str(args.template.resolve()), str(folder / 'fixtures'), str(report)]
if args.previous_template:
    command.append(str(args.previous_template.resolve()))
subprocess.run(command, check=True, timeout=90, capture_output=True)
value = json.loads(report.read_text(encoding='utf-8'))
write_json(ROOT / 'build/release-artifact-results.json', value)
print('PASS:', len(value['results']), 'checks against exact release assembly:', value['releaseExeSha256'])
