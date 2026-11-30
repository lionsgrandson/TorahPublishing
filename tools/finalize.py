"""Assemble the Ribbon and verify every VBA source module and form resource."""
import argparse
import json
from pathlib import Path
from project import ROOT, finalize_template, write_json, source_manifest, digest

parser = argparse.ArgumentParser()
parser.add_argument('--input', type=Path, default=ROOT / 'build/WordSourceWorking.dotm')
parser.add_argument('--output', type=Path, default=ROOT / 'out/TorahPublishing.dotm')
parser.add_argument('--compile-evidence', type=Path, default=ROOT / 'build/native-compile-evidence.json')
args = parser.parse_args()
result = finalize_template(args.input, args.output)
evidence_path = args.compile_evidence
if evidence_path.exists():
    evidence = json.loads(evidence_path.read_text(encoding='utf-8'))
    if evidence.get('nativeCompileVerified') is True and evidence.get('workingTemplateSha256') == digest(args.input):
        result['nativeCompileObservation'] = evidence
        result['nativeCompileEvidenceRequired'] = False
    else:
        result['nativeCompileEvidenceRequired'] = True
else:
    result['nativeCompileEvidenceRequired'] = True
result.update(sourceFiles=source_manifest(),
              bitReproducibleWordVba=False,
              limitations='Word regenerates VBA caches and identifiers. Source/resource equivalence is verified; '
                          'bit-for-bit reproducibility of the Word compiler is not claimed.')
write_json(args.output.parent / 'template-provenance.json', result)
print(result['sha256'], result['buildMode'])
