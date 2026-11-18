"""Assemble the Ribbon and verify every VBA source module and form resource."""
import argparse
from pathlib import Path
from project import ROOT, finalize_template, write_json, source_manifest

parser = argparse.ArgumentParser()
parser.add_argument('--input', type=Path, default=ROOT / 'build/WordSourceWorking.dotm')
parser.add_argument('--output', type=Path, default=ROOT / 'out/TorahPublishing.dotm')
args = parser.parse_args()
result = finalize_template(args.input, args.output)
result.update(sourceFiles=source_manifest(), nativeCompileEvidenceRequired=True,
              bitReproducibleWordVba=False,
              limitations='Word regenerates VBA caches and identifiers. Source/resource equivalence is verified; '
                          'bit-for-bit reproducibility of the Word compiler is not claimed.')
write_json(args.output.parent / 'template-provenance.json', result)
print(result['sha256'], result['buildMode'])
