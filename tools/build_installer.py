"""Deterministic .NET Framework EXE build using the pinned .NET SDK's Roslyn."""
import argparse
from pathlib import Path
import os
import json
import subprocess
import sys
from project import ROOT, digest, verify_template, source_manifest, write_json
from dependencies import framework_references


def compiler():
    sdk = subprocess.check_output(['dotnet', '--version'], cwd=ROOT, text=True).strip()
    rows = subprocess.check_output(['dotnet', '--list-sdks'], text=True).splitlines()
    row = next(r for r in rows if r.startswith(sdk + ' '))
    sdk_root = Path(row.split('[', 1)[1].rstrip(']'))
    csc = sdk_root / sdk / 'Roslyn/bincore/csc.dll'
    base = framework_references()
    return sdk, csc, base


def compile_exe(sources, output, payload, main=None, gui=True):
    sdk, csc, refs = compiler()
    output = Path(output).resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    info = ROOT / 'build/generated' / ('BuildInfo-' + digest(payload) + '.cs')
    info.parent.mkdir(parents=True, exist_ok=True)
    release = json.loads((ROOT / 'RELEASE.json').read_text(encoding='utf-8'))
    version = release['version'] + '.' + str(release['revision'])
    info.write_text('namespace TorahPublishingSetup {static class BuildInfo { public const string Version="' + version + '"; public const string Hash="' + digest(payload) + '";}}\n', encoding='ascii')
    arguments = ['dotnet', str(csc), '/nologo', '/noconfig', '/nostdlib+',
                 '/target:' + ('winexe' if gui else 'exe'), '/platform:anycpu', '/optimize+',
                 '/deterministic+', '/pathmap:' + str(ROOT) + '=/_/TorahPublishing',
                 '/out:' + str(output), '/win32manifest:' + str(ROOT / 'installer/native/app.manifest')]
    for name in ('mscorlib', 'System', 'System.Core', 'System.Drawing', 'System.Windows.Forms', 'System.Web.Extensions'):
        arguments.append('/r:' + str(refs / (name + '.dll')))
    for source, name in ((payload, 'Payload'), (ROOT / 'installer/DISCLAIMER.txt', 'Notice'),
                         (ROOT / 'source/assets/publisher-logo.png', 'PublisherLogo')):
        arguments.append('/resource:' + str(Path(source).resolve()) + ',' + name)
    if main:
        arguments.append('/main:' + main)
    arguments += [str(info)] + [str(Path(s).resolve()) for s in sources]
    subprocess.run(arguments, check=True, cwd=ROOT)
    return {'sdk': sdk, 'sha256': digest(output), 'payloadSha256': digest(payload),
            'compilerSha256': digest(csc),
            'frameworkReferenceHashes': {n.name: digest(n) for n in refs.glob('*.dll') if any('/r:' + str(n) == a for a in arguments)}}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--template', type=Path, default=ROOT / 'out/TorahPublishing.dotm')
    parser.add_argument('--output', type=Path, default=ROOT / 'out/TorahPublishing-Setup.exe')
    args = parser.parse_args()
    verified = verify_template(args.template)
    sources = [ROOT / 'installer/native' / n for n in ('Setup.cs', 'PackageInfo.cs')]
    result = compile_exe(sources, args.output, args.template)
    result.update(templateVerification=verified, sourceFiles=source_manifest(), signed=False)
    write_json(args.output.parent / 'installer-provenance.json', result)
    print(result['sha256'])


if __name__ == '__main__':
    main()
