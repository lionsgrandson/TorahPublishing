"""Collect bounded r11 evidence without turning unexecuted tests into passes."""
from pathlib import Path
import csv
import itertools
import json
import shutil
import subprocess
import sys
from project import ROOT, digest, source_manifest, verify_template, write_json

folder = ROOT / 'reports/r11'
folder.mkdir(parents=True, exist_ok=True)
artifacts = ROOT / 'out/r11'
exe = artifacts / 'TorahPublishing-Word-Add-in-Setup-UNSIGNED-RC.exe'
template = artifacts / 'TorahPublishing.dotm'
revision = json.loads((ROOT / 'RELEASE.json').read_text(encoding='utf-8'))
commit = subprocess.check_output(['git', 'rev-parse', 'HEAD'], cwd=ROOT, text=True).strip()


def clean(value):
    if isinstance(value, dict):
        return {k: ([dict(path=path, sha256=sha) for path, sha in v.items()]
                    if k == 'sourceFiles' and isinstance(v, dict) else clean(v)) for k, v in value.items()}
    if isinstance(value, list): return [clean(v) for v in value]
    if isinstance(value, str):
        for path in (str(ROOT), ROOT.as_posix()): value=value.replace(path, '[workspace]')
    return value


reports = {
    'unit-tests.json': 'unit-test-results.json',
    'native-tests.json': 'native-test-results.json',
    'release-artifact-tests.json': 'release-artifact-results.json',
    'unicode-compiled.json': 'compiled-unicode-results.json',
    'word-package-open.json': 'final-word-open.json',
    'native-compile.json': 'native-compile-evidence-r11.json',
    'import-staging.json': 'import-staging-test-results.json',
    'markup-namespaces.json': 'markup-namespace-test-results.json',
    'package-verification.json': 'verification-test-results.json',
    'reproducibility.json': 'reproducibility-results.json',
    'signature-verifier-tests.json': 'signature-verifier-tests.json',
    'macro-analysis.json': 'final-macro-analysis-r11.json',
    'vba-references.json': 'vba-reference-review.json',
    'exe-manifest.json': 'exe-manifest-results.json',
    'hash-lookups.json': 'hash-reputation-lookups.json',
    'environment.json': 'environment-r11.json',
    'office-bitness.json': 'office-bitness-r11.json'
}
for target, source in reports.items():
    write_json(folder / target, clean(json.loads((ROOT / 'build' / source).read_text(encoding='utf-8-sig'))))

scans = [json.loads((ROOT / 'build' / name).read_text(encoding='utf-8-sig')) for name in ('defender-exe-r11.json','defender-dotm-r11.json')]
for path, scan in zip((exe,template), scans):
    assert scan['ExitCode']==0 and scan['Sha256'].lower()==digest(path) and scan['Unchanged']
write_json(folder / 'antivirus.json', clean(dict(scanner='Microsoft Defender',
    definitions=json.loads((ROOT / 'build/defender-status-r11.json').read_text(encoding='utf-8-sig')),
    exactArtifactScans=scans,externalUploads=False,multiEngineStatus='NOT TESTED; existing-result API requires authentication (HTTP 401).',
    historicalDetection=dict(name='Trojan:Win32/Yomal!rfn',threatId=2147927549,date='2026-11-30',
        artifact='obsolete out/TorahPublishing-Setup.exe',sha256='UNKNOWN at detection time',definitionVersion='UNKNOWN at detection time',status='UNRESOLVED; not attributed to r11'))))

runtime_path = ROOT / 'build/word-runtime-nonmodal.json'
runtime = json.loads(runtime_path.read_text(encoding='utf-8')) if runtime_path.exists() else {}
complete = runtime.get('templateSha256') == digest(template) and bool(runtime.get('results')) and runtime['results'][-1].get('test')=='Source template bytes unchanged by runtime tests' and all(r['status']=='PASS' for r in runtime['results']) and not runtime.get('error')
write_json(folder/'word-runtime.json',clean(runtime if complete else dict(status='NOT TESTED / INCOMPLETE',reason='Runtime harness is awaiting human handling of the normal Word reopen/macro notice. Prior harness-context attempts did not complete; no runtime success is inferred.',templateSha256=digest(template),priorAttemptArtifactSha256=runtime.get('templateSha256'),priorAttemptChecks=runtime.get('results',[]))))

write_json(folder/'signing-status.json',dict(release=revision['release'],exeSha256=digest(exe),templateSha256=digest(template),authenticode='NOT SIGNED: Windows SDK SignTool reported No signature found',vbaSignature='NOT SIGNED; no signing operation performed',publisherCertificate=None,productionApproved=False,providerAccepted=False,verifierTests=5,verifierTestScope='Separate existing Python Software Foundation binary; not TorahPublishing trust',remaining=['Approved signing identity/certificate and provider build route','Independent VBA signature/verification route','Exact signed-artifact Word and recipient acceptance','Required production and environment approvals']))

headers=['windows','word','officeBits','displayLanguage','systemLocale','account','delivery','status','actualEvidence']
with (folder/'COMPATIBILITY.csv').open('w',encoding='utf-8',newline='') as output:
    writer=csv.writer(output);writer.writerow(headers)
    for row in itertools.product(('Windows 10','Windows 11'),('Microsoft 365 desktop','Word 2024','Office LTSC 2024'),(32,64),('English','Hebrew'),('en-US','he-IL'),('current non-elevated token','separate standard account'),('local files','browser EXE download','ZIP extraction')):
        partial=row==('Windows 11','Microsoft 365 desktop',64,'English','en-US','current non-elevated token','local files')
        writer.writerow((*row,'PARTIAL' if partial else 'NOT TESTED','Native compile, exact DOTM open with macros disabled, fixture installer lifecycle'+('; macro runtime completed' if complete else '; macro runtime incomplete') if partial else 'No matching environment/runtime evidence'))

provenance=dict(release=revision,sourceCommit=commit,workingTreeStatus=subprocess.check_output(['git','status','--porcelain'],cwd=ROOT,text=True).splitlines(),sourceFiles=source_manifest(),sourceVerification=verify_template(template),
    exeSha256=digest(exe),templateSha256=digest(template),
    installerBuild=json.loads((artifacts/'installer-provenance.json').read_text(encoding='utf-8')),
    templateBuild=json.loads((artifacts/'template-provenance.json').read_text(encoding='utf-8')),
    reproducibleScope='Fixed-input EXE rebuilt twice with identical output basename and bytes. Word VBA bit reproducibility is not claimed.',
    limitations=['Local licensed Word compilation is not an approved hosted build.','Commit identifies reviewed source; report-only follow-up commits may occur without changing artifact bytes.'])
write_json(folder/'build-provenance.json',clean(provenance))
def result_count(name):
    value=json.loads((folder/name).read_text(encoding='utf-8'))
    items=value.get('results', value.get('checks'))
    passed=all(items.values()) if isinstance(items,dict) else all(row.get('status')=='PASS' for row in items)
    return dict(status='PASS' if passed else 'FAIL',count=len(items))

dependency=subprocess.run([sys.executable,'-m','pip','check'],capture_output=True,encoding='utf-8')
checks=dict(unitTests=json.loads((folder/'unit-tests.json').read_text(encoding='utf-8')),
    isolatedDependencyCheck=dict(status='PASS' if dependency.returncode==0 else 'FAIL',command='python -m pip check',requirements='Hash-pinned isolated build environment',output=dependency.stdout),
    hostPythonDependencyCheck=dict(status='NOT USED',scope='Pre-existing shared Python conflicts were observed; project validation uses the isolated pinned environment'),
    nativeFixtures=result_count('native-tests.json'),exactReleaseAssembly=result_count('release-artifact-tests.json'),importChecks=result_count('import-staging.json'),namespaceChecks=result_count('markup-namespaces.json'),packageChecks=result_count('package-verification.json'),signatureVerifierChecks=result_count('signature-verifier-tests.json'),runtimeStatus='PASS' if complete else 'NOT TESTED / INCOMPLETE',productionAcceptance='BLOCKED')
write_json(folder/'functional-tests.json',checks)

# Artifact delivery is local, with hashes and reports. Never publish or sign here.
delivery=ROOT.parent.parent/'release'/revision['release']
delivery.mkdir(parents=True,exist_ok=True)
for path in (exe,template): shutil.copyfile(path,delivery/path.name)
for path in folder.iterdir():
    if path.is_file():shutil.copyfile(path,delivery/path.name)
for name in ('CHANGELOG.md','INSTALLATION.md','SIGNING_OPTIONS.md','CODE_SIGNING_POLICY.md'):
    shutil.copyfile(ROOT/name,delivery/name)
for location in (artifacts,delivery):
    files=sorted(p for p in location.iterdir() if p.is_file() and p.name!='SHA256SUMS.txt')
    (location/'SHA256SUMS.txt').write_text(''.join(digest(p)+'  '+p.name+'\n' for p in files),encoding='ascii')
print('Release:',revision['release'],'EXE:',digest(exe),'DOTM:',digest(template),'runtime:',checks['runtimeStatus'])
print('Delivery:',delivery)
