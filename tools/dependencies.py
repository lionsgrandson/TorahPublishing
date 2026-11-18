"""Fetch hash-pinned, Microsoft-signed .NET reference assemblies into build only."""
from pathlib import Path
import hashlib
import subprocess
import urllib.request
from zipfile import ZipFile
from project import ROOT

URL = 'https://api.nuget.org/v3-flatcontainer/microsoft.netframework.referenceassemblies.net48/1.0.3/microsoft.netframework.referenceassemblies.net48.1.0.3.nupkg'
SHA256 = '8a7e348538e7eb91351696911689f49e3d4f63f8bab517432bbe159b8b1104a2'


def framework_references():
    folder = ROOT / 'build/dependencies'
    folder.mkdir(parents=True, exist_ok=True)
    package = folder / 'net48.nupkg'
    if not package.exists():
        with urllib.request.urlopen(URL, timeout=90) as response:
            package.write_bytes(response.read())
    if hashlib.sha256(package.read_bytes()).hexdigest() != SHA256:
        raise RuntimeError('Reference-assembly package hash mismatch.')
    subprocess.run(['dotnet', 'nuget', 'verify', str(package), '--all'], check=True, capture_output=True)
    refs = folder / 'net48'
    refs.mkdir(exist_ok=True)
    prefix = 'build/.NETFramework/v4.8/'
    with ZipFile(package) as z:
        for name in z.namelist():
            if name.startswith(prefix) and name.endswith('.dll') and '/' not in name[len(prefix):]:
                (refs / Path(name).name).write_bytes(z.read(name))
    if not (refs / 'mscorlib.dll').exists():
        raise RuntimeError('Pinned package lacks expected reference assemblies.')
    return refs
