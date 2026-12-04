[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('commercial-ov','certum-oss','azure-artifact-signing')][string]$Provider,
    [Parameter(Mandatory)][string]$File,
    [Parameter(Mandatory)][string]$SignTool,
    [Parameter(Mandatory)][string]$TimestampUrl,
    [ValidatePattern('^[0-9a-fA-F]{40}$')][string]$CertificateThumbprint,
    [string]$Dlib,
    [string]$Metadata,
    [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$ExpectedUnsignedSha256
)
$ErrorActionPreference='Stop'
python "$PSScriptRoot/release_gate.py" --provider $Provider
if ($LASTEXITCODE -ne 0) { throw 'Production signing gates are not satisfied.' }
$path=(Resolve-Path -LiteralPath $File).Path
if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $ExpectedUnsignedSha256) { throw 'Unsigned artifact differs from approved input.' }
if ((Get-AuthenticodeSignature -LiteralPath $path).Status -ne 'NotSigned') { throw 'Refusing to overwrite an existing signature.' }
$arguments=@('sign','/fd','SHA256','/td','SHA256','/tr',$TimestampUrl)
if ($Provider -eq 'azure-artifact-signing') {
    if (-not $Dlib -or -not $Metadata) { throw 'Explicit reviewed Azure dlib and account metadata required.' }
    $arguments+=@('/dlib',(Resolve-Path -LiteralPath $Dlib).Path,'/dmdf',(Resolve-Path -LiteralPath $Metadata).Path)
} else {
    if (-not $CertificateThumbprint) { throw 'Explicit hardware-backed certificate store thumbprint required.' }
    $arguments+=@('/sha1',$CertificateThumbprint,'/s','My')
}
& $SignTool @arguments $path
if ($LASTEXITCODE -ne 0) { throw 'SignTool signing failed or warned.' }
$policy=Get-Content -LiteralPath "$PSScriptRoot/../signing/providers.json" -Raw | ConvertFrom-Json
$profile=$policy.providers.$Provider
& "$PSScriptRoot/Verify-Authenticode.ps1" -File $path -SignTool $SignTool -ExpectedSubject $profile.expectedSubject -ExpectedCertificateSha256 $profile.expectedCertificateSha256 -Report "$path.signature.json"
