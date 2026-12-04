param([Parameter(Mandatory)][string]$SignedFixture, [Parameter(Mandatory)][string]$UnsignedFixture, [Parameter(Mandatory)][string]$SignTool)
$ErrorActionPreference='Stop'
$signature=Get-AuthenticodeSignature -LiteralPath $SignedFixture
if ($signature.Status -ne 'Valid') { throw 'Positive fixture must have an existing trusted signature.' }
$subject=$signature.SignerCertificate.Subject
$pin=[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($signature.SignerCertificate.RawData))
$verify=Join-Path $PSScriptRoot 'Verify-Authenticode.ps1'
$results=[Collections.Generic.List[object]]::new()
function Expect-Rejection([string]$Name, [scriptblock]$Action) {
    $rejected=$false
    try { & $Action | Out-Null } catch { $rejected=$true }
    if (-not $rejected) { throw "Verifier accepted negative case: $Name" }
    $results.Add(@{test=$Name;status='PASS'})
}
& $verify -File $SignedFixture -ExpectedSubject $subject -ExpectedCertificateSha256 $pin -SignTool $SignTool | Out-Null
$results.Add(@{test='Existing trusted SHA256/RFC3161 fixture accepted';status='PASS'})
Expect-Rejection 'Unexpected publisher refused' { & $verify -File $SignedFixture -ExpectedSubject 'CN=Not the fixture publisher' -ExpectedCertificateSha256 $pin -SignTool $SignTool }
Expect-Rejection 'Wrong certificate pin refused' { & $verify -File $SignedFixture -ExpectedSubject $subject -ExpectedCertificateSha256 ('0'*64) -SignTool $SignTool }
Expect-Rejection 'Wrong final artifact hash refused' { & $verify -File $SignedFixture -ExpectedSubject $subject -ExpectedCertificateSha256 $pin -ExpectedFileSha256 ('0'*64) -SignTool $SignTool }
Expect-Rejection 'Unsigned candidate refused' { & $verify -File $UnsignedFixture -ExpectedSubject $subject -ExpectedCertificateSha256 $pin -SignTool $SignTool }
$report=@{results=@($results.ToArray());scope='Tests verifier behavior only. Fixture publisher is not the TorahPublishing signing identity.'}
$report | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $PSScriptRoot '../build/signature-verifier-tests.json') -Encoding utf8
$report | ConvertTo-Json -Depth 5
