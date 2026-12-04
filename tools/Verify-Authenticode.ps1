# Requires PowerShell 7 and Windows SDK SignTool. Never imports a trust root.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$File,
    [Parameter(Mandatory)][string]$ExpectedSubject,
    [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$ExpectedCertificateSha256,
    [Parameter(Mandatory)][string]$SignTool,
    [ValidatePattern('^[0-9a-fA-F]{64}$')][string]$ExpectedFileSha256,
    [string]$Report
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Security.Cryptography.Pkcs
$path = (Resolve-Path -LiteralPath $File).Path
$hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
if ($ExpectedFileSha256 -and $hash -ne $ExpectedFileSha256) { throw 'Final file SHA-256 mismatch.' }
$signature = Get-AuthenticodeSignature -LiteralPath $path
if ($signature.Status -ne 'Valid' -or $signature.SignatureType -ne 'Authenticode' -or -not $signature.TimeStamperCertificate) {
    throw 'Valid embedded Authenticode signature and trusted timestamp required.'
}
if ($signature.SignerCertificate.Subject -cne $ExpectedSubject) { throw 'Unexpected publisher subject.' }
$certificateHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($signature.SignerCertificate.RawData)).ToLowerInvariant()
if ($certificateHash -ne $ExpectedCertificateSha256) { throw 'Publisher certificate SHA-256 pin mismatch.' }

# Read the PE security directory, not arbitrary strings in SignTool's localized output.
$bytes = [IO.File]::ReadAllBytes($path)
$pe = [BitConverter]::ToInt32($bytes, 60)
if ([BitConverter]::ToUInt32($bytes, $pe) -ne 0x4550) { throw 'Invalid PE header.' }
$optional = $pe + 24
$magic = [BitConverter]::ToUInt16($bytes, $optional)
$directories = if ($magic -eq 0x10b) { $optional + 96 } elseif ($magic -eq 0x20b) { $optional + 112 } else { throw 'Unknown PE format.' }
$offset = [BitConverter]::ToUInt32($bytes, $directories + 32)
$size = [BitConverter]::ToUInt32($bytes, $directories + 36)
$length = [BitConverter]::ToUInt32($bytes, $offset)
if ($offset -eq 0 -or $length -lt 8 -or $offset + $size -gt $bytes.Length -or (($length + 7) -band -8) -ne $size) { throw 'Invalid or multiple PE signature records.' }
if ([BitConverter]::ToUInt16($bytes, $offset + 6) -ne 2) { throw 'PKCS#7 signature required.' }
$cms = [Security.Cryptography.Pkcs.SignedCms]::new()
$cms.Decode([byte[]]$bytes[($offset + 8)..($offset + $length - 1)])
if ($cms.SignerInfos.Count -ne 1) { throw 'A single approved signer is required.' }
$signer = $cms.SignerInfos[0]
$sha256Oid = '2.16.840.1.101.3.4.2.1'
if ($signer.DigestAlgorithm.Value -ne $sha256Oid) { throw 'SHA-256 signature digest required.' }
$reader = [System.Formats.Asn1.AsnReader]::new([ReadOnlyMemory[byte]]$cms.ContentInfo.Content, [System.Formats.Asn1.AsnEncodingRules]::BER)
$indirect = $reader.ReadSequence()
$null = $indirect.ReadEncodedValue()
$digestInfo = $indirect.ReadSequence()
if ($digestInfo.ReadSequence().ReadObjectIdentifier() -ne $sha256Oid) { throw 'SHA-256 PE content digest required.' }
if (@($signer.UnsignedAttributes | Where-Object { $_.Oid.Value -eq '1.3.6.1.4.1.311.2.4.1' }).Count) { throw 'Nested signatures require separate review.' }
$timestamp = @($signer.UnsignedAttributes | Where-Object { $_.Oid.Value -eq '1.3.6.1.4.1.311.3.3.1' })
if ($timestamp.Count -ne 1 -or $timestamp[0].Values.Count -ne 1) { throw 'One RFC3161 timestamp required.' }
$token = [Security.Cryptography.Pkcs.SignedCms]::new()
$token.Decode($timestamp[0].Values[0].RawData)
if ($token.SignerInfos.Count -ne 1 -or $token.SignerInfos[0].DigestAlgorithm.Value -ne $sha256Oid) { throw 'SHA-256 timestamp signer required.' }
$tst = [System.Formats.Asn1.AsnReader]::new([ReadOnlyMemory[byte]]$token.ContentInfo.Content, [System.Formats.Asn1.AsnEncodingRules]::BER).ReadSequence()
$null = $tst.ReadInteger(); $null = $tst.ReadObjectIdentifier()
if ($tst.ReadSequence().ReadSequence().ReadObjectIdentifier() -ne $sha256Oid) { throw 'SHA-256 timestamp imprint required.' }

# Windows performs Authenticode integrity, publisher/TSA chain and revocation checks.
$verification = & $SignTool verify /pa /all /v /tw $path 2>&1
if ($LASTEXITCODE -ne 0) { throw ('SignTool verification failed or warned: ' + ($verification -join "`n")) }
if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) { throw 'Artifact changed during verification.' }
$result = [ordered]@{ status='PASS'; sha256=$hash; publisher=$ExpectedSubject; certificateSha256=$certificateHash; timestampSubject=$signature.TimeStamperCertificate.Subject; signatureDigest='SHA256'; timestampDigest='SHA256'; windowsAuthenticodeVerified=$true; vbaSignatureVerified=$false; signToolOutput=($verification -join "`n") }
if ($Report) { $result | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $Report -Encoding utf8 }
$result | ConvertTo-Json -Depth 4
