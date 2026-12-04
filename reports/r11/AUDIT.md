# Revision 11 audit — 4 December 2026

Release: **1.1.0-r11-unsigned-rc**. Native standalone C# EXE, embedded DOTM, MIT
license, existing procedures, 15 VBA components, three forms and all 27 Ribbon
controls are retained. Production acceptance is **BLOCKED**. No signed release,
VBA trust, SmartScreen reputation clearance or universal compatibility is claimed.

## Hebrew Unicode check

Exact source: `NormalToolkit.ApplyCitationStyleToParentheses`, completion message
`Style changes to the ... can be made in the Style section located in the Home Tab.`
with title `Process Completed`. The authoritative source constructs the citation
style as **מראה מקום**, using codepoints 1502, 1512, 1488, 1492, space, 1502, 1511,
1493, 1501. The square-bracket style is **מראה מקום []**. No missing wording was guessed.

The string was already constructed correctly with ChrW; its VBA MsgBox UI path
can convert Unicode through the system ANSI code page. A non-Hebrew locale can
therefore render the Hebrew as question marks. This is the identified conversion
boundary, separate from irreversible question marks already saved in older data.
All active message calls now use a centralized MessageBoxW wrapper, StrPtr and
PtrSafe/LongPtr declarations, with a 32-bit fallback and Win32 owner-window lookup.
[Microsoft's Unicode API](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-messageboxw).

All VBE source imports are ASCII/ChrW and staged as CRLF; raw UTF-8 Hebrew is not
imported into VBE. Ribbon XML remains Unicode XML. Form designer resources are
unchanged and compared byte-for-byte, except existing hash-bounded undefined
padding normalization. C#/JSON/log data uses Unicode/UTF-8; native fixture paths
include Hebrew/spaces. No display-language, system-locale or experimental UTF-8
setting is changed. The host is English/en-US, Windows 11 with 64-bit Word.

The final compiled DOTM's source/resources and exact citation codepoints are
verified. Native compilation passed, and the final packaged DOTM opens in Word
with macros disabled. Actual completion-dialog rendering is **NOT TESTED / INCOMPLETE**
while the normal Word reopen/macro notice awaits human handling. Static Unicode
checks are not substituted for that observation.

A different original heading Undo label already contained question marks in the
authoritative original template. It now accurately says `Apply TorahHeading1` in
English. Damaged comments are retained as historical comments, not guessed translations.

## Functional check

Fixes include mixed-font Latin/complex-script bracket resizing with valid-size
bounds, built-in heading style IDs instead of English localized names, guarded
Ribbon dispatch for missing/template/protected/read-only documents, screen/Undo
bounded cleanup on callback errors, restoring prior highlight/screen settings, and removal of the unnecessary physical right-arrow
SendKeys call. Existing style objects, personal documents and templates are not
silently renamed or replaced. Legacy public procedures remain available.

Completed checks: 15 unit tests; 12 VBE import checks; 9 namespace checks; 11 final
package/tamper checks; native Word compilation; exact final package opening in
Word; offline reference review with no external VBA project references; 5
Authenticode verifier positive/negative checks. The pinned isolated Python
environment passes dependency consistency checks. The unrelated pre-existing
shared Python environment has dependency conflicts and is not the validation
baseline. Hosted GitHub `check` passed for the engineering commit.

Macro runtime/interactive controls, undo/document effects and large-document Word
measurements remain incomplete until the runtime harness completes. All preserved
control definitions are in `unicode-compiled.json`; a preserved definition is not
an executed callback test. Historical parent-workspace scripts are not the current
release suite and were not treated as fresh evidence.

## Installer lifecycle and security check

**50 native fixture checks pass**, including fresh/repeat install, upgrade,
downgrade refusal, edited/unmanaged template preservation, locked files, backup
validation, interrupted-install recovery, uninstall/reinstall, conflicting Word
Startup policy/registry inputs, hidden/visible Word processes, UI acknowledgements,
Hebrew/spaced paths, Internet-zone refusal and safe staging. Disposable fixture
windows can use an isolated desktop without altering personal windows/settings.

**12 checks against the exact release assembly pass**, including exact embedded
DOTM identity, revision consistency and upgrade using the actual r10 template,
with its original bytes retained in backup. This tests the final compiled engine
in disposable paths; it is not a real recipient installation into Word Startup.

The installer remains asInvoker and reads Office registration without starting
Word. No registry writes, policy changes, exclusions, auto-unblocking, process
injection, executable packing or obfuscation were introduced. Explicit website
buttons are the identified intentional network/browser actions. The build downloads
only a hash-pinned, NuGet-signature-verified Microsoft reference assembly package;
end users receive no build dependencies.

Hardening: reject redirected file/directory paths; use exclusive unique atomic
manifest staging; preserve unrecognized staged templates; do not overwrite a
removal program before a successful install; reject Internet-marked containing
EXEs before extraction can discard their provenance; remove unused appended-payload
installer support. Actual exact-EXE resource builds remain supported.

An isolated empty-desktop test reproduced a stale native last-error defect in
EnumWindows handling. The implementation now clears native last-error and handles
an empty successful enumeration without reusing snapshot's ERROR_NO_MORE_FILES.
Visible Word windows still block and target-file locks remain mandatory.

The fixed-input EXE rebuild is byte-identical with the same output basename.
Word VBA compilation is **not** claimed bit-reproducible across machines.

## Antivirus check

Final EXE SHA-256:
`a99e1cd6f6ecdc84739f3a4b746fd1cdfeb9bb21417b0e568f78b59f807b1eab`.

Final DOTM SHA-256:
`741ad0a9a31edec86896cb3832fb55a2d75e29bc66040f78458a6ef0cda26c85`.

Microsoft Defender engine **1.1.26100.4**, product **4.18.26100.4**, definitions
**1.463.599.0** (4 December 2026, 06:33:05 Jerusalem time): both exact artifacts
returned scan exit 0 and **found no threats**; hashes were unchanged. Real-time
protection remained enabled. Defender was the only registered antivirus product.

Separate historical evidence records seven vendors' r5 detections and Defender's
30 November Trojan:Win32/Yomal!rfn event against an obsolete generated EXE. Those
verdicts are **UNRESOLVED**, not cleared by the r11 result. Definition dates/hashes
unavailable in historical events are labeled unknown. See `antivirus.json` and
`VENDOR_REVIEW_DRAFT.md`. No blocked legacy executable was run/restored/unblocked.

Stock oletools still flags source/P-code differences on the freshly compiled
DOTM, plus expected ChrW, DLL declaration, filesystem and website constructs.
The historical decoder issue is documented, but no upstream fix or full P-code
semantic equivalence is asserted. The warning is retained in `macro-analysis.json`.
No analyzer was patched to hide it. SmartScreen unknown-publisher reputation is a
separate warning from confirmed antivirus detection.

SHA-256 existing-result lookups for the final files returned HTTP 401 because
VirusTotal API authentication is unavailable. No multi-engine clearance is claimed,
and no unpublished artifact or customer material was uploaded anywhere.

## Signing and open-source eligibility check

See [verified comparison](../../SIGNING_OPTIONS.md). SignPath rejection is recorded;
Foundation-specific gates are no longer imposed on commercial OV, Certum or Azure.
All profiles remain disabled, with unknown publisher/certificate fields. No signing
identity, acceptance, MFA enrollment or approval was fabricated. Owner MIT source
publication approval remains intact. No purchase or vendor submission occurred.

Certum's OSS set is listed at €69, not free; individual/public-project verification
and Israeli issuance/delivery confirmation remain required. Azure lists Israeli
organizations but only US/Canadian individuals for Public Trust; Basic is
$9.99/month. Sole-proprietor classification is unconfirmed. Store MSIX signing is
an optional package route requiring feasibility/certification work, and does not
supply a certificate for this standalone EXE or the VBA project.

No free publicly trusted standalone EXE route is confirmed available to this
project. No accepted supported hosted Word compiler or independent VBA signing
verification route is configured. The local Word build is disclosed honestly.

Production requires an approved legal publisher/certificate and provider build
route, protected signing environment, manual production approval, separate VBA
signing/verification, SHA-256/RFC3161 EXE signing, Windows Authenticode validation
and exact signed-artifact/runtime/recipient acceptance. The provider-selectable
workflow fails closed before signing and has no publishing permission.

## Compatibility check

`COMPATIBILITY.csv` enumerates 288 combinations. Only the available Windows 11 /
Microsoft 365 desktop Word 64-bit / English display / en-US locale / current
non-elevated token / local-files combination has partial compile/package/fixture
evidence. Macro UI execution is incomplete. Windows 10, perpetual Word 2024/LTSC
2024, 32-bit Office, Hebrew display/system locale, separate standard accounts,
real browser/MOTW distribution and extraction variants are **NOT TESTED**.
No inference of universal compatibility or supported lifecycle is made.

## Delivery and remaining blockers

The local `release/1.1.0-r11-unsigned-rc` directory contains the EXE, DOTM,
SHA256SUMS.txt, provenance, functional/Unicode/antivirus/compatibility/signing
reports, changelog, installation guidance and vendor-review draft. Generated
binaries stay out of Git. Source changes are in a protected-main pull request;
only passing reviewed changes may merge. No website or signed production release
has been published.

Remaining blockers: actual macro/UI runtime and recipient matrix acceptance,
independent review of the analyzer/historical antivirus warnings, real signing
identity/provider approval, independent VBA signature verification and final
signed-artifact acceptance. A source build and one clean scanner result alone do
not satisfy these production requirements.

## Source secret-scan check

GitGuardian's first evidence-commit scan flagged three copies of the same value
under the tools/Verify-Authenticode.ps1 source-manifest key. Local SHA-256 recomputation
confirmed that each value is exactly that public script's file checksum, not a
credential or signing key. The report now represents manifest entries as explicit
path/sha256 fields. No scanner exclusion, credential fabrication or security-gate
bypass is used. A clean replacement pull request is scanned again; the earlier
PR/commits remain preserved for traceability. This finding is separate from the
unresolved antivirus/macro-analysis warnings described above.
