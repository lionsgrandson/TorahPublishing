# Code signing policy

Production signing is provider-independent and currently blocked. The owner
reports that SignPath Foundation rejected the application for insufficient public
reputation; no acceptance, certificate, service account or signature is claimed.
The MIT publication authorization remains recorded in PUBLICATION_APPROVAL.json.

Author/reviewer: Moshe Schwartzberg (lionsgrandson). Release/signing approver:
Moshe Schwartzberg; additional people must be explicitly assigned. Publisher:
M.M. Publishing, which approved source publication and licensing. That permission
does not establish a signing identity or approve every future production release.

All providers require protected source/release access, MFA, manual release
approval, verified rights/licensing, honest build provenance, and exact-artifact
acceptance evidence. Keep keys, tokens and recovery material outside Git. Store
credentials only in a reviewed protected signing environment, with minimal roles.
Untrusted PRs receive no signing secrets and run on no personal signing machine.

Provider-specific configurations are in signing/providers.json. Every profile
starts disabled with unknown publisher/certificate fields. Production gates are
separate from diagnostic builds. Only Foundation additionally requires SignPath
acceptance, SignPath MFA and an accepted hosted source-to-VBA pipeline; those
requirements are not imposed on independent commercial providers. The old
signpath-production environment record does not verify signing-production.

Use a hardware/cloud-backed key. Sign final EXEs with SHA-256 and RFC3161 SHA-256
timestamping. Verify with tools/Verify-Authenticode.ps1 and Windows SDK SignTool:
exact approved publisher, SHA-256 certificate pin, embedded signature/content
digests, trusted signer and timestamp chains, revocation status, timestamp digest,
and final file hash. Treat tool warnings as failures. No trust root is installed.
Azure's short-lived certificate pin must be approved for each signing identity
rotation; never replace the pin with an arbitrary subject substring.

VBA and EXE signatures are independent. Build and verify the source DOTM, sign its
VBA project using a supported provider/tool, independently verify that signature
in Word and retain evidence, then embed the exact signed DOTM, build/sign the EXE,
verify both hashes/signatures and repeat final lifecycle/Word/antivirus acceptance.
Do not finalize/rewrite a template after signing. The repository does not yet have
a validated automated VBA signature verifier; production remains blocked until
that independent verification route exists. Foundation does not cover VBA signing.

Unsigned candidates must visibly identify themselves as diagnostic release
candidates. A clean antivirus result is not Authenticode trust, VBA trust or
SmartScreen reputation. Never disable Office/Windows/antivirus protections, remove
download-zone streams automatically, or misrepresent local build provenance.

Retain source commit, reviewed approvals, compiler/dependency hashes, artifact
hashes, provider request IDs, certificate identities, signature reports and actual
acceptance results. This workflow grants no website or GitHub release publishing
permission. See [verified options](SIGNING_OPTIONS.md), [release procedure](RELEASING.md)
and [privacy](PRIVACY.md).

If Foundation acceptance is granted in the future, add its required attribution
accurately at that time; it is not currently this project's signing provider.
