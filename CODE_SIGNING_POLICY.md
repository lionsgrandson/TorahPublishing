# Code signing policy

Status: preparation only. No SignPath Foundation acceptance, account configuration
or production signature is claimed by this repository.

Proposed roles, pending account-owner confirmation:

- Author and reviewer: Moshe Schwartzberg (`lionsgrandson`).
- Release approver: Moshe Schwartzberg; additional maintainers must be explicitly assigned.
- Client/copyright owner: approves initial public source and licensing; does not
  automatically approve later code changes or release signatures.

Every production signing request requires manual approval in SignPath. The token
used by CI must only submit requests, never approve them. Maintainers must use
MFA for repository and signing access. Do not put keys, tokens or recovery codes
in the repository. Store the submitter token in the protected signing environment.

Protect main and release tags, review changes to source and workflows, and run
source/resource verification and lifecycle checks before requesting signatures.
Untrusted pull requests must never receive signing secrets or run on a personal
build machine. All jobs leading to an OSS GitHub signing request must use
GitHub-hosted runners under SignPath's published policy.

Sign the final VBA template first when the accepted program supports it, verify
its source/resources and macro signature, embed its new hash into the installer,
then sign and verify the EXE. A package/EXE signature is not a VBA signature.
Retain the exact source commit, input hashes, compiler/reference hashes, signing
request IDs and test evidence for each release.

Once acceptance is confirmed, add the required attribution to this page and the
download/release page: Free code signing provided by [SignPath.io](https://signpath.io/),
certificate by [SignPath Foundation](https://signpath.org/). Until then, display it
only as a proposed acknowledgement, not a statement that signing is provided.

See [Privacy](PRIVACY.md), [SignPath conditions](https://signpath.org/terms), and
[GitHub origin requirements](https://docs.signpath.io/trusted-build-systems/github).
