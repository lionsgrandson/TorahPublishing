# Release and signing setup

Source publication under MIT was authorized on 30 November 2026. No signing service
acceptance, certificate, production token or signed release is claimed.

SignPath confirmed on 18 November that Foundation does not include VBA signing;
its Advanced offering is required for DOTM signing. Locally compiled VBA does not
qualify as a trusted hosted build. The Foundation installer application must disclose
these facts. Production signing remains blocked. Do not enable the prepared dual
VBA/EXE workflow as though both were free or the hosted compiler were accepted.

The following historical setup plan identifies the remaining technical controls;
its earlier client-approval prerequisite is satisfied by the current authorization.


**Current client distribution choice:** a verified standalone `TorahPublishing.dotm` in `TorahPublishing-Word-Addin.zip`, not an executable installer. Follow [INSTALL_DOTM.md](INSTALL_DOTM.md) and [BUILDING.md](BUILDING.md). Build and verify the exact compiled template, run the namespace regression test, publish its checksum independently, and pass a fresh Windows Word recipient test before distributing. No signing account or GitHub automation is required for this manual path, but Office macro trust / organizational policies still apply.

The remaining signing discussion below is optional future work, not a prerequisite to the manual distribution.

The sanitized repository is public under MIT. Main requires the hosted `check`
status, blocks force pushes/deletion, and applies protection to administrators.
The signpath-production environment requires review by lionsgrandson and permits
protected branches only. Actions have no signing secret. The hosted Word builder
remains unavailable, so SIGNPATH_HOSTED_VBA_READY is false and signing cannot run.
No SignPath account/MFA, acceptance or production signing request is claimed.

1. Retain the copyright owners' approval (publication authorized on 30 November 2026); review any new assets before publishing. Previously required: obtain approval for public source, the chosen
   license, each contribution, and the logo/form resources. Activate LICENSE only
   after approval. Update publication flags truthfully; keep approval records private.
2. The repository is `lionsgrandson/TorahPublishing`, containing this sanitized
   history. Do not push the parent workspace or its client archives. Protect main
   and release tags against deletion/force pushes; require reviewed workflow changes.
3. GitHub MFA for the current maintainer, lionsgrandson, was verified as enabled
   in the account security page using the Moshe Chrome profile on 18 November
   2026. Verify MFA for any additional maintainers before granting release access.
   Account owners retain recovery codes privately; none were accessed here.
4. Resolve the hosted Word build constraint with SignPath, then submit the actual
   public repository, release/download information and honest reputation evidence.
   Membership and inclusion of VBA macro signing in the free program are unconfirmed.
5. After acceptance, enable SignPath MFA, add the GitHub trusted build system,
   link the project, and restrict source refs/workflows and artifact metadata.
   Confirm the XML configurations in this directory with the service.
6. Create `release-vba` and `release-exe` signing policies with **manual approval**.
   Give CI a submitter role only. Assign approvers separately in the service.
   Do not give an approval credential to Actions.
7. Create the `signpath-production` GitHub environment with the agreed human release
   reviewer and main-only deployment policy. Add secret SIGNPATH_SUBMITTER_TOKEN and
   variables SIGNPATH_ORGANIZATION_ID and SIGNPATH_PROJECT_SLUG. Tokens must be
   created/stored through the owners' accounts, never committed or put in local docs.
   Set repository variable SIGNPATH_ENVIRONMENT_PROTECTION_VERIFIED only after
   actual required-reviewer protection is available and verified. That required-reviewer protection was enabled and verified after public publication; the variable is now true.
8. Replace the deliberate hosted-builder stop only after a qualifying implementation
   is reviewed. Set SIGNPATH_HOSTED_VBA_READY only then, and record the acceptance
   in PUBLICATION_APPROVAL.json. Every job leading to OSS signing must be hosted by GitHub.
9. Build/verify source, compile VBA, sign/verify VBA, compile the EXE embedding that
   signed template, sign/verify the EXE, and test the exact signed bytes independently.
   Record source commit, compiler/dependency hashes, requests, signatures and test results.
10. Publication is a later owner-approved action. This workflow has no release/write
    permission and does not publish artifacts to the website or GitHub Releases.

The existing installer notice and UI explicitly describe an unsigned package.
Before distributing a signed version, update that wording to verified signing
status and retest. Do not claim signatures or Office trust before verification.

See [SignPath GitHub checks](https://docs.signpath.io/trusted-build-systems/github),
[artifact configuration](https://docs.signpath.io/artifact-configuration/reference),
and [program terms](https://signpath.org/terms).
