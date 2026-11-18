# Account setup and release approvals

Preparation files are local. No GitHub repository settings, SignPath account,
secrets, MFA enrollment or production signing policies have been activated.

1. Obtain and retain the copyright owners' approval for public source, the chosen
   license, each contribution, and the logo/form resources. Activate LICENSE only
   after approval. Update publication flags truthfully; keep approval records private.
2. Confirm the repository owner/name. Create the repository with this sanitized
   history. Do not push the parent workspace or its client archives. Protect main
   and release tags against deletion/force pushes; require reviewed workflow changes.
3. Enable/verify GitHub MFA for every maintainer. The current read-only account
   lookup did not expose MFA state, so it is unverified. The account owner must
   complete factor enrollment and retain recovery codes privately.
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
