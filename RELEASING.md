# Release and signing setup

Source publication under MIT was authorized on 30 November 2026. The current request
is a tested standalone Windows installer. The manual DOTM ZIP remains an alternative;
see INSTALLATION.md and INSTALL_DOTM.md. The website download has not been updated.
No certificate or signed release is claimed.

## Current repository controls

Main requires the hosted `check` status, blocks force pushes/deletion, and applies
protection to administrators. The signpath-production environment requires review
by lionsgrandson and permits protected branches only. GitHub MFA was verified for
this maintainer on 18 November. Actions use read-only permissions and pinned approved
actions. No signing secrets have been installed.

SIGNPATH_ENVIRONMENT_PROTECTION_VERIFIED is true after verifying those controls.
SIGNPATH_HOSTED_VBA_READY is false, so the prepared signing workflow cannot run.
No SignPath acceptance, account MFA, production token or signing request is claimed.

## Foundation application

The full source and bundled resources are published under MIT with the publisher's
authorization. Retain that authorization privately and review new contributions
and assets before publishing. Do not publish the parent workspace or client files.

SignPath confirmed on 18 November that Foundation covers Windows EXE signing but
not Word VBA signing; VBA requires their Advanced offering. Locally compiled VBA
does not meet their hosted-build rule. The prepared Foundation application is for
EXE review only and discloses this unresolved dependency. Consent to the required
Code of Conduct and personal-data processing must precede submission. Marketing
is optional and stays unchecked. No free VBA coverage or accepted builder is claimed.

The proposed installer artifact configuration matches AssemblyProduct
TorahPublishingTools. Confirm the project name, artifact configuration and pipeline
with SignPath before enabling any requests.

## Remaining release steps

1. Obtain Foundation eligibility/build guidance and acceptance. A local template
   source check is not an accepted hosted compilation pipeline.
2. After acceptance, configure SignPath MFA and trusted GitHub build provenance.
   Assign submitter-only CI credentials; each signature needs manual approval.
3. Implement and review a permitted hosted Word build. Set the hosted-builder gate
   true only after it exists and SignPath accepts it.
4. The prepared dual VBA/EXE workflow is a design for a service tier that supports
   VBA. Do not enable it as though that tier were the free Foundation program.
5. If VBA signing is obtained separately, sign/verify the final template first,
   embed its exact bytes/hash, then sign/verify the EXE. An EXE signature does not
   separately sign or authorize VBA macros.
6. Retain the source commit, compiler and artifact hashes, signature/request evidence
   and exact-artifact tests. Test on the recipient's Word/version before calling
   recipient deployment complete. Publish only verified signing claims.

The workflow has no automatic website/GitHub release publication permission.
