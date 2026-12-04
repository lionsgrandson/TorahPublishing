# Release procedure

Revision 11 is an **unsigned diagnostic release candidate**. No production
signature or recipient compatibility acceptance is claimed. Source publication
under MIT remains authorized. Review [SIGNING_OPTIONS.md](SIGNING_OPTIONS.md) for
current verified provider requirements and costs.

1. Run source checks, unit tests, import/namespace tests and native fixture tests.
2. Build from blank licensed Word using tools/build_word.py; use --prepare-manual
   if VBA automation is denied. Never change Trust Center to make a build work.
   Import individual ASCII/CRLF modules and complete FRM/FRX pairs. Compile in VBE,
   inspect references, save, close and retain the saved file hash/compile evidence.
3. Run finalize.py with explicit input, output and matching compile evidence.
   Verify the exact final DOTM in Word, including real dialogs on a non-Hebrew
   locale. Source extraction and compile status alone do not prove the UI works.
4. If VBA signing is available, sign and independently verify the final template
   now, before embedding. No validated VBA signing route is configured yet.
5. Build the native installer with tools/build_installer.py. Use RELEASE.json for
   product revision; VERSION remains the macro semantic version. Preserve all
   source and form checks. Prove deterministic EXE output using the same basename
   and exact template input with tools/test_reproducible_installer.py.
6. Run tools/release_gate.py --diagnostic for an explicitly unsigned candidate.
   Production requires --provider and all real prerequisites. Do not set gates to
   true as a workaround. Keep SignPath-specific requirements within its profile.
7. For an approved commercial OV/Certum hardware-backed store or Azure dlib route,
   tools/Sign-Installer.ps1 invokes the documented SignTool interface, requires the
   approved unsigned input hash and then verifies the output. Azure requires
   separately installed matching-architecture client tools, runtime and account
   metadata plus its Certificate Profile Signer role. No service is provisioned
   or purchased by these scripts. SignPath/other service submission requires a
   reviewed provider pipeline; no unsupported SDK adapter is fabricated.
8. Re-test the exact signed artifacts, Windows/Word lifecycle and antivirus.
   Record final hashes, signing/VBA evidence and actual compatibility results.
   Apply the existing owner and production acceptance gates before publication.

.github/workflows/sign-release.yml is a provider-selectable protected preflight.
It deliberately fails before signing: supported hosted Word/VBA signing and
exact-artifact acceptance are not provisioned. The previous Foundation workflow
incorrectly implied free dual VBA/EXE capability and has been replaced. No signing
secrets or publishing token are configured. The new signing-production environment
must be provisioned/reviewed independently; historical SignPath environment controls
do not establish protection for it. No arbitrary downloaded DOTM is substituted.

Source and signing workflow changes must pass protected main checks. If direct
push is rejected, retain branch protection and use a reviewed passing PR; never
force-push or weaken required checks. Keep release evidence separate from generated
binaries; the latter stay in ignored out/ or the local delivery directory.
