# Changelog

## 1.1.0-r11-unsigned-rc — 4 December 2026

- Preserve the native standalone C# installer with its embedded Word DOTM, all
  existing procedures, 15 VBA components, three forms and all 27 Ribbon controls.
- Replace ANSI VBA message boxes with a pointer-safe MessageBoxW wrapper, retain
  the authoritative citation style wording and verify ASCII/ChrW imports and the
  final template's embedded source/resources.
- Correct mixed-font bracket resizing and font-size bounds; use built-in Word
  heading IDs; replace a damaged original Undo label with an accurate English label.
- Preserve prior Word highlight and screen-update preferences; bound Undo cleanup.
- Catch Ribbon document/protection errors, restore screen/Undo state on callback
  failures and remove the unnecessary physical right-arrow SendKeys operation.
- Harden installer staging and redirected-path handling, preserve Internet-zone
  provenance, remove the unused appended-payload path and version upgrades by revision.
- Fix stale native error handling when enumerating an empty desktop. Preserve
  previous removal tools when installation is rejected.
- Separate signing providers and approval gates; add documented SignTool routes,
  publisher/certificate/timestamp verification, negative tests and current eligibility
  research. No signing provider, certificate, production acceptance or hosted Word
  build has been approved.
- Deliver explicit unsigned candidate artifacts and bounded test/security reports.
  Compatibility and runtime outcomes are recorded as tested, blocked or NOT TESTED.

## Revision 10 — 30 November 2026

Repair Word markup-compatibility namespaces, preserve original module names, and
store Ribbon resources in the tested uncompressed ZIP form. Remains historical
and unsigned; see the prior repository history for its evidence.
