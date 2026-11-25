# Known limits

- A previous installer-embedded template contained `mc:Ignorable` prefixes no longer declared by XML serialization in `word/settings.xml`. The current source avoids dropping those namespace declarations and rejects this error in verification. The corrected source still requires a **fresh compile and clean Word recipient test** before declaring the incident fixed.
- Direct DOTM distribution avoids the EXE/SmartScreen layer, **not** Word VBA policy, enterprise macro restrictions or template compatibility problems.

- Some inherited bracket/shrink routines have documented errors on mixed-font
  selections. This source preparation preserves the client's macro behavior.
- Legacy English-footnote direction/caret handling can vary with document context
  and keyboard/language state. Review output before saving.
- Desktop Word on Windows is required. Mac, web/mobile Word and all Office
  versions/bitness combinations have not been validated by this preparation.
- Clean-recipient Word behavior and Office publisher trust require independent
  testing of the exact final signed artifact.
- Programmatic VBA build is blocked on the preparation machine by existing Office
  policy. The staged manual source-import path has now compiled successfully in
  Word, with source and designer verification. Fresh Word/runtime regression on
  a separate recipient profile remains required before distribution.
- The GitHub-hosted VBA compiler/provisioning needed for free SignPath signing is
  unresolved. The release workflow deliberately stops before signing.
- The current installer notice/UI describe unsigned software. Update and retest
  those messages after actual signing exists, before shipping a signed release.
- GitHub rejected protected branches and required environment reviewers for this
  private repository on the current billing plan. Neither was marked configured;
  production signing stays disabled, and no plan upgrade or public exposure was made.

- Startup path resolution now rejects drive-relative/current-drive paths and missing roaming AppData instead of resolving against the installer's working directory. This is a preventative source fix, not proof of the customer's original path error. Windows CI and clean Word recipient testing are required.
- Installer internal template and state names remain `TorahPublishing` for backward compatibility. Full artifact renaming requires a tested migration; the visible setup title and product metadata now use TorahPublishingTools.
