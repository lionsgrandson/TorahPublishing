# Known limits

- Some inherited bracket/shrink routines have documented errors on mixed-font
  selections. This source preparation preserves the client's macro behavior.
- Legacy English-footnote direction/caret handling can vary with document context
  and keyboard/language state. Review output before saving.
- Desktop Word on Windows is required. Mac, web/mobile Word and all Office
  versions/bitness combinations have not been validated by this preparation.
- Clean-recipient Word behavior and Office publisher trust require independent
  testing of the exact final signed artifact.
- Programmatic VBA build is blocked on the preparation machine by existing Office
  policy. A manual source-import path is provided; a fresh compiled template has
  not been completed in this preparation.
- The GitHub-hosted VBA compiler/provisioning needed for free SignPath signing is
  unresolved. The release workflow deliberately stops before signing.
- The current installer notice/UI describe unsigned software. Update and retest
  those messages after actual signing exists, before shipping a signed release.
