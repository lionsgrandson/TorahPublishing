# Known issues

- Installer r10 fixes invalid XML namespace handling in the earlier source-build
  finalizer. Earlier source artifacts must be rebuilt; their passing source checks
  were not sufficient evidence that the final package opened in Word.
- Manual imports must preserve individual module names. Consolidated ToolkitAll
  templates are refused because qualified callbacks may resolve to another installed
  project. An installed older add-in must not mask a missing module in runtime tests.
- The current installer and VBA remain unsigned. Foundation does not include VBA
  signing, and the hosted Word build needed for Foundation signing is unresolved.
- A local Microsoft 365 Word test does not establish compatibility with every older
  Office version, managed security policy or recipient profile.
- Revision 11 fixes mixed-font bracket shrinking/growing and bounds font sizes to
  Word's valid range. See the exact runtime evidence for tested cases.
- Static macro analyzers have reported a source/P-code mismatch. A decoder issue
  has been investigated, but no upstream/vendor or multi-engine clearance is claimed.
- Word runtime tests require the user to handle any per-file macro security notice;
  automation does not approve the notice or change Trust Center. Untested UI and
  compatibility combinations remain NOT TESTED even when native compilation passes.
- The damaged original heading Undo label could not be recovered from the reviewed
  original template. It is now the accurate English operation label Apply TorahHeading1;
  no missing Hebrew wording was guessed. Damaged comments are historical source text.
- The owner reports SignPath Foundation rejection. Commercial routes no longer depend
  on its acceptance; all signing profiles and production approval remain disabled.
