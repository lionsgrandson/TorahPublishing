# Install, update and remove

Use the tested standalone installer supplied with the release. Save documents and
close Word windows, then run the EXE as your normal Windows user. Read the notice
and select Install. It embeds the template; no adjacent DOTM or Python is required.
Restart Word and open an ordinary document; use the TorahPublishing.com tab.
Run the newer installer to update a managed installation. A verified backup of the
previous managed template is retained. Running the same installer again is safe.

Reopen the EXE and select Uninstall, or use the Remove.cmd maintained beneath
LocalAppData/MM Publishing/TorahPublishing. Removal retains backups and unrelated
Word files. Personal Normal.dotm is not replaced. Setup respects the configured
Word Startup path and does not change Trust Center, group policy or antivirus.

Revision 11 is explicitly an unsigned diagnostic release candidate. Office and Windows security policies still apply;
an EXE certificate would not separately sign the VBA. On a managed computer the
administrator may need to approve deployment. Do not disable security protections.

## If Word cannot open the template

Close Word and use the source-verified revision 11 candidate in an approved test environment. Do not open the installed DOTM directly
as your document. If the error remains, collect the exact installer filename/hash,
Word version/build and bitness, full error path, and the latest setup log from
LocalAppData/MM Publishing/TorahPublishing/logs. Review logs for personal paths
before sharing. Also report whether this happens on every launch or one document,
and whether Windows/Office/antivirus showed another warning. No documents are needed.

## Hebrew dialogs and security notices

Revision 11 uses a Unicode Windows message box for the citation completion dialog
and other messages. No Windows display-language or system-locale change is needed.
The style is named `מראה מקום`; its square-bracket counterpart is `מראה מקום []`.
Existing styles are retained. Historical question marks already saved in a document
cannot be reconstructed automatically; keep the original and request source text.

SmartScreen's unknown-publisher warning is a reputation/trust result, not a malware
verdict. This candidate has no EXE or VBA certificate. If Windows, Defender or your
organization blocks it, stop and request approved deployment. Never disable a
protection or add an antivirus exclusion. Setup refuses Internet-zone-marked
containers/payloads and never removes their zone streams. A browser download's
recipient experience has not been validated by local file-copy tests.

Visible Word windows block setup; hidden/preloaded processes still require exclusive
access to the target template. Close Word normally; setup never kills it. Unmanaged,
edited, locked or redirected templates and unrecognized staged files are preserved.
For transaction-recovery errors, retain logs/backups and contact support instead of
deleting files or copying over Normal.dotm. Uninstallation preserves unrelated
templates and backups. The older appended-payload owner builder is historical and
is not this source release's native resource build path.
