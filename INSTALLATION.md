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

The current build is unsigned. Office and Windows security policies still apply;
an EXE certificate would not separately sign the VBA. On a managed computer the
administrator may need to approve deployment. Do not disable security protections.

## If Word cannot open the template

Close Word and update using revision 10. Do not open the installed DOTM directly
as your document. If the error remains, collect the exact installer filename/hash,
Word version/build and bitness, full error path, and the latest setup log from
LocalAppData/MM Publishing/TorahPublishing/logs. Review logs for personal paths
before sharing. Also report whether this happens on every launch or one document,
and whether Windows/Office/antivirus showed another warning. No documents are needed.
