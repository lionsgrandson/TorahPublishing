# TorahPublishing — manual Word add-in installation (Windows)

TorahPublishing is a Microsoft Word macro-enabled template (`TorahPublishing.dotm`), not a standalone desktop app. No EXE or administrator permissions are needed for the normal per-user installation.

**Before you begin:** Use only a release received from M.M. Publishing through a verified channel. Compare the downloaded `TorahPublishing.dotm` SHA-256 with the checksum published independently by the publisher. The template contains VBA macros, and may be blocked by organizational policy. These steps are for Windows desktop Word, not Word for the web or mobile.

## Install

1. Download `TorahPublishing-Word-Addin.zip`. Extract it to a temporary folder. Do **not** double-click the `.dotm` to install it; opening it as a document is not the same as loading a global template.
2. Save your work and exit every open Microsoft Word window.
3. In Windows File Explorer, press **Win + R**, enter `%APPDATA%\Microsoft\Word\STARTUP` and press **Enter**. This is Word's usual *per-user* Startup folder. If it doesn't exist or Word uses a customized Startup folder, check **Word → File → Options → Advanced → General → File Locations → Startup** and use the configured directory instead.
4. If an older `TorahPublishing.dotm` exists, move it **out of the Startup folder** to a backup folder first. Also check for an old `TorahPublishin.dotm` (without the last “g”) from a pilot release. Do not leave both installed.
5. Copy the extracted `TorahPublishing.dotm` into the correct Word Startup folder. Do not copy the ZIP, the EXE, or the backup there.
6. Start desktop Word, open a new ordinary document, and look for the **TorahPublishing.com** Ribbon tab.
7. If the tab is absent, check **File → Options → Add-ins → Manage: Word Add-ins → Go…** (or **Templates → Go…**, depending on Word version). Confirm the global template is present and loaded, then check with your administrator whether macro / trusted-location policies are blocking it. Do **not** disable Defender, globally enable macros, or bypass workplace policy.

**Security:** Word's standard user Startup folder is generally a default trusted location, but organizational settings can change or disable trust. Because trusted locations may permit macros to run, only copy a publisher-verified, reviewed file there. Digital signing and trusted publisher validation are separate from this manual installation procedure.

## Update

Close Word. Back up the existing `TorahPublishing.dotm` **outside** Startup, then replace it with the verified newer file of the exact same name. Restart Word. Existing edited VBA should be exported and retained before replacing the add-in; replacement does not merge changes.

## Uninstall

Close Word, delete or move only `TorahPublishing.dotm` out of the Word Startup folder, then reopen Word. Do not change `Normal.dotm`.

## If Word says “cannot open this document template”

Stop and contact the publisher with the exact Word version, a screenshot, and whether the same message occurs with the direct DOTM release on a second test computer. This may indicate a damaged or incompatible template, a missing dependency, or a policy restriction. Do not assume that removing the EXE fixed the underlying problem.

Microsoft documentation:
- https://support.microsoft.com/en-us/word/load-or-unload-a-template-or-add-in-program
- https://learn.microsoft.com/en-us/microsoft-365-apps/security/trusted-locations
- https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked
