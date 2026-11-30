# TorahPublishing

Word publishing tools for Hebrew and Torah documents: text and footnote formatting,
bracket adjustments, gematria and document merging. Windows desktop Word required.

Published under the [MIT license](LICENSE) with the publisher's authorization.
The repository contains all 15 original VBA modules, three complete FRM/FRX forms,
Ribbon XML, publisher logo, native installer and build/verification tools.
No client documents, credentials, private correspondence or Office binaries are included.

- [Build and verify](BUILDING.md)
- [Installation and removal](INSTALLATION.md)
- [Known issues and support](KNOWN_ISSUES.md)
- [Code signing policy](CODE_SIGNING_POLICY.md)
- [Privacy](PRIVACY.md) and [security](SECURITY.md)
- [Dependencies and assets](THIRD_PARTY_NOTICES.md)
- [Release setup](RELEASING.md)

Installer revision 10 fixes a source-packaging defect that dropped XML namespace
declarations referenced by Word's markup compatibility attributes. Word rejected
the previous source-built template as corrupt. The builder now preserves those
namespaces and rejects undefined compatibility prefixes. Fresh builds retain the
original module names so qualified Ribbon callbacks are self-contained.

Run `python tools/check_repository.py`, `python tools/test_import_staging.py`,
`python tools/test_markup_namespaces.py` and `python tools/test_native.py`.
An actual release also requires a native Word compile, opening the final packaged
DOTM in Word and testing the exact installer and macros after a Word restart.

## Signing status

No certificate or signed release is claimed. SignPath confirmed that its free
Foundation program can cover Windows executable signing, but not Word VBA signing.
VBA signing requires their Advanced offering. Foundation acceptance and a supported
GitHub-hosted Word build remain unresolved. Signing workflows stay disabled until
these requirements are met; a local Word build is not presented as a hosted build.
An installer signature does not separately sign the embedded VBA project.

The existing public website is [torahpublishing.com](https://torahpublishing.com/).
Do not assume its download has been updated to this source revision.

## Manual template option

The [manual installation guide](INSTALL_DOTM.md) and `tools/package_dotm.py` remain
available for deployments that prefer a template ZIP. The current maintainer also
builds and tests the standalone EXE requested for automated installation and removal.
Both distributions must use the same source-verified, Word-tested template.
