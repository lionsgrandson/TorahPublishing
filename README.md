# TorahPublishing — source review preparation

Word publishing tools for Hebrew/Torah documents: text and footnote formatting,
bracket adjustments, gematria and document merging. Windows desktop Word required.

**This repository is private preparation. Public source release and licensing
await the client's approval. No SignPath membership or signed release is claimed.**

The source reflects the existing r9 macro behavior. It includes all 15 VBA modules,
all three complete FRM/FRX forms, Ribbon XML, publisher logo, native installer and
build/verification tools. No client documents, old delivery archives, project-viewing
passwords, Office binaries or private correspondence are included.

- [Build and verify](BUILDING.md)
- [Code signing policy](CODE_SIGNING_POLICY.md)
- [Privacy](PRIVACY.md)
- [Security](SECURITY.md)
- [License status](LICENSE-PENDING.md) and [asset/dependency review](THIRD_PARTY_NOTICES.md)
- [Release and account setup](RELEASING.md)

Run `python tools/check_repository.py` and, on Windows with the pinned .NET SDK,
`python tools/test_native.py`. These checks do not install the add-in into Word.

A fresh local template has been built through the staged native Word import and
compile path and verified against this source. GitHub CI also runs the source and
native installer checks. This does not establish a hosted automated VBA compiler.

The current signing workflow intentionally stops before requests: SignPath's free
GitHub OSS route requires GitHub-hosted jobs, while VBA compilation currently needs
desktop Word and a native compile step. This compatibility issue must be resolved
with SignPath before enabling production signing. Checking a committed DOTM's
source does not substitute for a qualifying source build on their trusted runner.

Installer builds are deterministic for a fixed template input. Word VBA rebuilds
are verified by source/designer equivalence; bit-identical Word output is not claimed.
