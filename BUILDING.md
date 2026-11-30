# Build from source

## Prerequisites

Use a clean Windows development profile, Python 3.14, the .NET SDK pinned by
`global.json`, and licensed desktop Word. Install `requirements-build.txt` in a
virtual environment. The installer compiler downloads a hash-pinned Microsoft
reference-assembly package into ignored build storage and checks its NuGet signatures.
End users do not need the developer tools.

## VBA template

`python tools/build_word.py` creates a **new** Word template and imports the
repository's modules and complete forms. It does not use a client DOTM as its
build seed, install an add-in, edit Normal.dotm or change Trust Center. It refuses
when VBA project automation is unavailable. Use only an authorized development
environment; do not weaken recipient macro settings.

After successful import, select this working project's Debug > Compile command
in Word's VBA editor, verify no compile error and no broken reference, then save
and close the working template. Record the exact saved file hash and compile
evidence. The script's import status is not proof that native compilation passed.

The source uses Office/Word/MSForms references supplied by the local Office
installation. Importing complete user forms adds the Forms reference; inspect
Tools > References if a reference is unavailable. No Office runtime is redistributed.

### Manual import when programmatic access is unavailable

Run `python tools/build_word.py --prepare-manual` in a fresh checkout/build directory.
It opens a new template and stages CRLF imports in `build/manual-import/`. In VBE,
select **WordSourceWorking**, not Normal or an installed add-in. Import each of the
11 BAS files and all three FRM files **one at a time**, keeping each FRX alongside
its FRM. Do not import the empty ThisDocument.cls as a second class.
Compile, save and close the working template. Verify the project references only
VBA, Word, OLE, Office and Microsoft Forms; no existing add-in may supply modules.

Keep the original module names: Ribbon callbacks explicitly call NormalToolkit.
The earlier consolidated ToolkitAll import could compile against an installed
copy but was not self-contained. Consolidated templates are now refused by source
verification. Manual Word compilation does not meet the hosted-build requirement.

Git stores text with LF endings. The staging step writes CRLF because VBE can
otherwise import a form as a standard module and discard its designer. The
programmatic importer checks each imported component's name and type.

Run `python tools/finalize.py`. It embeds the exact Ribbon/logo, omits personal
document properties and external attached-template links, normalizes ZIP ordering
and timestamps, then verifies all source and form data against the repository.
It writes `out/TorahPublishing.dotm` and a provenance manifest. It rejects an
unexpected module, changed procedure, form-data difference or external relationship.

Word rewrites undefined alignment/string padding during form import. For the exact
reviewed frmFileOrder layout, finalization clears only specified padding bytes to
zero and compares every meaningful byte. This is bounded by a layout hash; a
changed property/layout is not silently normalized. VBA source and P-code are not
rewritten. See [Microsoft's padding definition](https://learn.microsoft.com/openspecs/office_file_formats/ms-oforms/622ed335-0723-4491-b271-e4767d7453e3).

## Primary release: installable DOTM without an EXE

After the Word template has been natively compiled and saved, run:

```sh
python tools/finalize.py
python -m unittest discover -s tests -p 'test_template_namespace.py'
python tools/package_dotm.py
```

This generates `out/TorahPublishing.dotm` and `out/TorahPublishing-Word-Addin.zip`. The ZIP contains the DOTM, [INSTALL_DOTM.md](INSTALL_DOTM.md) and a checksum manifest. Publish the verified SHA-256 through a separate trusted channel. No PowerShell script, native executable, installer self-copy or registry changes are used by this delivery option.

Test the **exact** output DOTM on a clean Windows desktop Word recipient profile before announcing a release. Confirm the Ribbon loads, each essential callback executes on an expendable document, no unexpected prompts occur, and a manual update/remove works. Static ZIP/VBA verification cannot substitute for this check. A damaged older DOTM cannot be cured by simply copying it to Startup; rebuild from the editable Word source.

## Legacy installer (not the preferred client download)

Run `python tools/build_installer.py` after finalizing the template. It verifies
the template's source/resources, embeds its SHA-256, and compiles the native C#
installer with deterministic Roslyn settings. Output and provenance go to `out/`.

Run `python tools/test_reproducible_installer.py --template out/TorahPublishing.dotm`
to compare two EXE builds of that fixed input. This proves only the installer
compilation scope, not byte-identical VBA compilation across Word versions.

Run `python tools/test_native.py` for install/update/rollback/removal, locking,
Word-process detection and acknowledgement checks in disposable fixture paths.
It uses a harmless test payload and does not install into the user's Word Startup.
An actual release additionally needs separate recipient Word/runtime testing.

## What is not yet automated

Native Word compilation and qualifying licensed Word provisioning on a GitHub-hosted
runner remain unresolved. The production-signing workflow deliberately stops there.
Do not upload an old compiled template and call it a source build. Discuss the
supported route with SignPath before enabling that workflow.
