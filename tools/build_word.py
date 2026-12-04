"""Build from source into a NEW Word template. Never changes Trust Center."""
import argparse
from pathlib import Path
import re
import shutil
import sys
from project import ROOT, source_modules, write_json


def stage_imports(folder):
    """VBE's form-designer importer requires native CRLF headers, unlike Git text."""
    folder.mkdir(parents=True, exist_ok=True)
    for source_folder in ('source/vba', 'source/forms'):
        for source in sorted((ROOT / source_folder).iterdir()):
            target = folder / source.name
            if source.suffix in ('.bas', '.cls', '.frm'):
                text = source.read_text(encoding='utf-8')
                if not text.isascii():
                    raise ValueError('VBE import encoding needs explicit handling: ' + source.name)
                target.write_bytes(text.replace('\r\n', '\n').replace('\n', '\r\n').encode('ascii'))
            elif source.suffix == '.frx':
                shutil.copyfile(source, target)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--prepare-manual', action='store_true')
    parser.add_argument('--output', type=Path, default=ROOT / 'build/WordSourceWorking.dotm')
    parser.add_argument('--compile', action='store_true', help='Execute the native VBE Compile command in an authorized build profile.')
    args = parser.parse_args()
    if args.prepare_manual and args.compile:
        parser.error('--compile requires programmatic source import; manually compile staged imports in VBE.')
    output = args.output.resolve()
    output.parent.mkdir(exist_ok=True)
    if output.exists():
        raise SystemExit('Working file exists; use a new checkout/build directory or retain it separately.')
    word = doc = None
    report = {'status': 'BLOCKED', 'builtFromBlankTemplate': False, 'nativeCompileVerified': False}
    leave_open = False
    try:
        import win32com.client
        import win32com.client.dynamic
        word = win32com.client.dynamic.Dispatch(win32com.client.DispatchEx('Word.Application'))
        word.AutomationSecurity = 3
        doc = word.Documents.Add('', True, 0, False)
        report['builtFromBlankTemplate'] = True
        if args.prepare_manual:
            folder = ROOT / 'build/manual-import'
            stage_imports(folder)
            if source_modules()['ThisDocument.cls']:
                raise RuntimeError('Manual import needs explicit handling of nonempty ThisDocument.')
            doc.SaveAs2(str(output), 15)
            word.Visible = True
            leave_open = True
            report.update(status='MANUAL_IMPORT_REQUIRED', workingFile=str(output),
                          message='Import each staged build/manual-import/*.bas and *.frm file individually into THIS project. '
                                  'Keep original module names; do not consolidate module-qualified callbacks. '
                                  'Do not edit Normal. Use Debug > Compile, save, close, and run finalize.py.')
        else:
            try:
                project = doc.VBProject
                _ = project.VBComponents.Count
            except Exception as exc:
                raise RuntimeError('Word denies programmatic VBA project access. Use an authorized build environment '
                                   'or --prepare-manual. No security setting was changed.') from exc
            project.Name = 'TorahPublishing'
            imports = ROOT / 'build/word-imports'
            stage_imports(imports)
            for folder in ('source/vba', 'source/forms'):
                for source in sorted((ROOT / folder).iterdir()):
                    if source.suffix not in ('.bas', '.cls', '.frm'):
                        continue
                    if source.stem == 'ThisDocument':
                        module = project.VBComponents('ThisDocument').CodeModule
                        code = source_modules()['ThisDocument.cls']
                        if module.CountOfLines:
                            module.DeleteLines(1, module.CountOfLines)
                        if code:
                            module.AddFromString(code)
                    else:
                        imported = project.VBComponents.Import(str(imports / source.name))
                        expected_type = 3 if source.suffix == '.frm' else 1
                        if imported.Type != expected_type or imported.Name != source.stem:
                            raise RuntimeError('VBE imported the wrong component type/name: ' + source.name)
            if any(reference.IsBroken for reference in project.References):
                raise RuntimeError('Broken VBA reference; do not release this build.')
            doc.SaveAs2(str(output), 15)
            if args.compile:
                word.VBE.ActiveVBProject = project
                control = word.VBE.CommandBars.FindControl(1, 578)
                if control is None:
                    raise RuntimeError('Native VBE Compile command is unavailable.')
                if control.Enabled:
                    control.Execute()
                if control.Enabled:
                    raise RuntimeError('Native VBE compilation did not complete.')
                doc.Save()
                from project import digest
                write_json(ROOT / 'build/native-compile-evidence.json', {
                    'nativeCompileVerified': True, 'workingTemplateSha256': digest(output),
                    'wordVersion': word.Version, 'wordBuild': word.Build,
                    'method': 'Native VBE Compile command returned disabled; no broken references.'})
                report.update(status='COMPILED', nativeCompileVerified=True, workingFile=str(output))
                return 0
            word.Visible = True
            leave_open = True
            report.update(status='NATIVE_COMPILE_REQUIRED', workingFile=str(output),
                          message='Source imported from repository. Debug > Compile, save and close Word; '
                                  'record the compile evidence before release.')
    except Exception as exc:
        report['message'] = str(exc)
    finally:
        if not leave_open:
            if doc is not None:
                doc.Close(0)
            if word is not None:
                word.Quit(0)
        write_json(ROOT / 'build/word-build-status.json', report)
    print(report)
    return 0 if leave_open else 1


if __name__ == '__main__':
    sys.exit(main())
