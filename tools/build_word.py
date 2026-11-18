"""Build from source into a NEW Word template. Never changes Trust Center."""
import argparse
from pathlib import Path
import re
import sys
from project import ROOT, source_modules, write_json, manual_bundle


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--prepare-manual', action='store_true')
    args = parser.parse_args()
    output = ROOT / 'build/WordSourceWorking.dotm'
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
            folder.mkdir(exist_ok=True)
            (folder / 'ToolkitAll.bas').write_text(manual_bundle(), encoding='ascii', newline='\r\n')
            doc.SaveAs2(str(output), 15)
            word.Visible = True
            leave_open = True
            report.update(status='MANUAL_IMPORT_REQUIRED', workingFile=str(output),
                          message='Import ToolkitAll.bas and the three full source/forms/*.frm files into THIS project. '
                                  'Do not edit Normal. Use Debug > Compile, save, close, and run finalize.py.')
        else:
            try:
                project = doc.VBProject
                _ = project.VBComponents.Count
            except Exception as exc:
                raise RuntimeError('Word denies programmatic VBA project access. Use an authorized build environment '
                                   'or --prepare-manual. No security setting was changed.') from exc
            project.Name = 'TorahPublishing'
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
                        project.VBComponents.Import(str(source))
            if any(reference.IsBroken for reference in project.References):
                raise RuntimeError('Broken VBA reference; do not release this build.')
            doc.SaveAs2(str(output), 15)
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
