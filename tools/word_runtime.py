"""Exercise the exact compiled template in an owned Word session, without changing Office security."""
import argparse
import gc
import json
from pathlib import Path
import shutil
import sys
import time
import uuid
import win32com.client
from project import ROOT, digest, verify_template, write_json

parser = argparse.ArgumentParser()
parser.add_argument('--template', type=Path, required=True)
parser.add_argument('--dialog', choices=['citation','square','nikud','cantillation','gematria','summary','help','combine','arrange','footnotes','website'])
parser.add_argument('--all-dialogs', action='store_true')
args = parser.parse_args()
artifact = args.template.resolve()
verification = verify_template(artifact)
scratch = ROOT / 'build/runtime' / 'r11-session'
scratch.mkdir(parents=True, exist_ok=True)
copy = scratch / 'TorahPublishingR11Tests.dotm'
shutil.copyfile(artifact, copy)
results = []
word = win32com.client.DispatchEx('Word.Application')
word.AutomationSecurity = 2  # Respect normal UI policy; do not lower to ForceEnable.
word.Visible = True
prior_highlight = word.Options.DefaultHighlightColorIndex
prior_screen = word.ScreenUpdating
addin = None
report = dict(templateSha256=digest(artifact), wordVersion=word.Version, wordBuild=word.Build,
              sourceVerification=verification, results=results, mode=args.dialog or 'nonmodal')
report_path = ROOT / 'build' / ('word-runtime-' + (args.dialog or 'nonmodal') + '.json')


def check(name, value, **details):
    row = dict(test=name, status='PASS' if value else 'FAIL', **details)
    results.append(row)
    write_json(report_path, report)
    print(name, row['status'], flush=True)
    if not value:
        raise AssertionError(name)


def run(name, *values):
    return word.Run("'" + copy.name + "'!" + name, *values)


def fixture(text='before (English עברית) and [מקור English] after'):
    doc = word.Documents.Add(str(copy))
    doc.Content.Text = text
    doc.Content.Font.Size = 14
    doc.Content.Font.SizeBi = 16
    doc.Content.Select()
    return doc



def exercise_dialog(dialog):
    doc = fixture('בְּרֵאשִׁ֖ית (מקור) [מקור] אבג')
    if dialog in ('citation','square'):
        proc = 'ApplyCitationStyleToParentheses' if dialog == 'citation' else 'ApplyCitationStyleToSquareBrackets'
        print('WAITING FOR DIALOG:', dialog, flush=True)
        run('NormalToolkit.' + proc)
        name = expected + (' []' if dialog == 'square' else '')
        check('Citation style name is Unicode and document text preserved', doc.Styles(name).NameLocal == name and 'בְּרֵאשִׁ֖ית' in doc.Content.Text)
    elif dialog in ('nikud','cantillation'):
        original = doc.Content.Text
        proc = 'RemoveNikudFromSelection' if dialog == 'nikud' else 'RemoveCantellationMarksFromSelection'
        print('WAITING FOR DIALOG:', dialog, flush=True)
        run('NormalToolkit.' + proc)
        marks = range(0x591, 0x5b0) if dialog == 'cantillation' else range(0x5b0, 0x5be)
        check('Selected marks removed; Hebrew letters remain', not any(chr(c) in doc.Content.Text for c in marks) and 'א' in doc.Content.Text)
        doc.Undo(1)
        check('One Undo restores original Unicode text', doc.Content.Text == original)
    else:
        proc = {'gematria':'NormalToolkit.CalculateSelectedGematria', 'summary':'Module2.ShowExtendedDocumentSummaryBox',
                'help':'RibbonCallbacks.TPHelp','combine':'Module4.VisualExplorerCombineDocuments',
                'arrange':'Module5.RunVisualMergeTool','footnotes':'Module6.ConvertFootnotesToInlineParentheses',
                'website':'NormalToolkit.OpenMyWebsite'}[dialog]
        print('WAITING FOR DIALOG:', dialog, flush=True)
        if dialog == 'help': run(proc, None)
        else: run(proc)
        check('Dialog command returned without runtime error', True)

try:
    warmup = word.Documents.Add(str(copy))
    check('Exact source-verified template loads under existing Office policy', Path(warmup.AttachedTemplate.FullName) == copy and digest(copy) == digest(artifact))
    expected = 'מראה מקום'
    check('Compiled citation style is exact authoritative Hebrew', run('ToolkitCore.TPCitationStyleName') == expected)
    message = 'Style changes to the ' + expected + ' can be made in the Style section located in the Home Tab.'
    check('Compiled completion message retains Hebrew', run('ToolkitCore.TPCitationCompletionMessage') == message)
    if args.dialog:
        exercise_dialog(args.dialog)
    else:
        for text, label in [('', 'empty'),('English (source) [square]', 'English'),('לפני (מקור) [מקור] אחרי', 'Hebrew'),
                            ('before (mixed sizes) and [mixed sizes] after', 'mixed font')]:
            doc = fixture(text)
            if label == 'mixed font':
                doc.Range(9,12).Font.Size = 18
                doc.Range(29,32).Font.SizeBi = 20
            original_text = doc.Content.Text
            original_sizes = [(c.Font.Size,c.Font.SizeBi) for c in doc.Content.Characters]
            for proc in ('ShrinkParenthesesBilingualSilent','ShrinkSquareBracketsBilingualSilent',
                         'GrowParenthesesBilingualSilent','IncreaseSquareBracketsBilingualSilent',
                         'MatchParenthesesToPreviousWord','MatchSquareBracketsToPreviousWord'):
                run('NormalToolkit.'+proc)
            check(label+' bracket operations preserve all text', doc.Content.Text == original_text)
            if label == 'mixed font':
                doc.Close(0);doc=fixture(text);doc.Range(9,12).Font.Size=18;doc.Range(29,32).Font.SizeBi=20
                original_sizes=[(c.Font.Size,c.Font.SizeBi) for c in doc.Content.Characters]
                for proc in ('ShrinkParenthesesBilingualSilent','ShrinkSquareBracketsBilingualSilent','GrowParenthesesBilingualSilent','IncreaseSquareBracketsBilingualSilent'):
                    run('NormalToolkit.'+proc)
                check('Mixed-font shrink/grow roundtrip preserves each Latin/RTL size',[(c.Font.Size,c.Font.SizeBi) for c in doc.Content.Characters]==original_sizes)
            doc.Close(0)
        doc=fixture('(x) [x]');doc.Content.Font.Size=1;doc.Content.Font.SizeBi=1
        run('NormalToolkit.ShrinkParenthesesBilingualSilent');run('NormalToolkit.ShrinkSquareBracketsBilingualSilent')
        check('Minimum Word font size remains valid',doc.Range(0,3).Font.Size==1)
        doc.Content.Font.Size=1638;doc.Content.Font.SizeBi=1638
        run('NormalToolkit.GrowParenthesesBilingualSilent');run('NormalToolkit.IncreaseSquareBracketsBilingualSilent')
        check('Maximum Word font size remains valid',doc.Range(0,3).Font.Size==1638);doc.Close(0)
        doc=fixture('Heading\rSecond\rThird')
        for index,proc in enumerate(('CreateAndApplyTorahHeadingToCurrentParagraph','FinalForceTorahHeading2','FinalForceTorahHeading3'),1):
            doc.Paragraphs(index).Range.Select();run('NormalToolkit.'+proc)
            check(proc+' applies intended style',doc.Paragraphs(index).Style.NameLocal=='TorahHeading'+str(index))
        doc.Content.Select();run('NormalToolkit.IncreaseLeadingByOnePoint');run('NormalToolkit.DecreaseLeadingByOnePoint')
        check('Leading controls return successfully',True);doc.Close(0)
        doc=fixture('abc English')
        doc.Range(0,0).Select();run('NormalToolkit.InsertHebrewFootnote')
        check('Hebrew footnote uses RTL and right alignment',doc.Footnotes(1).Range.ParagraphFormat.ReadingOrder==0 and doc.Footnotes(1).Range.ParagraphFormat.Alignment==2)
        doc.Footnotes(1).Range.Text='הערה Bold\rSecond line';doc.Footnotes(1).Range.Words(2).Font.Bold=True
        doc.Range(3,3).Select();run('NormalToolkit.InsertEnglishFootnote')
        check('English footnote uses LTR and left alignment',doc.Footnotes(2).Range.ParagraphFormat.ReadingOrder==1 and doc.Footnotes(2).Range.ParagraphFormat.Alignment==0)
        doc.Footnotes(2).Range.Text='second'
        doc.Content.Select();word.Options.DefaultHighlightColorIndex=6
        run('NormalToolkit.HighlightFootnoteMarkers');run('NormalToolkit.UnhighlightFootnoteMarkers')
        check('Footnote tools preserve user highlight preference',word.Options.DefaultHighlightColorIndex==6)
        word.Options.DefaultHighlightColorIndex=prior_highlight
        check('Footnote highlight controls preserve note count',doc.Footnotes.Count==2)
        summary=run('Module2.TPDocumentSummary',doc)
        check('Document summary reports footnotes and English', 'Total Footnotes: 2' in summary and 'Contains English Letters: Yes' in summary)
        original=doc.Content.Text;notes=[n.Range.Text for n in doc.Footnotes]
        converted=run('Module6.TPConvertCopy',doc)
        check('Conversion preserves original and Hebrew in unsaved copy',doc.Content.Text==original and [n.Range.Text for n in doc.Footnotes]==notes and converted.Footnotes.Count==0 and 'הערה' in converted.Content.Text and converted.Path=='')
        converted.Undo(1);check('One Undo restores copy footnotes',converted.Footnotes.Count==2);converted.Close(0);doc.Close(0)
        paths=[]
        for folder,text in [('א','FIRST עברית'),('ב','SECOND English')]:
            path=scratch/folder/'same.docx';path.parent.mkdir(exist_ok=True);doc=fixture(text);doc.SaveAs2(str(path),12);doc.Close(0);paths.append(str(path))
        merged=run('ToolkitCore.TPMergeFiles',paths)
        check('Unicode/spaced paths with duplicate basenames merge in order',merged.Content.Text.index('FIRST עברית')<merged.Content.Text.index('SECOND English'))
        merged.Close(0)
        doc=fixture('abc');doc.Protect(3)
        try: run('NormalToolkit.ShrinkParenthesesBilingualSilent');refused=False
        except Exception: refused=True
        check('Protected document formatting refused without modification',refused and doc.Content.Text=='abc\r');doc.Close(0)
        large='(English עברית) [מקור source] '*1000;doc=fixture(large);started=time.monotonic()
        for proc in ('ShrinkParenthesesBilingualSilent','ShrinkSquareBracketsBilingualSilent','GrowParenthesesBilingualSilent','IncreaseSquareBracketsBilingualSilent'):run('NormalToolkit.'+proc)
        check('Large mixed-script document preserves text and sizes',doc.Content.Text==large+'\r' and doc.Range(0,14).Font.Size==14,characters=len(large),seconds=round(time.monotonic()-started,2));doc.Close(0)
    if args.all_dialogs:
        for dialog in ('citation','square','nikud','cantillation','gematria','summary','help','footnotes','combine','arrange'):
            exercise_dialog(dialog)
    check('Source template bytes unchanged by runtime tests',digest(copy)==digest(artifact))
except Exception as exc:
    report['error']=str(exc)
    write_json(report_path,report)
    raise
finally:
    try:
        for doc in list(word.Documents):doc.Close(0)
        if addin is not None:addin.Installed=False
        word.Options.DefaultHighlightColorIndex=prior_highlight
        word.ScreenUpdating=prior_screen
        word.Quit(0)
    except Exception: pass
    word=addin=None;gc.collect()
    write_json(report_path,report)
