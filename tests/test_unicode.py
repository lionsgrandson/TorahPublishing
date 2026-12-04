import re
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
import xml.etree.ElementTree as ET
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from project import ROOT, source_modules, comparable_code
from build_word import stage_imports


class UnicodeTests(unittest.TestCase):
    def test_vbe_identifier_autocase_does_not_hide_string_changes(self):
        self.assertEqual(comparable_code('doc.Font.Size = 9'), comparable_code('doc.font.Size = 9'))
        self.assertNotEqual(comparable_code('x = "Home Tab"'), comparable_code('x = "home tab"'))
        self.assertNotEqual(comparable_code('ChrW(1502)'), comparable_code('ChrW(1503)'))
    def test_every_vbe_import_is_ascii_and_crlf(self):
        with TemporaryDirectory() as temp:
            stage_imports(Path(temp))
            for path in Path(temp).iterdir():
                if path.suffix in ('.bas', '.cls', '.frm'):
                    raw = path.read_bytes()
                    self.assertTrue(raw.isascii(), path.name)
                    self.assertNotIn(b'\n', raw.replace(b'\r\n', b''), path.name)

    def test_no_ansi_dialogs_or_damaged_executable_strings(self):
        for name, code in source_modules().items():
            for line in code.splitlines():
                # Tokenize literals before stripping VBA comments (apostrophes can be in strings).
                tokens = re.findall(r'"(?:""|[^"])*"|\'.*|[^"\']+', line)
                executable = ''.join(t for t in tokens if not t.startswith("'"))
                self.assertNotRegex(executable, r'(?i)\b(?:MsgBox|InputBox|MessageBoxA|SendKeys)\b', name)
                for literal in re.findall(r'"(?:""|[^"])*"', executable):
                    self.assertNotIn('??', literal, name)

    def test_authoritative_citation_wording_has_exact_codepoints(self):
        code = source_modules()['ToolkitCore.bas']
        body = re.search(r'Public Function TPCitationStyleName\(\).*?End Function', code, re.S)[0]
        values = re.findall(r'ChrW\((\d+)\)|"( )"', body)
        decoded = ''.join(chr(int(number)) if number else space for number, space in values)
        self.assertEqual(decoded, '\u05de\u05e8\u05d0\u05d4 \u05de\u05e7\u05d5\u05dd')
        self.assertIn('msg = TPCitationCompletionMessage()', source_modules()['NormalToolkit.bas'])

    def test_win32_declarations_preserve_pointer_width_and_unicode(self):
        code = source_modules()['ToolkitCore.bas']
        self.assertIn('Declare PtrSafe Function TPMessageBoxW', code)
        self.assertIn('ByVal owner As LongPtr, ByVal text As LongPtr, ByVal caption As LongPtr', code)
        self.assertIn('StrPtr(prompt), StrPtr(title)', code)
        self.assertIn('#Else', code)

    def test_ribbon_controls_and_unicode_labels_preserved(self):
        tree = ET.parse(ROOT / 'source/ribbon/customUI.xml')
        counts = {kind: sum(n.tag.endswith('}' + kind) for n in tree.iter()) for kind in ('button', 'menu', 'tab')}
        self.assertEqual(counts, {'button': 25, 'menu': 1, 'tab': 1})
        self.assertTrue(any('\u05d0' <= ch <= '\u05ea' for n in tree.iter() for ch in n.get('label', '')))


if __name__ == '__main__':
    unittest.main()
