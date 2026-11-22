"""Regress the invalid mc:Ignorable prefixes seen in the November 2026 distribution."""
from pathlib import Path
import sys
import unittest
from xml.dom import minidom

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from project import remove_attached_template, validate_ignorable_prefixes

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'


class WordMarkupNamespaceTests(unittest.TestCase):
    def test_rejects_undeclared_ignorable_prefix(self):
        broken = ('<ns0:settings xmlns:ns0="' + W + '" xmlns:mc="' + MC +
                  '" xmlns:ns5="' + W15 +
                  '" mc:Ignorable="w14 w15"><ns5:chartTrackingRefBased/></ns0:settings>').encode()
        with self.assertRaisesRegex(ValueError, 'Unbound mc:Ignorable namespace prefix'):
            validate_ignorable_prefixes(broken, 'word/settings.xml')

    def test_keeps_ignorable_namespace_and_removes_only_attached_template(self):
        good = ('<w:settings xmlns:w="' + W + '" xmlns:mc="' + MC +
                '" xmlns:w15="' + W15 +
                '" mc:Ignorable="w15"><w:attachedTemplate w:val="file:///private/template.dotm"/>' +
                '<w15:chartTrackingRefBased/></w:settings>').encode()
        corrected = remove_attached_template(good)
        self.assertNotIn(b'attachedTemplate', corrected)
        self.assertIn(b'xmlns:w15=', corrected)
        self.assertIn(b'mc:Ignorable="w15"', corrected)
        validate_ignorable_prefixes(corrected, 'word/settings.xml')
        dom = minidom.parseString(corrected)
        self.assertEqual(dom.documentElement.getAttributeNS(MC, 'Ignorable'), 'w15')
        dom.unlink()


if __name__ == '__main__':
    unittest.main()
