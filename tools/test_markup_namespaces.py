"""Prevent a well-formed ZIP/XML package that Word rejects as corrupted."""
import xml.etree.ElementTree as ET
from project import clean_settings, validate_markup_namespaces, ROOT, write_json

xml = b'''<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
 xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
 xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 mc:Ignorable="w14 w16du"><w:attachedTemplate r:id="rId1"/><w:zoom w:percent="100"/></w:settings>'''

checks = {}
clean = clean_settings(xml)
validate_markup_namespaces(clean, 'settings')
checks['mc_prefixes_preserved'] = b'xmlns:w14=' in clean and b'xmlns:w16du=' in clean
checks['attached_template_removed'] = b'attachedTemplate' not in clean
checks['other_settings_preserved'] = b'w:percent="100"' in clean
checks['repeat_cleanup_stable'] = clean_settings(clean) == clean

def rejected(data):
    try:
        validate_markup_namespaces(data, 'test')
    except ValueError:
        return True
    return False

checks['previous_elementtree_corruption_rejected'] = rejected(ET.tostring(ET.fromstring(xml)))
checks['undeclared_prefix_rejected'] = rejected(xml.replace(b'w14 w16du', b'missing'))
checks['malformed_xml_rejected'] = rejected(b'<broken>')
checks['nested_namespace_scopes_supported'] = not rejected(b'''<a xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><b xmlns:x="urn:test" mc:Ignorable="x"/></a>''')
checks['out_of_scope_namespace_rejected'] = rejected(b'''<a xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><b xmlns:x="urn:test"/><c mc:Ignorable="x"/></a>''')
assert all(checks.values()), checks
write_json(ROOT / 'build/markup-namespace-test-results.json', {'status': 'PASS', 'checks': checks})
print('PASS:', len(checks), 'Word markup namespace regression checks.')
