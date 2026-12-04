"""Source verification and deterministic OOXML assembly. Does not execute VBA."""
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED, ZIP_STORED
import hashlib
import io
import json
import re
import xml.etree.ElementTree as ET
from xml.dom import minidom
import olefile
from oletools.olevba import VBA_Parser

ROOT = Path(__file__).resolve().parents[1]

# Exact reviewed frmFileOrder layout only. MS-OFORMS alignment/string padding
# is undefined and may be rewritten from memory by Word during native import.
# https://learn.microsoft.com/openspecs/office_file_formats/ms-oforms/622ed335-0723-4491-b271-e4767d7453e3
# Hash all meaningful bytes after clearing ONLY the documented padding offsets.
# A changed layout/property is not recognized and still fails strict comparison.
FORM_PADDING = {
    'f': (247, (86, 116, 117, 118, 158),
          '4dbc233a1f783dc426810d9c15da4976e2ee9c89057b4a37bdf8c43bdd7206d3'),
    'o': (208, (19, 50, 51, 73, 74, 75, 106, 107, 127, 158, 159, 175, 206, 207),
          '2dce34517b3fffcadcd652c51d433e922fbc34bd0bea06cb332963466dd37d7f')
}


def canonical_designer_stream(form, stream, data):
    if form != 'frmFileOrder' or stream not in FORM_PADDING:
        return data
    size, offsets, expected_hash = FORM_PADDING[stream]
    if len(data) != size:
        return data
    canonical = bytearray(data)
    for offset in offsets:
        canonical[offset] = 0
    if hashlib.sha256(canonical).hexdigest() != expected_hash:
        return data
    return bytes(canonical)


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def source_code(text):
    if 'Attribute VB_Name' in text:
        text = text[text.index('Attribute VB_Name'):]
    text = re.sub(r'(?m)^Attribute[^\r\n]*(?:\r?\n)?', '', text)
    return '\n'.join(line.rstrip() for line in text.replace('\r\n', '\n').splitlines() if line.strip())


def comparable_code(text):
    # VBE autocases identifiers across components when declarations are imported.
    # VBA identifiers are case-insensitive; literal strings and comments are not
    # normalized. Never case-fold the entire source (that could hide UI/data edits).
    return re.sub(r'"(?:""|[^"])*"|\'[^\n]*|[A-Za-z_][A-Za-z_0-9]*',
                  lambda match: match[0] if match[0].startswith(('"', "'")) else match[0].lower(), text)


def source_modules():
    return {p.name: source_code(p.read_text(encoding='utf-8'))
            for folder in ('source/vba', 'source/forms')
            for p in (ROOT / folder).iterdir() if p.suffix in ('.bas', '.cls', '.frm')}


def manual_bundle():
    modules = source_modules()
    names = ['ToolkitConfig.bas'] + sorted(n for n in modules if n.endswith('.bas') and n != 'ToolkitConfig.bas')
    pieces = [re.sub(r'(?im)^Option Explicit\s*$', '', modules[n]).strip() for n in names]
    names_found = re.findall(r'(?im)^\s*(?:(?:Public|Private|Friend|Static)\s+)?(?:Sub|Function)\s+(\w+)', '\n'.join(pieces))
    if len({n.lower() for n in names_found}) != len(names_found):
        raise ValueError('Duplicate procedures prevent a safe manual import bundle.')
    if modules['ThisDocument.cls']:
        raise ValueError('Manual bundle requires explicit handling of nonempty ThisDocument.')
    # Legacy NormalToolkit uses implicit variables. Do not add Option Explicit to it.
    # This changes import organization only, not the procedures or their statements.
    return 'Attribute VB_Name = "ToolkitAll"\n' + '\n\n'.join(pieces) + '\n'


def validate_markup_namespaces(data, name):
    """MC attributes contain prefix strings that ElementTree cannot preserve."""
    pending = []
    scopes = []
    mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    try:
        for event, value in ET.iterparse(io.BytesIO(data), events=('start-ns', 'start', 'end')):
            if event == 'start-ns':
                pending.append(value)
            elif event == 'start':
                scope = dict(scopes[-1]) if scopes else {'xml': 'http://www.w3.org/XML/1998/namespace'}
                scope.update(pending)
                pending.clear()
                scopes.append(scope)
                for attribute in ('Ignorable', 'MustUnderstand', 'ProcessContent', 'PreserveElements', 'PreserveAttributes'):
                    for token in value.get('{%s}%s' % (mc, attribute), '').split():
                        prefix = token.split(':', 1)[0]
                        if prefix not in scope:
                            raise ValueError('Undefined markup-compatibility prefix ' + prefix + ' in ' + name)
            else:
                scopes.pop()
    except ET.ParseError as exc:
        raise ValueError('Invalid package XML: ' + name) from exc


def clean_settings(data):
    # Keep namespace declarations, including ones referenced only in mc:Ignorable.
    # ElementTree rewrites prefixes/drops unused declarations, corrupting Word's MC.
    document = minidom.parseString(data)
    root = document.documentElement
    for node in list(root.childNodes):
        if node.namespaceURI == 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' and node.localName == 'attachedTemplate':
            root.removeChild(node)
            node.unlink()
    result = document.toxml(encoding='utf-8')
    document.unlink()
    validate_markup_namespaces(result, 'word/settings.xml')
    return result


# Keep the earlier public helper names for existing packaging tests/callers.
def validate_ignorable_prefixes(xml_bytes, part_name):
    try:
        validate_markup_namespaces(xml_bytes, part_name)
    except ValueError as exc:
        raise ValueError('Unbound mc:Ignorable namespace prefix: ' + str(exc)) from exc


remove_attached_template = clean_settings


def verify_template(path):
    path = Path(path)
    parser = VBA_Parser(str(path))
    try:
        actual = {name: source_code(code) for _, _, name, code in parser.extract_macros()}
    finally:
        parser.close()
    expected = source_modules()
    mode = 'individual-modules'
    if {n: comparable_code(c) for n, c in actual.items()} != {n: comparable_code(c) for n, c in expected.items()}:
        mismatches = sorted(n for n in actual.keys() | expected.keys()
                            if comparable_code(actual.get(n, '')) != comparable_code(expected.get(n, '')) or n not in actual or n not in expected)
        raise ValueError('Template VBA differs from repository source: ' + ', '.join(mismatches))
    with ZipFile(path) as z:
        if len(z.namelist()) != len(set(z.namelist())) or z.testzip() is not None:
            raise ValueError('Invalid or ambiguous template ZIP package.')
        if any(z.getinfo(n).compress_type != ZIP_STORED for n in z.namelist() if n.startswith('customUI/')):
            raise ValueError('Ribbon resources must be stored without ZIP compression for Word compatibility.')
        if z.read('customUI/customUI.xml') != (ROOT / 'source/ribbon/customUI.xml').read_bytes():
            raise ValueError('Ribbon differs from repository source.')
        if z.read('customUI/images/publisher-logo.png') != (ROOT / 'source/assets/publisher-logo.png').read_bytes():
            raise ValueError('Ribbon logo differs from repository source.')
        image_relationships = minidom.parseString(z.read('customUI/_rels/customUI.xml.rels'))
        try:
            if image_relationships.documentElement.tagName != 'Relationships' or image_relationships.documentElement.namespaceURI != 'http://schemas.openxmlformats.org/package/2006/relationships':
                raise ValueError('Ribbon image relationships require the Office-compatible default namespace.')
        finally:
            image_relationships.unlink()
        with olefile.OleFileIO(io.BytesIO(z.read('word/vbaProject.bin'))) as project:
            for form in ('UserForm1', 'UserForm2', 'frmFileOrder'):
                raw = (ROOT / 'source/forms' / (form + '.frx')).read_bytes()
                with olefile.OleFileIO(io.BytesIO(raw[24:])) as resource:
                    for stream in ('f', 'o'):
                        expected_data = canonical_designer_stream(form, stream, resource.openstream(stream).read())
                        actual_data = canonical_designer_stream(form, stream, project.openstream([form, stream]).read())
                        if expected_data != actual_data:
                            raise ValueError('Form designer differs from source: ' + form + '/' + stream)
        for name in z.namelist():
            if name.endswith(('.xml', '.rels')):
                validate_markup_namespaces(z.read(name), name)
            if name.endswith('.rels') and any(r.get('TargetMode') == 'External' for r in ET.fromstring(z.read(name))):
                raise ValueError('External package relationship must be reviewed: ' + name)
    return {'sha256': digest(path), 'modules': len(actual), 'sourceVerified': True,
            'designerResourcesVerified': True, 'buildMode': mode,
            'designerComparison': 'Exact meaningful bytes; only hash-bound MS-OFORMS padding is canonicalized.'}


def finalize_template(input_path, output_path):
    relns = 'http://schemas.openxmlformats.org/package/2006/relationships'
    ctns = 'http://schemas.openxmlformats.org/package/2006/content-types'
    with ZipFile(input_path) as z:
        parts = {n: z.read(n) for n in z.namelist() if not n.startswith(('customUI/', 'docProps/'))}
    # Remove uninitialized padding from form serialization without altering VBA
    # source/P-code or any form property. Unrecognized layouts are untouched.
    if 'word/vbaProject.bin' in parts:
        binary = io.BytesIO(parts['word/vbaProject.bin'])
        with olefile.OleFileIO(binary, write_mode=True) as project:
            for form in ('UserForm1', 'UserForm2', 'frmFileOrder'):
                for stream in ('f', 'o'):
                    data = project.openstream([form, stream]).read()
                    canonical = canonical_designer_stream(form, stream, data)
                    if canonical != data:
                        project.write_stream([form, stream], canonical)
        parts['word/vbaProject.bin'] = binary.getvalue()
    # A new Word template may retain the developer profile's attached-template path.
    # Keep the public artifact self-contained and omit personal document properties.
    for name in list(parts):
        if name.endswith('.rels'):
            tree = ET.fromstring(parts[name])
            for node in list(tree):
                if node.get('TargetMode') == 'External' or 'docProps/' in node.get('Target', '') or node.get('Type', '').endswith('ui/extensibility'):
                    tree.remove(node)
            parts[name] = ET.tostring(tree, encoding='utf-8', xml_declaration=True)
    if 'word/settings.xml' in parts:
        parts['word/settings.xml'] = clean_settings(parts['word/settings.xml'])
    rels = ET.fromstring(parts['_rels/.rels'])
    ET.SubElement(rels, '{%s}Relationship' % relns, {'Id': 'TorahPublishingRibbon',
                  'Type': 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility',
                  'Target': 'customUI/customUI.xml'})
    parts['_rels/.rels'] = ET.tostring(rels, encoding='utf-8', xml_declaration=True)
    types = ET.fromstring(parts['[Content_Types].xml'])
    for node in list(types):
        if node.get('PartName', '').startswith(('/customUI/', '/docProps/')):
            types.remove(node)
    ET.SubElement(types, '{%s}Override' % ctns, {'PartName': '/customUI/customUI.xml', 'ContentType': 'application/xml'})
    if not any(n.get('Extension') == 'png' for n in types):
        ET.SubElement(types, '{%s}Default' % ctns, {'Extension': 'png', 'ContentType': 'image/png'})
    parts['[Content_Types].xml'] = ET.tostring(types, encoding='utf-8', xml_declaration=True)
    parts['customUI/customUI.xml'] = (ROOT / 'source/ribbon/customUI.xml').read_bytes()
    parts['customUI/images/publisher-logo.png'] = (ROOT / 'source/assets/publisher-logo.png').read_bytes()
    # Keep the default namespace used by Office's customUI relationship writer.
    # Ribbon resource ZIP compression is handled separately below.
    parts['customUI/_rels/customUI.xml.rels'] = (
        '<?xml version="1.0" encoding="utf-8"?>\n'
        '<Relationships xmlns="' + relns + '"><Relationship Id="PublisherLogo" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
        'Target="images/publisher-logo.png" /></Relationships>').encode('utf-8')
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_path, 'w', compression=ZIP_DEFLATED, compresslevel=9) as z:
        for name, data in sorted(parts.items()):
            item = ZipInfo(name, (1980, 1, 1, 0, 0, 0))
            item.compress_type = ZIP_STORED if name.startswith('customUI/') else ZIP_DEFLATED
            item.external_attr = 0o100644 << 16
            # On the tested Word build, deflating these exact Ribbon resources
            # silently hid the tab while storing them restored it. Preserve the
            # tested Office package form independently of generic ZIP validity.
            z.writestr(item, data, compress_type=item.compress_type,
                       compresslevel=9 if item.compress_type == ZIP_DEFLATED else None)
    return verify_template(output_path)


def source_manifest():
    folders = ('source', 'installer', 'tools', 'tests', 'signpath', 'signing', '.github')
    paths = [p for folder in folders for p in (ROOT / folder).rglob('*')
             if p.is_file() and '__pycache__' not in p.parts]
    paths += [ROOT / p for p in ('VERSION', 'RELEASE.json', 'PUBLICATION_APPROVAL.json', 'CODE_SIGNING_POLICY.md', 'requirements-build.txt', 'requirements-build.lock', 'global.json')]
    paths += list(ROOT.glob('*.md')) + list(ROOT.glob('*.json')) + [ROOT / 'LICENSE']
    return {p.relative_to(ROOT).as_posix(): digest(p) for p in sorted(set(paths)) if p.exists()}


def write_json(path, value):
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(json.dumps(value, indent=2) + '\n', encoding='utf-8')
