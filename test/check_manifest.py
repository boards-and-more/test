from html.parser import HTMLParser
from pathlib import Path
import re
import struct
import sys
from urllib.parse import urlsplit
from uuid import UUID
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parents[1]
PUBLIC = ROOT / 'public'
NS = {
    'a': 'http://schemas.microsoft.com/office/appforoffice/1.1',
    'v': 'http://schemas.microsoft.com/office/mailappversionoverrides',
    'bt': 'http://schemas.microsoft.com/office/officeappbasictypes/1.0',
}
TYPE = '{http://www.w3.org/2001/XMLSchema-instance}type'
CDN = 'https://officeapis.public.onecdn.static.microsoft/1/office.js'
MANIFEST = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / 'dist' / 'manifest.xml'
assert MANIFEST.is_file(), f'{MANIFEST} fehlt: zuerst node tools/build-manifest.mjs <freigegebene-HTTPS-Basis-URL> ausführen.'


class Resources(HTMLParser):
    def __init__(self):
        super().__init__()
        self.urls = []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        key = {'script': 'src', 'link': 'href'}.get(tag)
        if key:
            self.urls.append(attrs[key])


app = ET.parse(MANIFEST).getroot()
assert app.tag == f'{{{NS["a"]}}}OfficeApp' and app.attrib[TYPE] == 'MailApp'
assert UUID(app.findtext('a:Id', namespaces=NS)) == UUID('7f2df0ed-3e4d-4413-8df6-91ab14b89541')
assert app.findtext('a:Version', namespaces=NS) == '1.0.0.2'
assert app.findtext('a:Permissions', namespaces=NS) == 'ReadItem'
assert app.findtext('a:DefaultLocale', namespaces=NS) == 'en-US'
assert app.find('a:DisplayName', NS).attrib['DefaultValue'] == 'Product Reply Assistant'
assert app.find('a:Requirements/a:Sets/a:Set', NS).attrib == {'Name': 'Mailbox', 'MinVersion': '1.9'}
assert app.find('a:Rule', NS).attrib == {TYPE: 'ItemIs', 'ItemType': 'Message', 'FormType': 'Read'}
form = app.find('a:FormSettings/a:Form', NS)
assert form.attrib[TYPE] == 'ItemRead'
legacy = form.find('a:DesktopSettings/a:SourceLocation', NS).attrib['DefaultValue']
override = app.find('v:VersionOverrides', NS)
assert override.attrib[TYPE] == 'VersionOverridesV1_0'
assert override.find('v:Requirements/bt:Sets', NS).attrib['DefaultMinVersion'] == '1.9'
assert override.find('v:Requirements/bt:Sets/bt:Set', NS).attrib['Name'] == 'Mailbox'
desktop = override.find('v:Hosts/v:Host/v:DesktopFormFactor', NS)
surface, = override.findall('.//v:ExtensionPoint', NS)
assert surface.attrib[TYPE] == 'MessageReadCommandSurface'
control, = surface.findall('.//v:Control', NS)
assert control.attrib[TYPE] == 'Button'
action, = control.findall('v:Action', NS)
assert action.attrib[TYPE] == 'ShowTaskpane'
assert not override.findall('.//v:SupportsPinning', NS)
resources = override.find('v:Resources', NS)
by_id = {node.attrib['id']: node for node in resources.iter() if 'id' in node.attrib}
assert len(by_id) == sum('id' in node.attrib for node in resources.iter())
assert all(node.attrib['resid'] in by_id for node in override.iter() if 'resid' in node.attrib)
assert by_id[control.find('v:Label', NS).attrib['resid']].attrib['DefaultValue'] == 'Prepare product reply'
pane = by_id[action.find('v:SourceLocation', NS).attrib['resid']].attrib['DefaultValue']
commands = by_id[desktop.find('v:FunctionFile', NS).attrib['resid']].attrib['DefaultValue']
assert legacy == pane and pane.endswith('/taskpane.html'), pane
BASE = pane[:-len('taskpane.html')]
base = urlsplit(BASE)
assert base.scheme == 'https' and base.hostname and '.' in base.hostname, BASE
assert base.hostname != 'localhost' and not base.hostname.endswith('.localhost'), BASE
assert not re.fullmatch(r'[0-9.]+|[0-9a-fA-F:]+', base.hostname), BASE
assert commands == BASE + 'commands.html', commands
assert '{{' not in MANIFEST.read_text(encoding='utf-8')

for node in app.iter():
    value = node.attrib.get('DefaultValue', '')
    if not value.startswith('https://'):
        continue
    url = urlsplit(value)
    assert value.startswith(BASE) and not url.query and not url.fragment, value
    file = PUBLIC / value[len(BASE):]
    assert file.is_file(), file
    if file.suffix == '.png':
        data = file.read_bytes()
        size = int(file.stem)
        assert data.startswith(b'\x89PNG\r\n\x1a\n') and struct.unpack('!II', data[16:24]) == (size, size), file
    elif file.suffix == '.html':
        parser = Resources()
        html = file.read_text(encoding='utf-8')
        assert '<html lang="en">' in html, file
        assert not re.search(r'<script(?![^>]*\bsrc=)|\sstyle=|\son[a-z]+=', html), f'{file}: inline script/style/handler'
        parser.feed(html)
        assert parser.urls.count(CDN) == 1, parser.urls
        for ref in parser.urls:
            assert ref == CDN or (ref.startswith('./') and (file.parent / ref).is_file()), ref

icons = control.findall('v:Icon/bt:Image', NS)
assert [icon.attrib['size'] for icon in icons] == ['16', '32', '80']
for icon in icons:
    assert by_id[icon.attrib['resid']].attrib['DefaultValue'].endswith(f'/{icon.attrib["size"]}.png')
for module in PUBLIC.glob('*.mjs'):
    text = module.read_text(encoding='utf-8')
    for ref in re.findall(r"""from\s+['"]([^'"]+)['"]""", text):
        assert ref.startswith('./') and (module.parent / ref).is_file(), (module, ref)
    assert not re.search(r'\b(?:displayReplyAllForm(?:Async)?|sendAsync|saveAsync|XMLHttpRequest|sendBeacon|innerHTML)\b', text), module

print(f'OK ({BASE}): XML-Lesebefehl, ReadItem, Mailbox 1.9, Ressourcen, Icons und unerlaubte APIs geprüft.')
