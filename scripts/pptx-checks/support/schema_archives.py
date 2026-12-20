"""Resolve schema imports only from the installed archives and the supplied ISO edition."""
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from hashlib import sha256

from lxml import etree as xml

class _Files(xml.Resolver):
    def __init__(self, members):
        self.members = members

    def resolve(self, url, identifier, context):
        if url not in self.members:
            raise ValueError(f'Unknown schema import {url}')
        return self.resolve_string(self.members[url], context, base_url=url)

class Schemas:
    def __init__(self, installed, alternate, family):
        self.archives = {}
        self.profiles = {}
        label = {'S': 'Strict', 'T': 'Transitional'}[family]
        with ZipFile(installed / 'W3C-XMLSchema.zip') as archive:
            namespace = archive.read('xml.xsd')
        for edition, location in [('E', installed), ('I', alternate)]:
            path = location / f'OfficeOpenXML-XMLSchema-{label}.zip'
            data = path.read_bytes()
            self.archives[edition + family] = sha256(data).hexdigest()
            docs = {'xml.xsd': namespace}
            with ZipFile(BytesIO(data)) as archive:
                for part in archive.namelist():
                    if not part.endswith('.xsd') or Path(part).name != part:
                        continue
                    raw = archive.read(part).replace(
                        b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>',
                        b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>')
                    # The unmodified Strict archive supplies 'off' on three
                    # boolean declarations. Only the local validator sees false.
                    if family == 'S' and part == 'wml.xsd':
                        raw = raw.replace(b'type="s:ST_OnOff" use="optional" default="off"',
                                          b'type="s:ST_OnOff" use="optional" default="false"')
                    docs[part] = raw
            parser = xml.XMLParser(resolve_entities=False, no_network=True)
            parser.resolvers.add(_Files(docs))
            self.profiles[edition] = (parser, docs)

    def compile(self, edition, filename):
        parser, docs = self.profiles[edition]
        root = xml.fromstring(docs[filename], parser, base_url=filename)
        return '{' + root.get('targetNamespace') + '}', xml.XMLSchema(root)
