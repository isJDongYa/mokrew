#!/usr/bin/env python3
"""Build compact PPTX relationship witnesses from known test1 donor parts."""
import argparse
import re
from pathlib import Path, PurePosixPath
from posixpath import relpath
from struct import pack
import subprocess
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006'
STRICT_OFFICE = 'http://purl.oclc.org/ooxml/officeDocument'
DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006'
STRICT_DRAWING = 'http://purl.oclc.org/ooxml/drawingml'
PML = 'http://schemas.openxmlformats.org/presentationml/2006/main'
STRICT_PML = 'http://purl.oclc.org/ooxml/presentationml/main'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
CT = '{http://schemas.openxmlformats.org/package/2006/content-types}'
PRESENTATION = 'ppt/presentation.xml'
SLIDE = 'ppt/slides/slide1.xml'
PRES_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.'
DRAW_MIME = 'application/vnd.openxmlformats-officedocument.drawingml.'
BASE_MIME = 'application/vnd.openxmlformats-officedocument.'
WITNESS = 'https://relationships.example.invalid/'
STRICT_NAMES = {
    PML: STRICT_PML,
    DRAWING: STRICT_DRAWING,
    OFFICE + '/relationships': STRICT_OFFICE + '/relationships',
    OFFICE + '/custom-properties': STRICT_OFFICE + '/customProperties',
    OFFICE + '/extended-properties': STRICT_OFFICE + '/extendedProperties',
    OFFICE + '/docPropsVTypes': STRICT_OFFICE + '/docPropsVTypes',
    OFFICE + '/customXml': STRICT_OFFICE + '/customXmlDataProps',
}


def strict_markup(data):
    for source, target in STRICT_NAMES.items():
        data = data.replace(source.encode(), target.encode())
    return data


def archive(path):
    with ZipFile(path) as source:
        return {entry: source.read(entry) for entry in source.namelist() if not entry.endswith('/')}


class Deck:
    def __init__(self, parts, office):
        self.parts = parts.copy()
        self.office = office

    def element(self, path):
        return ET.fromstring(self.parts[path])

    def copy(self, donor, part, mime, *, name=None, strict=False):
        payload = strict_markup(donor[part]) if strict else donor[part]
        self.add(name or part, mime, payload)

    def add(self, path, mime, payload):
        self.parts[path] = payload.encode() if isinstance(payload, str) else payload
        if mime:
            types = self.element('[Content_Types].xml')
            marker = '/' + path
            for old in types.findall(CT + 'Override'):
                if old.get('PartName') == marker:
                    types.remove(old)
            ET.SubElement(types, CT + 'Override', {'PartName': marker, 'ContentType': mime})
            self.parts['[Content_Types].xml'] = ET.tostring(types, encoding='utf-8', xml_declaration=True)

    def edge(self, owner, name, identifier, target, *, mode='Internal', uri=None):
        root = '_rels/.rels'
        if owner:
            path = PurePosixPath(owner)
            root = str(path.parent / '_rels' / (path.name + '.rels'))
        relationships = self.element(root) if root in self.parts else ET.Element(REL + 'Relationships')
        if mode == 'Internal':
            assert target in self.parts, target
            target = relpath(target, str(PurePosixPath(owner).parent) if owner else '.')
        attributes = {'Id': identifier, 'Type': uri or self.office + '/relationships/' + name, 'Target': target}
        if mode == 'External':
            attributes['TargetMode'] = mode
        assert identifier not in [relation.get('Id') for relation in relationships], (owner, identifier)
        ET.SubElement(relationships, REL + 'Relationship', attributes)
        self.parts[root] = ET.tostring(relationships, encoding='utf-8', xml_declaration=True)

    def replace_uri(self, owner_rel, old_type, new_type):
        root = self.element(owner_rel)
        existing = [node for node in root if node.get('Type') == old_type]
        assert len(existing) == 1, (owner_rel, old_type)
        existing[0].set('Type', new_type)
        self.parts[owner_rel] = ET.tostring(root, encoding='utf-8', xml_declaration=True)

    def insert(self, part, marker, content):
        source = self.parts[part].decode('utf-8')
        assert source.count(marker) == 1, (part, marker)
        self.parts[part] = source.replace(marker, content + marker, 1).encode()

    def write(self, path):
        with ZipFile(path, 'w', ZIP_DEFLATED) as output:
            for name, data in sorted(self.parts.items()):
                entry = ZipInfo(name, (2026, 12, 5, 0, 0, 0))
                entry.compress_type = ZIP_DEFLATED
                output.writestr(entry, data)


def record_custom_xml(deck, owner, strict):
    properties_namespace = deck.office + ('/customXmlDataProps' if strict else '/customXml')
    data = 'customXml/relationship-witness.xml'
    prop = 'customXml/relationship-properties.xml'
    deck.add(data, 'application/xml',
             '<observations xmlns="urn:test1:relationship-witness"><name>Rain gauge</name></observations>')
    deck.add(prop, BASE_MIME + 'customXmlProperties+xml',
             f'<ds:datastoreItem xmlns:ds="{properties_namespace}"'
             ' ds:itemID="{D146C034-2992-4FF0-98C3-E444B078700F}"><ds:schemaRefs>'
             '<ds:schemaRef ds:uri="urn:test1:relationship-witness"/>'
             '</ds:schemaRefs></ds:datastoreItem>')
    deck.edge(owner, 'customXml', 'rRelationshipData', data)
    deck.edge(data, 'customXmlProps', 'rDataProperties', prop)


def strict_metadata(decks):
    deck = Deck(decks(37), STRICT_OFFICE)
    relationship = STRICT_OFFICE + '/relationships/'
    reference_ns = f'xmlns:r="{relationship.removesuffix("/")}"'
    deck.replace_uri('_rels/.rels', relationship + 'extended-properties', relationship + 'extendedProperties')
    deck.copy(decks(41), 'docProps/custom.xml', BASE_MIME + 'custom-properties+xml', strict=True)
    deck.edge('', 'customProperties', 'rProperties', 'docProps/custom.xml')
    deck.copy(decks(31), 'docProps/thumbnail.jpeg', 'image/jpeg')
    deck.edge('', 'metadata/thumbnail', 'rThumbnail', 'docProps/thumbnail.jpeg')

    for kind, owner, source, donor in [
        ('commentAuthors', PRESENTATION, 'ppt/review-roster.xml', 52),
        ('comments', SLIDE, 'ppt/comments/legacy-checks.xml', 52),
        ('viewProps', PRESENTATION, 'ppt/viewProps.xml', 41),
        ('slideUpdateInfo', SLIDE, 'ppt/slideUpdateInfo/slideUpdateInfo1.xml', 41),
        ('tags', SLIDE, 'ppt/tags/tag2.xml', 41),
        ('handoutMaster', PRESENTATION, 'ppt/handoutMasters/handoutMaster1.xml', 42),
    ]:
        deck.copy(decks(donor), source, PRES_MIME + kind + '+xml', strict=True)
        deck.edge(owner, kind, 'r_' + kind, source)
    deck.insert(PRESENTATION, '<p:sldIdLst>', f'<p:handoutMasterIdLst><p:handoutMasterId {reference_ns}'
                ' r:id="r_handoutMaster"/></p:handoutMasterIdLst>')
    deck.edge('ppt/handoutMasters/handoutMaster1.xml', 'theme', 'rTheme', 'ppt/theme/theme1.xml')
    deck.edge('ppt/slideUpdateInfo/slideUpdateInfo1.xml', 'slideUpdateUrl', 'rServer',
              '../shared/relationship-reference.pptx#state', mode='External')
    deck.insert(SLIDE, '<p:extLst>', '<p:custDataLst>'
                f'<p:tags {reference_ns} r:id="r_tags"/></p:custDataLst>')
    path = 'ppt/theme/harborSunset.xml'
    deck.copy(decks(41), path, BASE_MIME + 'themeOverride+xml', strict=True)
    deck.edge('ppt/slides/slide2.xml', 'themeOverride', 'rSlideTheme', path)
    view = deck.parts['ppt/viewProps.xml'].decode()
    deck.parts['ppt/viewProps.xml'] = view.replace('sz="15620"', 'sz="15.62%"').replace('sz="94660"', 'sz="94.66%"').encode()
    printer = 'ppt/printerSettings/printerSettings1.bin'
    deck.copy(decks(41), printer, PRES_MIME + 'printerSettings')
    deck.edge(PRESENTATION, 'printerSettings', 'rPrinter', printer)
    font = 'ppt/fonts/metric-bold.fntdata'
    deck.copy(decks(46), font, 'application/x-fontdata')
    deck.edge(PRESENTATION, 'font', 'rFont', font)
    deck.insert(PRESENTATION, '</p:presentation>', '<p:embeddedFontLst><p:embeddedFont>'
                '<p:font typeface="Mokrew Metric Witness"/>' f'<p:bold {reference_ns} r:id="rFont"/>'
                '</p:embeddedFont></p:embeddedFontLst>')
    record_custom_xml(deck, PRESENTATION, strict=True)
    return deck


def add_office_metadata(deck):
    additions = [
        ('customUI/quick-access.xml', '2006/relationships/ui/userCustomization',
         '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">'
         '<ribbon><qat><documentControls><control idMso="PrintPreviewAndPrint" visible="true"/>'
         '</documentControls></qat></ribbon></customUI>'),
        ('customUI/ribbon.xml', '2006/relationships/ui/extensibility',
         '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">'
         '<ribbon><tabs><tab idMso="TabHome" visible="true"/></tabs></ribbon></customUI>'),
        ('customUI/ribbon-v2.xml', '2007/relationships/ui/extensibility',
         '<customUI xmlns="http://schemas.microsoft.com/office/2007/10/customui">'
         '<ribbon><tabs><tab idMso="TabHome" visible="true"/></tabs></ribbon></customUI>'),
        ('docMetadata/LabelInfo.xml', '2020/02/relationships/classificationlabels',
         '<labelList xmlns="http://schemas.microsoft.com/office/2020/mipLabelMetadata">'
         '<label id="2c1cf5c7-f2be-4a60-9056-948abeea4b27" enabled="0" method="Standard"'
         ' siteId="2c1cf5c7-f2be-4a60-9056-948abeea4b27" removed="1"/></labelList>'),
    ]
    for index, (path, uri, markup) in enumerate(additions, 1):
        deck.add(path, 'application/xml', markup)
        deck.edge('', '', f'rOfficeMetadata{index}', path, uri='http://schemas.microsoft.com/office/' + uri)


def transitional_metadata(decks):
    deck = Deck(decks(36), OFFICE)
    deck.add('ppt/relationship-revisions.xml', 'application/vnd.ms-powerpoint.revisioninfo+xml',
             '<p1610:revInfo xmlns:p1610="http://schemas.microsoft.com/office/powerpoint/2015/10/main"/>')
    deck.edge('package/dispatch.xml', 'revisionInfo', 'rRelationshipRevisions', 'ppt/relationship-revisions.xml',
              uri='http://schemas.microsoft.com/office/2015/10/relationships/revisionInfo')
    deck.add('ppt/relationship-changes.xml', 'application/vnd.ms-powerpoint.changesinfo+xml',
             '<pc:chgInfo xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"/>')
    deck.edge('package/dispatch.xml', 'changesInfo', 'rRelationshipChanges', 'ppt/relationship-changes.xml',
              uri='http://schemas.microsoft.com/office/2016/11/relationships/changesInfo')
    record_custom_xml(deck, 'package/dispatch.xml', strict=False)
    add_chart(deck, decks, 'package/hall/inspection.xml', 'package/charts/relationship')
    add_transitional_links(deck)
    add_office_metadata(deck)
    add_webextensions(deck)
    return deck


def presentation_graphic(deck, part, ordinal, label, uri, content, *, height='1524000'):
    pml = STRICT_PML if deck.office == STRICT_OFFICE else PML
    drawing = STRICT_DRAWING if deck.office == STRICT_OFFICE else DRAWING
    deck.insert(part, '</p:spTree>',
                f'<p:graphicFrame xmlns:p="{pml}" xmlns:a="{drawing}/main">'
                f'<p:nvGraphicFramePr><p:cNvPr id="{ordinal}" name="{label}"/>'
                '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                '<p:xfrm><a:off x="6858000" y="1371600"/>'
                f'<a:ext cx="3352800" cy="{height}"/></p:xfrm>'
                f'<a:graphic><a:graphicData uri="{uri}">{content}</a:graphicData></a:graphic></p:graphicFrame>')


def add_chart(deck, decks, owner, source_prefix):
    strict = deck.office == STRICT_OFFICE
    chart = (STRICT_DRAWING if strict else DRAWING) + '/chart'
    r = deck.office + '/relationships'
    part = source_prefix + '/chart.xml'
    target = source_prefix + '/chart-drawings.xml'
    data = source_prefix + '/lagoon-worksheet.xlsx'
    donor = decks(31)
    source = donor['ppt/charts/chart1.xml']
    # The donor serializes two unsigned axis IDs as signed 32-bit values.
    source = source.replace(b'-2068027336', b'2226939960').replace(b'-2113994440', b'2180972856')
    if strict:
        source = strict_markup(source).replace(b'<c:lblOffset val="100"/>', b'<c:lblOffset val="100%"/>')
    deck.add(part, DRAW_MIME + 'chart+xml', source)
    deck.insert(part, '</c:chartSpace>', '<c:userShapes r:id="rChartDrawing"/>')
    drawing = chart.removesuffix('/chart')
    coordinates = (('0.10', '0.16'), ('0.45', '0.34'))
    markers = ''.join(f'<cdr:{tag}><cdr:x>{x}</cdr:x><cdr:y>{y}</cdr:y></cdr:{tag}>'
                      for tag, (x, y) in zip(('from', 'to'), coordinates, strict=True))
    deck.add(target, DRAW_MIME + 'chartshapes+xml',
             f'<c:userShapes xmlns:c="{chart}" xmlns:cdr="{drawing}/chartDrawing" xmlns:a="{drawing}/main">'
             '<cdr:relSizeAnchor>' + markers + '<cdr:sp><cdr:nvSpPr>'
             '<cdr:cNvPr id="1" name="Inspection annotation"/><cdr:cNvSpPr/></cdr:nvSpPr>'
             '<cdr:spPr><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'
             '<a:solidFill><a:srgbClr val="376579"/></a:solidFill></cdr:spPr>'
             '<cdr:txBody><a:bodyPr/><a:p><a:r><a:t>Gauge range</a:t></a:r></a:p></cdr:txBody>'
             '</cdr:sp></cdr:relSizeAnchor></c:userShapes>')
    deck.copy(donor, 'ppt/embeddings/Microsoft_Excel_Sheet1.xlsx',
              BASE_MIME + 'spreadsheetml.sheet', name=data)
    deck.edge(part, 'chartUserShapes', 'rChartDrawing', target)
    deck.edge(part, 'package', 'rId1', data)
    deck.edge(owner, 'chart', 'rChart', part)
    presentation_graphic(deck, owner, 90, 'Water level series', chart,
                         f'<c:chart xmlns:c="{chart}" xmlns:r="{r}" r:id="rChart"/>')


def strict_percentage(match):
    return match[1] + format(int(match[2]) / 1000, 'g').encode() + b'%"'


def add_diagram(deck, decks):
    diagram = STRICT_DRAWING + '/diagram'
    r = STRICT_OFFICE + '/relationships'
    for role, part, suffix in [
        ('diagramData', 'data1.xml', 'Data'),
        ('diagramLayout', 'layout1.xml', 'Layout'),
        ('diagramQuickStyle', 'quickStyle1.xml', 'Style'),
        ('diagramColors', 'colors1.xml', 'Colors'),
    ]:
        path = 'ppt/diagrams/' + part
        data = strict_markup(decks(60)[path])
        if suffix == 'Data':
            data = re.sub(rb'<dgm:extLst><a:ext [^>]*><dsp:dataModelExt [^>]*/></a:ext></dgm:extLst>', b'', data)
        if suffix == 'Colors':
            data = re.sub(rb'(<a:(?:alpha|tint|shade) val=")(\d+)"', strict_percentage, data)
        if suffix == 'Style':
            data = re.sub(rb'<a:scrgbClr[^>]*', lambda match: re.sub(rb'( [rgb]=")(\d+)"',
                          strict_percentage, match[0]), data)
        deck.add(path, DRAW_MIME + 'diagram' + suffix + '+xml', data)
        deck.edge(SLIDE, role, 'r' + suffix, path)
    presentation_graphic(deck, SLIDE, 91, 'Canal inspection workflow', diagram,
                         f'<dgm:relIds xmlns:dgm="{diagram}" xmlns:r="{r}" '
                         'r:dm="rData" r:lo="rLayout" r:qs="rStyle" r:cs="rColors"/>',
                         height='1219200')


def picture_markup(ordinal, name, drawing, r, *, poster=None, link=None, media='', action=''):
    link_markup = f' r:link="{link}"' if link else ''
    embed_markup = f' r:embed="{poster}"' if poster else ''
    return (f'<p:pic xmlns:a="{drawing}" xmlns:r="{r}"><p:nvPicPr><p:cNvPr id="{ordinal}" name="{name}">'
            f'{action}</p:cNvPr><p:cNvPicPr/><p:nvPr>{media}</p:nvPr></p:nvPicPr>'
            f'<p:blipFill><a:blip{embed_markup}{link_markup}/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="4686300" y="4495800"/><a:ext cx="1371600" cy="762000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def add_strict_media(deck, decks):
    drawing = STRICT_DRAWING + '/main'
    r = STRICT_OFFICE + '/relationships'
    owner = 'ppt/slides/slide2.xml'
    for rid, shape, role, part, mime in [
        ('rEmbeddedAudio', 90, 'audio', 'ppt/media/harbor-cue.wav', 'audio/wav'),
        ('rEmbeddedVideo', 91, 'video', 'ppt/media/inspection-original.mp4', 'video/mp4'),
    ]:
        media_tag = 'audioFile' if role == 'audio' else 'videoFile'
        deck.copy(decks(55), part, mime)
        deck.edge(owner, role, rid, part)
        deck.insert(owner, '</p:spTree>', picture_markup(shape, role.title(), drawing, r,
                    poster='R6b01e29b4ac84376', media=f'<a:{media_tag} r:link="{rid}"/>'))
        linked = rid.replace('Embedded', 'Linked')
        deck.edge(owner, role, linked, WITNESS + PurePosixPath(part).name, mode='External')
        deck.insert(owner, '</p:spTree>', picture_markup(shape+10, 'Linked ' + role, drawing, r,
                    poster='R6b01e29b4ac84376', media=f'<a:{media_tag} r:link="{linked}"/>'))
    deck.edge(owner, 'image', 'rLinkedPicture', WITNESS + 'witness-poster.png', mode='External')
    deck.edge(owner, 'hyperlink', 'rInternalHyperlink', SLIDE)
    deck.insert(owner, '</p:spTree>', picture_markup(93, 'Linked image with internal path', drawing, r,
                poster='R6b01e29b4ac84376', link='rLinkedPicture', action='<a:hlinkClick r:id="rInternalHyperlink"/>'))


def add_strict_objects(deck, decks):
    drawing = STRICT_DRAWING + '/main'
    r = STRICT_OFFICE + '/relationships'
    owner = 'ppt/slides/slide2.xml'
    storage = 'ppt/embeddings/incident-archive.bin'
    deck.copy(decks(51), storage, BASE_MIME + 'oleObject')
    deck.edge(owner, 'oleObject', 'rOleLocal', storage)
    deck.edge(owner, 'oleObject', 'rOleLinked', WITNESS + 'linked-sensor.ole', mode='External')
    deck.edge(owner, 'package', 'rWorkbookLinked', WITNESS + 'linked-data.xlsx', mode='External')
    for index, (rid, subtag) in enumerate([('rOleLocal', 'embed'), ('rOleLinked', 'link'), ('rWorkbookLinked', 'link')]):
        preview = picture_markup(index + 110, 'Fallback poster', drawing, r, poster='R6b01e29b4ac84376')
        presentation_graphic(deck, owner, index + 120, 'Static object preview', STRICT_PML + '/ole',
                             f'<p:oleObj xmlns:r="{r}" r:id="{rid}" name="Meter record" progId="Excel.Sheet.12">'
                             f'<p:{subtag}/>{preview}</p:oleObj>')
    control = 'ppt/activeX/relationship-font.xml'
    content = 'ppt/activeX/relationship-font.bin'
    face = b'Arial'
    # MS-OFORMS §2.4.12, IPersistStream StdFont version, charset, flags, weight, height, name.
    deck.add(content, 'application/vnd.ms-office.activeX', pack('<BhBhIB', 1, 0, 0, 400, 120000, len(face)) + face)
    deck.add(control, 'application/vnd.ms-office.activeX+xml',
             '<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX"'
             f' xmlns:r="{OFFICE}/relationships" ax:classid="{{0BE35203-8F91-11CE-9DE3-00AA004BB851}}"'
             ' ax:persistence="persistStream" r:id="rPersistedFont"/>')
    deck.edge(control, 'activeXControlBinary', 'rPersistedFont', content,
              uri='http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary')
    deck.edge(SLIDE, 'control', 'rPreservedControl', control)
    deck.insert(SLIDE, '<p:extLst>', f'<p:controls xmlns:r="{r}"><p:control r:id="rPreservedControl" name="Static meter"/>'
                '</p:controls>')


def add_transitional_links(deck):
    drawing = DRAWING + '/main'
    r = OFFICE + '/relationships'
    owner = 'package/hall/inspection.xml'
    deck.edge(owner, 'audio', 'rExternalAudio', WITNESS + 'recording.wav', mode='External')
    deck.edge(owner, 'hyperlink', 'rInternalHyperlink', 'ppt/slides/slide2.xml')
    media = '<a:audioFile r:link="rExternalAudio"/>'
    media += ('<p:extLst><p:ext uri="{DAA4B4D4-1C5F-4F4D-BF76-17889A6E288C}">'
              '<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"'
              ' r:link="rExternalMedia"/></p:ext></p:extLst>')
    deck.edge(owner, 'media', 'rExternalMedia', WITNESS + 'recording.wav', mode='External',
              uri='http://schemas.microsoft.com/office/2007/relationships/media')
    deck.insert(owner, '</p:spTree>', picture_markup(91, 'External recording', drawing, r, poster='R6a40bbddc3f74f32',
                media=media, action='<a:hlinkClick r:id="rInternalHyperlink"/>'))
    deck.edge(owner, 'package', 'rExternalWorkbook', WITNESS + 'reading.xlsx', mode='External')
    preview = picture_markup(110, 'Workbook preview', drawing, r, poster='R6a40bbddc3f74f32')
    presentation_graphic(deck, owner, 93, 'External workbook', PML + '/ole',
                         f'<p:oleObj xmlns:r="{r}" r:id="rExternalWorkbook" name="Sample workbook" progId="Excel.Sheet.12">'
                         f'<p:link/>{preview}</p:oleObj>')


def strict_examples(decks):
    deck = strict_metadata(decks)
    relationship = STRICT_OFFICE + '/relationships/'
    deck.replace_uri('_rels/.rels', relationship + 'customProperties', relationship + 'custom-properties')
    deck.replace_uri('ppt/slideUpdateInfo/_rels/slideUpdateInfo1.xml.rels',
                     relationship + 'slideUpdateUrl', relationship + 'slideupdateUrl')
    return deck


def transitional_core_variant(decks):
    deck = Deck(decks(36), OFFICE)
    deck.replace_uri('_rels/.rels', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
                     'http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties')
    return deck


def strict_drawings(decks):
    deck = Deck(decks(37), STRICT_OFFICE)
    add_chart(deck, decks, SLIDE, 'ppt/charts/relationship')
    add_diagram(deck, decks)
    add_strict_media(deck, decks)
    add_strict_objects(deck, decks)
    return deck


def add_webextensions(deck):
    we = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11'
    wetp = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11'
    relationships = 'http://schemas.microsoft.com/office/2011/relationships/'
    r = OFFICE + '/relationships'
    path = 'ppt/webextensions/relationship-extension.xml'
    mime = 'application/vnd.ms-office.webextension+xml'
    poster = 'ppt/media/relationship-webextension.png'
    source = 'package/hall/inspection.xml'
    deck.add(poster, 'image/png', deck.parts['ppt/media/image2.png'])
    deck.add(path, mime, f'<we:webextension xmlns:we="{we}" xmlns:r="{r}"'
             ' id="{CBB61213-D83B-490C-8A5B-EE3302724428}"><we:reference id="RelationshipFixture"'
             ' version="1.0" store="./none" storeType="Filesystem"/><we:properties/><we:bindings/>'
             '<we:snapshot r:embed="rWebPoster"/></we:webextension>')
    deck.edge(path, 'image', 'rWebPoster', poster)
    deck.edge(source, 'webextension', 'rContentExtension', path, uri=relationships + 'webextension')
    fallback = picture_markup(97, 'Web extension fallback', DRAWING + '/main', r, poster='R6a40bbddc3f74f32')
    deck.insert(source, '</p:spTree>',
                '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
                f' xmlns:we="{we}" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/contentapp" xmlns:r="{r}">'
                '<mc:Choice Requires="we pc"><we:webextensionref r:id="rContentExtension"/></mc:Choice>'
                f'<mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>')
    taskpanes = 'ppt/webextensions/relationship-taskpanes.xml'
    deck.add(taskpanes, 'application/vnd.ms-office.webextensiontaskpanes+xml',
             f'<wetp:taskpanes xmlns:wetp="{wetp}" xmlns:r="{r}">'
             '<wetp:taskpane dockstate="right" visibility="0" width="320" row="0">'
             '<wetp:webextension r:id="rTaskpaneExtension"/><wetp:float left="0" top="0" height="0"/>'
             '</wetp:taskpane></wetp:taskpanes>')
    deck.edge(taskpanes, 'webextension', 'rTaskpaneExtension', path, uri=relationships + 'webextension')
    deck.edge('', 'webextensiontaskpanes', 'rWebTaskpanes', taskpanes, uri=relationships + 'webextensiontaskpanes')


def draft_html_compatibility(decks):
    deck = strict_metadata(decks)
    r = OFFICE + '/relationships'
    # Part 1 §13.4 specifies the strict relationship URI, while only the Part 4 schema declares htmlPubPr.
    owner = 'ppt/presProps.xml'
    deck.insert(owner, '</p:extLst>', '<p:ext uri="urn:test1:strict-html-reference-compatibility">'
                f'<legacy:htmlPubPr xmlns:legacy="{PML}" xmlns:r="{r}" r:id="rPublish" title="Relationship inventory"/>'
                '</p:ext>')
    deck.edge(owner, 'htmlPubSaveAs', 'rPublish', WITNESS + 'decks.html?view=published#sheet', mode='External')
    return deck


def chart_style_compatibility(decks):
    deck = Deck(decks(79), OFFICE)
    chart_relationships = 'ppt/slides/charts/_rels/chart1.xml.rels'
    ms = 'http://schemas.microsoft.com/office/'
    for kind in ('chartColorStyle', 'chartStyle'):
        deck.replace_uri(chart_relationships, ms + '2012/relationships/' + kind, ms + '2011/relationships/' + kind)
    return deck


def legacy_text_info(donor):
    program = '''
const fs = require('node:fs');
const cfb = require('cfb');
const bundle = cfb.read(fs.readFileSync(process.argv[1]));
const stream = Buffer.from(cfb.find(bundle, 'PowerPoint Document').content);
const matches = [];
for (let offset = 0; offset + 8 <= stream.length; offset++) {
  if (stream.readUInt16LE(offset) !== 15 || stream.readUInt16LE(offset + 2) !== 0x03f2) continue;
  const end = offset + 8 + stream.readUInt32LE(offset + 4);
  if (end > stream.length) continue;
  let position = offset + 8;
  while (position + 8 <= end) position += 8 + stream.readUInt32LE(position + 4);
  if (position === end) matches.push(stream.subarray(offset, end));
}
if (matches.length !== 1) throw new Error('Expected one native DocumentTextInfoContainer in the test1 donor');
process.stdout.write(matches[0]);
'''
    return subprocess.run(['node', '-e', program, str(donor)], check=True, stdout=subprocess.PIPE,
                          cwd=Path(__file__).resolve().parent.parent).stdout


def legacy_diagram(decks, binary_donor):
    deck = Deck(decks(63), OFFICE)
    ms = 'http://schemas.microsoft.com/office/2006/relationships/'
    text_style = 'ppt/legacy/diagram-text-info.bin'
    text_box = 'ppt/legacy/diagram-text.bin'
    deck.add(text_style, 'application/vnd.ms-office.legacyDocTextInfo', legacy_text_info(binary_donor))
    deck.edge(PRESENTATION, 'legacyDocTextInfo', 'rDocTextInfo', text_style, uri=ms + 'legacyDocTextInfo')
    # MS-PPT §§2.9.41, 2.9.43 and 2.9.76. The TextHeaderAtom type is Tx_TYPE_OTHER.
    text = b'Intake channel check'
    atoms = pack('<HHII', 0, 0x0f9f, 4, 4) + pack('<HHI', 0, 0x0fa8, len(text)) + text
    deck.add(text_box, 'application/vnd.ms-office.legacyDiagramText', pack('<HHI', 15, 0xf00d, len(atoms)) + atoms)
    drawing = 'ppt/drawings/legacyIndicator1.vml'
    anchor = '<v:imagedata r:id="rIdRaster" o:title="Intake status lamp"/>'
    deck.insert(drawing, anchor, '<ppt:textdata xmlns:ppt="urn:schemas-microsoft-com:office:powerpoint" id="rLegacyText"/>')
    deck.edge(drawing, 'legacyDiagramText', 'rLegacyText', text_box, uri=ms + 'legacyDiagramText')
    return deck


def smart_tags(decks, strict):
    office = STRICT_OFFICE if strict else OFFICE
    deck = Deck(decks(37 if strict else 3), office)
    identifier = 'rStrictSmartTags' if strict else 'rTransitionalSmartTags'
    path = 'ppt/smartTags/authoringStore.bin'
    # MS-OI29500 §§2.1.1111 and 3.3.1.3 use the MS-PPT §2.11.28 payload
    # without its RecordHeader. This empty store uses MS-OSHARED §2.3.4.1.
    deck.add(path, 'application/vnd.ms-powerpoint.smartTags', pack('<IIHHII', 0, 0, 12, 0x0100, 0, 0))
    deck.edge(PRESENTATION, 'smartTags', identifier, path,
              uri='http://schemas.microsoft.com/office/2006/relationships/smartTags')
    source = deck.parts[PRESENTATION].decode('utf-8')
    marker = '<p:extLst>' if '<p:extLst>' in source else '</p:presentation>'
    deck.insert(PRESENTATION, marker, f'<p:smartTags xmlns:r="{office}/relationships" r:id="{identifier}"/>')
    return deck


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('fixtures', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--smart-tags-only', action='store_true', help='Write only the SmartTags witnesses')
    args = parser.parse_args()
    cache = {}

    def donor(number):
        if number not in cache:
            source, = args.fixtures.glob(f'pptx-{number:02d}-*.pptx')
            cache[number] = archive(source)
        return cache[number]

    args.output.mkdir(parents=True, exist_ok=True)
    for family, strict in [('strict', True), ('transitional', False)]:
        smart_tags(donor, strict).write(args.output / f'pptx-relationships-{family}-smart-tags.pptx')
    if args.smart_tags_only:
        return
    for name, build in [
        ('strict-metadata', strict_metadata), ('transitional-metadata', transitional_metadata),
        ('strict-drawings', strict_drawings), ('strict-lexical-examples', strict_examples),
        ('transitional-core-variant', transitional_core_variant),
        ('strict-html-compatibility', draft_html_compatibility),
        ('transitional-chart-style-2011', chart_style_compatibility),
    ]:
        build(donor).write(args.output / f'pptx-relationships-{name}.pptx')
    binary_donor = args.fixtures.resolve().parents[1] / 'files' / 'file_example_PPT_1MB.ppt'
    legacy_diagram(donor, binary_donor).write(args.output / 'pptx-relationships-transitional-legacy-text.pptx')


if __name__ == '__main__':
    main()
