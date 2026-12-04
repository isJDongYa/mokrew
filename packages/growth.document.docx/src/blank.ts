import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { writeOoxmlArchive, writeArchiveText } from '@mokrew/document/opc/opc/package';

export function createBlankDocx(): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  writeArchiveText(parts, '[Content_Types].xml', xml + `<Types xmlns="${OOXML_NAMESPACE.contentTypes}">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  </Types>`);
  writeArchiveText(parts, '_rels/.rels', xml + `<Relationships xmlns="${OOXML_NAMESPACE.relationships}">
    <Relationship Id="rId1" Type="${OOXML_NAMESPACE.relationshipAttributes}/officeDocument" Target="word/document.xml"/>
  </Relationships>`);
  writeArchiveText(parts, 'word/document.xml', xml + `<w:document xmlns:w="${OOXML_NAMESPACE.wordprocessingml}">
    <w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>
    <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr></w:body>
  </w:document>`);
  return writeOoxmlArchive(parts);
}
