/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { writeArchiveText, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';

export function createBlankXlsx(): Uint8Array {
  return writeOoxmlArchive(createBlankXlsxParts());
}

// Fresh sessions bind these parts directly. A ZIP is only needed at the file boundary.
export function createBlankXlsxParts() {
  const parts = new Map<string, Uint8Array>();
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const ns = OOXML_NAMESPACE;
  const add = (name: string, content: string) => writeArchiveText(parts, name, xml + content);
  add('[Content_Types].xml', `<Types xmlns="${ns.contentTypes}">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
    <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
    <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  </Types>`);
  add('_rels/.rels', `<Relationships xmlns="${ns.relationships}">
    <Relationship Id="rId1" Type="${ns.relationshipAttributes}/officeDocument" Target="xl/workbook.xml"/>
  </Relationships>`);
  add('xl/workbook.xml', `<workbook xmlns="${ns.spreadsheetml}" xmlns:r="${ns.relationshipAttributes}">
    <bookViews><workbookView activeTab="0"/></bookViews>
    <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  </workbook>`);
  add('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${ns.relationships}">
    <Relationship Id="rId1" Type="${ns.relationshipAttributes}/worksheet" Target="worksheets/sheet1.xml"/>
    <Relationship Id="rIdSharedStrings" Type="${ns.relationshipAttributes}/sharedStrings" Target="sharedStrings.xml"/>
  </Relationships>`);
  add('xl/sharedStrings.xml', `<sst xmlns="${ns.spreadsheetml}" count="0" uniqueCount="0"/>`);
  add('xl/worksheets/sheet1.xml', `<worksheet xmlns="${ns.spreadsheetml}">
    <dimension ref="A1"/>
    <sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>
    <sheetFormatPr defaultRowHeight="15"/>
    <sheetData/>
  </worksheet>`);
  return parts;
}
