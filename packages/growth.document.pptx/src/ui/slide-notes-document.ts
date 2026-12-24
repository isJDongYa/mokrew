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
import { officeArchive } from '@mokrew/document/ui/office-print';
import { object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

type SlideNotes = { number: number; title: string; outline: Fields[]; notes: string };

function escapeXml(value: string): string {
  return value.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/gu, '').replace(/[&<>"']/gu, character =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[character] ?? character);
}
function paragraph(text: string, style = ''): string {
  return '<w:p>' + (style ? '<w:pPr><w:pStyle w:val="' + style + '"/></w:pPr>' : '')
    + '<w:r><w:t xml:space="preserve">' + escapeXml(text) + '</w:t></w:r></w:p>';
}
function outlineText(shape: Fields): string[] {
  const placeholder = stringValue(object(shape.placeholder).type);
  if (['ftr', 'hdr', 'sldNum', 'dt'].includes(placeholder)) return [];
  const text = stringValue(shape.text).trim();
  const rows = records(shape.rows).map(row => records(row.cells).map(cell => stringValue(cell.text).trim()).filter(Boolean).join(' | '));
  return [...(text ? [text] : []), ...rows.filter(Boolean), ...records(shape.children).flatMap(outlineText)];
}

export function slideNotesDocument(title: string, slides: SlideNotes[], summary: string, noteLabel: string): Blob {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const relations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relationSet = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const contentTypes = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const documentType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
  const stylesType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
  const heading = (level: number, size: number) => `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/><w:pPr><w:keepNext/><w:spacing w:before="180" w:after="80"/><w:outlineLvl w:val="${level - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${size}"/></w:rPr></w:style>`;
  const body = slides.map(slide => {
    const pageContent = [...new Set(slide.outline.flatMap(outlineText).filter(text => text !== slide.title))];
    return paragraph(slide.number + ' · ' + slide.title, 'Heading2')
      + (pageContent.length ? paragraph(summary, 'Heading3') + pageContent.flatMap(line => line.split('\n')).map(line => paragraph(line)).join('') : '')
      + (slide.notes ? paragraph(noteLabel, 'Heading3') + slide.notes.split('\n').map(line => paragraph(line)).join('') : '');
  }).join('');
  const encoder = new TextEncoder();
  const entries = officeArchive({
    '[Content_Types].xml': encoder.encode(`<Types xmlns="${contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${documentType}"/><Override PartName="/word/styles.xml" ContentType="${stylesType}"/></Types>`),
    '_rels/.rels': encoder.encode(`<Relationships xmlns="${relationSet}"><Relationship Id="rId1" Type="${relations}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': encoder.encode(`<Relationships xmlns="${relationSet}"><Relationship Id="rId1" Type="${relations}/styles" Target="styles.xml"/></Relationships>`),
    'word/document.xml': encoder.encode(`<w:document xmlns:w="${word}"><w:body>${paragraph(title, 'Heading1')}${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="480" w:footer="480" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    'word/styles.xml': encoder.encode(`<w:styles xmlns:w="${word}">${heading(1, 36)}${heading(2, 30)}${heading(3, 24)}</w:styles>`),
  });
  return new Blob([entries.buffer as ArrayBuffer], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
