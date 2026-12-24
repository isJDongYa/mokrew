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
import { ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { changedDocxXmlPart, type DocxXmlPart } from './engine/docxRuntime/ast/xmlPart.js';
import { parseDocxDocumentAst } from './engine/docxRuntime/parser/document.js';
import { compileDocxArchive } from './engine/docxRuntime/compiler/package.js';

type Child = Element | { kind: 'text'; value: string };
const indent = (spaces = 4): Child => ({ kind: 'text', value: '\n' + ' '.repeat(spaces) });
type Element = {
  kind: 'element'; name: ReturnType<typeof ooxmlName>;
  attributes: { name: ReturnType<typeof ooxmlName>; value: string }[];
  children: Child[];
};
function elements(ns: string, prefix = '') {
  return (name: string, attributes: Record<string, string> = {}, children: Child[] = []): Element => ({
    kind: 'element', name: ooxmlName(prefix, name, ns), children,
    attributes: Object.entries(attributes).map(([key, value]) => {
      const [part = '', local] = key.split(':');
      const namespace = part === 'xmlns' ? 'http://www.w3.org/2000/xmlns/' : local ? ns : '';
      return { name: ooxmlName(local ? part : '', local ?? part, namespace), value };
    }),
  });
}

function part(path: string, root: Element): DocxXmlPart {
  const tree: DocxXmlPart['tree'] = { kind: 'document', declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' }, children: [root] };
  return changedDocxXmlPart(path, tree);
}

/** Blank documents start as native nodes, using exactly the same semantic model as an opened document. */
export function createBlankDocxAst() {
  const types = elements(OOXML_NAMESPACE.contentTypes);
  const rel = elements(OOXML_NAMESPACE.relationships);
  const w = elements(OOXML_NAMESPACE.wordprocessingml, 'w');
  const parts = [
    part('[Content_Types].xml', types('Types', { xmlns: OOXML_NAMESPACE.contentTypes }, [
      indent(), types('Default', { Extension: 'rels', ContentType: 'application/vnd.openxmlformats-package.relationships+xml' }),
      indent(), types('Default', { Extension: 'xml', ContentType: 'application/xml' }),
      indent(), types('Override', { PartName: '/word/document.xml',
        ContentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml' }),
      indent(2),
    ])),
    part('_rels/.rels', rel('Relationships', { xmlns: OOXML_NAMESPACE.relationships }, [
      indent(), rel('Relationship', { Id: 'rId1', Type: OOXML_NAMESPACE.relationshipAttributes + '/officeDocument', Target: 'word/document.xml' }),
      indent(2),
    ])),
    part('word/document.xml', w('document', { 'xmlns:w': OOXML_NAMESPACE.wordprocessingml }, [
      indent(), w('body', {}, [w('p'), w('sectPr', {}, [
        w('pgSz', { 'w:w': '11906', 'w:h': '16838' }),
        indent(), w('pgMar', { 'w:top': '1440', 'w:right': '1440', 'w:bottom': '1440', 'w:left': '1440',
          'w:header': '720', 'w:footer': '720', 'w:gutter': '0' }),
        indent(),
      ])]),
      indent(2),
    ])),
  ];
  return parseDocxDocumentAst(new Map<string, Uint8Array>(), 'Untitled.docx', { xmlParts: parts, source: { sourceMissingTargets: [] } });
}

export function createBlankDocx(): Uint8Array {
  return compileDocxArchive(createBlankDocxAst(), new Map<string, Uint8Array>());
}
