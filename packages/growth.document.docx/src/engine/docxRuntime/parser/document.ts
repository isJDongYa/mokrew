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
import { isList } from '@mokrew/contracts/field-values';
import { bindPartInventory } from '../ast/preservation.js';
import { docxStage } from '../diagnostics.js';
import type { DocxArchiveReader, DocxXmlPart } from '../ast/xmlPart.js';
import type { DocxWorkbook } from '../ast/chartWorkbook.js';
import { createDocxDocumentAst, type DocxSourceState } from '../ast/documentAst.js';
import { docxArchiveView } from '../opc/archiveView.js';
import { readWordPackage } from './wordPackage.js';
import { parseDocxWordContent } from './wordContent.js';
import { docxXmlSourceCharacters, readDocxXmlPart } from './xmlPart.js';

// Keep malformed, retained XML opaque when an unrelated part is edited.
// Identical paths with replacement bytes get an independent parse.
const retainedErrors = new WeakMap<Uint8Array, Map<string, string>>();

type ParseOptions = {
  xmlParts?: readonly DocxXmlPart[];
  source?: DocxSourceState;
  embeddedWorkbooks?: readonly DocxWorkbook[];
  signal?: AbortSignal;
};

export function parseDocxDocumentAst(entries: DocxArchiveReader, filePath: string, options: ParseOptions = {}) {
  if (!options || typeof options !== 'object' || isList(options))
    throw new TypeError('Expected named DOCX parsing options');
  const { xmlParts = [], source, embeddedWorkbooks = source?.embeddedWorkbooks ?? [], signal } = options;
  signal?.throwIfAborted();
  docxStage('project-document');
  const parts = new Map(xmlParts.map(part => [part.path, part]));
  const archive = docxArchiveView(entries, parts, embeddedWorkbooks);
  function readXmlPart(path: string): DocxXmlPart;
  function readXmlPart(path: string, maxSourceCharacters: number | undefined): DocxXmlPart | undefined;
  function readXmlPart(path: string, maxSourceCharacters?: number) {
    signal?.throwIfAborted();
    let part = parts.get(path);
    if (!part) {
      const source = entries.get(path);
      const prior = source && retainedErrors.get(source)?.get(path);
      if (prior) throw new Error(prior);
      try {
        part = readDocxXmlPart(path, archive, maxSourceCharacters);
      } catch (error) {
        if (source && error instanceof Error) {
          const failures = retainedErrors.get(source) ?? new Map<string,string>();
          failures.set(path,error.message);
          retainedErrors.set(source,failures);
        }
        throw error;
      }
      if (part) parts.set(path, part);
    } else if (maxSourceCharacters !== undefined && (docxXmlSourceCharacters(part) ?? 0) > maxSourceCharacters) {
      return undefined;
    }
    return part;
  }
  const container = readWordPackage(archive, readXmlPart);
  const mainPart = readXmlPart(container.documentPart);
  const content = parseDocxWordContent(archive, filePath, container, readXmlPart);
  return bindPartInventory(createDocxDocumentAst(container, mainPart, parts, content, embeddedWorkbooks, entries, source), entries);
}
