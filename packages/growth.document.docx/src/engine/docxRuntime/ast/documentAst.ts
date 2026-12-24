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
import { optionalField, isList, isObject } from '@mokrew/contracts/field-values';
import type { DocumentContent, DocumentContainer } from './wordPackage.js';
import type { WordBlock, WordParagraph, WordTable, WordCell, WordRow, WordDrawing, WordChunk } from './wordModel.js';
import type { WordSessionSnapshot } from '../wordTypes.js';
import type { DocxArchiveReader, DocxXmlPart } from './xmlPart.js';
import { retainTextMarkup } from './textPreservation.js';
import { assertDocxProjection, bindDocxProjection } from './projectionBinding.js';
import { docxReferenceProblems, type MissingDocxTarget, type ReferenceProblem } from './nativeReferences.js';
import type { DocxWorkbook } from './chartWorkbook.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

export const DOCX_DOCUMENT_AST_KIND = 'docx.document-ast';

// Carry the input reference diagnostics across projections. Recomputing the
// baseline from a draft would turn a newly broken reference into a retained one.
export type DocxSourceState = Readonly<{
  sourceTextMarkup?: ReturnType<typeof retainTextMarkup>;
  sourceMissingTargets: readonly MissingDocxTarget[];
  sourceReferenceProblems?: readonly ReferenceProblem[];
  embeddedWorkbooks?: readonly DocxWorkbook[];
}>;

type Annotated<Node> = Omit<Node, 'sourceSpan'> & {meta: ReturnType<typeof nodeMeta>};
export type DocxParagraph = Annotated<WordParagraph>;
export type DocxCell = Annotated<Omit<WordCell, 'blocks'>> & { blocks: readonly DocxBlock[] };
export type DocxRow = Annotated<Omit<WordRow, 'cells'>> & { cells: readonly DocxCell[] };
export type DocxTable = Annotated<Omit<WordTable, 'rows'>> & { rows: readonly DocxRow[] };
export type DocxBlock = DocxParagraph | DocxTable | WordDrawing | WordChunk;

export function createDocxDocumentAst(container: DocumentContainer, mainPart: DocxXmlPart, parts: ReadonlyMap<string, DocxXmlPart>, content: DocumentContent, embeddedWorkbooks: readonly DocxWorkbook[], entries: DocxArchiveReader, source?: DocxSourceState) {
  const { documentPart } = container;
  const { word, standard, ...view } = content;
  const resourcePaths = Object.keys(view.resources).sort();
  const resources = new Set(resourcePaths);
  const sourceParts = container.parts.map(({ path, contentType }) => ({
    path, ...optionalField('contentType', contentType), representation: parts.has(path) ? 'xml-ast' as const : resources.has(path) ? 'deferred-resource' as const : 'opaque-part' as const,
  }));
  freezeDocxTree(word);
  const blocks = annotateBlocks(word.blocks, documentPart);
  const sections = Object.freeze(word.sections.map(section => Object.freeze({
    ...section,
    meta: nodeMeta(`docx:${section.id}`, documentPart),
  })));
  return bindDocxProjection(Object.freeze({
    kind: DOCX_DOCUMENT_AST_KIND,
    meta: nodeMeta('docx:document', documentPart),
    container: freezeDocxTree(container),
    source: freezeDocxTree({ standard, parts: sourceParts }),
    sourceMissingTargets: freezeDocxTree(source?.sourceMissingTargets ?? container.missingTargets),
    sourceReferenceProblems: source?.sourceReferenceProblems ?? docxReferenceProblems(parts.values(), container.relationshipSets, container.parts),
    sourceTextMarkup: retainTextMarkup(parts.values(), container, entries, source?.sourceTextMarkup),
    mainPart,
    embeddedWorkbooks: Object.freeze(embeddedWorkbooks),
    xmlParts: Object.freeze([...parts.values()]),
    word: Object.freeze({ ...word, blocks, sections }),
    preview: freezeDocxTree(view),
    resourcePaths: Object.freeze(resourcePaths),
  }));
}

export function assertDocxDocumentAst(ast: WordSessionSnapshot) {
  if (!ast || ast.kind !== DOCX_DOCUMENT_AST_KIND || !ast.word || !isList(ast.word.blocks)) {
    throw new TypeError('DOCX document AST is invalid');
  }
  assertDocxProjection(ast);
}

function annotateBlocks(blocks: WordBlock[], documentPart: string): readonly DocxBlock[] {
  return Object.freeze(blocks.map(source => {
    // Inline images may also appear as top-level display blocks. Keep the
    // already frozen object shared with its run and its deferred source.
    if (source.type === 'image' && !source.sourceSpan) return source;
    const { sourceSpan, ...block } = source;
    if (block.type === 'paragraph') return Object.freeze({ ...block, meta: nodeMeta(`docx:${block.id}`, documentPart, sourceSpan) });
    if (block.type !== 'table') return freezeDocxTree(structuredClone(block));
    return Object.freeze({
      ...block,
      meta: nodeMeta(`docx:${block.id}`, documentPart, sourceSpan),
      rows: Object.freeze(block.rows.map(({ sourceSpan: rowSpan, ...row }) => Object.freeze({
        ...row,
        meta: nodeMeta(`docx:${row.id}`, documentPart, rowSpan),
        cells: Object.freeze(row.cells.map(({ sourceSpan: cellSpan, ...cell }) => Object.freeze({
          ...cell,
          meta: nodeMeta(`docx:${cell.id}`, documentPart, cellSpan),
          blocks: annotateBlocks(cell.blocks, documentPart),
        }))),
      }))),
    });
  }));
}

function nodeMeta(nodeId: string, locator: string, sourceSpan?: { start: number; end: number }) {
  return createNodeMeta({ nodeId, sourceAnchor: { containerId: 'docx-package', locator, ...(sourceSpan ? { sourceSpan } : {}) }, extensionSlots: [] });
}

export function freezeDocxTree<T>(value: T): T {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  // Image accessors publish frozen metadata on demand. Walking those
  // values here would decompress the whole archive during an overview.
  if ('type' in value && value.type === 'image') {
    const descriptors: Record<string, TypedPropertyDescriptor<unknown>> = Object.getOwnPropertyDescriptors(value);
    for (const descriptor of Object.values(descriptors)) freezeDocxTree(descriptor.value);
  } else {
    const nestedValues = isList(value) ? value : isObject(value) ? Object.values(value) : [];
    for (const nested of nestedValues) freezeDocxTree(nested);
  }
  return Object.freeze(value);
}
