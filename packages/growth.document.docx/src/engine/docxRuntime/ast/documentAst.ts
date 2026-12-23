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

type DocumentContainer = WordSessionSnapshot['container'] & Parameters<typeof retainTextMarkup>[1] & {
  readonly missingTargets: readonly MissingDocxTarget[];
  readonly signatureInspection: ReturnType<typeof import('@mokrew/document/opc/ooxml/digitalSignatures').inspectOoxmlDigitalSignatures>;
};

export function createDocxDocumentAst(container: DocumentContainer, mainPart: DocxXmlPart, parts: ReadonlyMap<string, DocxXmlPart>, content: Record<string, any>, embeddedWorkbooks: readonly DocxWorkbook[], entries: DocxArchiveReader, source?: DocxSourceState) {
  const { documentPart } = container;
  const { word, standard, ...view } = content;
  const resourcePaths = Object.keys(view.resources).sort();
  const resources = new Set(resourcePaths);
  const sourceParts = container.parts.map(({ path, contentType }) => ({
    path, contentType, representation: parts.has(path) ? 'xml-ast' as const : resources.has(path) ? 'deferred-resource' as const : 'opaque-part' as const,
  }));
  freezeDocxTree(word);
  const blocks = annotateBlocks(word.blocks, documentPart);
  const sections = Object.freeze(word.sections.map((section: Record<string, any>) => Object.freeze({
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
  if (!ast || ast.kind !== DOCX_DOCUMENT_AST_KIND || !ast.word || !Array.isArray(ast.word.blocks)) {
    throw new TypeError('DOCX document AST is invalid');
  }
  assertDocxProjection(ast);
}

function annotateBlocks(blocks: any[], documentPart: string) {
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
      rows: Object.freeze(block.rows.map(({ sourceSpan: rowSpan, ...row }: Record<string, any>) => Object.freeze({
        ...row,
        meta: nodeMeta(`docx:${row.id}`, documentPart, rowSpan),
        cells: Object.freeze(row.cells.map(({ sourceSpan: cellSpan, ...cell }: Record<string, any>) => Object.freeze({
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
  if ((value as {type?: string}).type === 'image') {
    for (const descriptor of Object.values(Object.getOwnPropertyDescriptors(value))) freezeDocxTree((descriptor).value);
  } else {
    for (const nested of Object.values(value)) freezeDocxTree(nested);
  }
  return Object.freeze(value);
}
