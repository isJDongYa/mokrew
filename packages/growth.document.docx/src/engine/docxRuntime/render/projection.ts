import type { WordSessionSnapshot } from '../wordTypes.js';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { assertDocxDocumentAst, freezeDocxTree } from '../ast/documentAst.js';
import { stripBlockMetadata, stripSectionMetadata } from '../ast/documentTree.js';
import { wordStories } from '../ast/wordStories.js';

const wordProjections = new WeakMap();

function wordProjection(ast: WordSessionSnapshot) {
  const cached = wordProjections.get(ast);
  if (cached) return cached;
  const source = {
    ...ast.word,
    blocks: stripBlockMetadata(ast.word.blocks),
    sections: stripSectionMetadata(ast.word.sections),
  };
  const lastSection = source.sections.at(-1);
  // Imported files can contain trailing blocks after the body section properties.
  const word = lastSection && lastSection.endBlockIndex < source.blocks.length
    ? { ...source, sections: [...source.sections.slice(0, -1), { ...lastSection, endBlockIndex: source.blocks.length }] }
    : source;
  const projection = freezeDocxTree({ ...word, stories: wordStories(word as Parameters<typeof wordStories>[0], ast.container) });
  wordProjections.set(ast, projection);
  return projection;
}

export function projectDocxDocumentAst(ast: WordSessionSnapshot, filePath: string, resourceUrlBuilder = defaultResourceUrl) {
  assertDocxDocumentAst(ast);
  return {
    kind: 'office',
    format: 'docx',
    officeKind: 'word',
    warnings: [],
    ...ast.preview,
    word: wordProjection(ast),
    path: filePath,
    title: filePath.split(/[\\/]/u).at(-1) ?? filePath,
    resources: Object.fromEntries(Object.entries(ast.preview.resources).map(([resourceId, resource]) => [
      resourceId,
      { ...(resource as Record<string, any>), url: resourceUrlBuilder(filePath, (resource as Record<string, any>).path) },
    ])),
  };
}

function defaultResourceUrl(sourceFilePath: string | number | boolean, partPath: string) {
  const normalized = normalizePartPath(partPath) ?? partPath;
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(normalized)}`;
}
