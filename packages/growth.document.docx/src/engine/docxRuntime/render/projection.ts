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
import type { WordSessionSnapshot } from '../wordTypes.js';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { assertDocxDocumentAst, freezeDocxTree } from '../ast/documentAst.js';
import { stripBlockMetadata, stripSectionMetadata } from '../ast/documentTree.js';
import { wordStories } from '../ast/wordStories.js';

const wordProjections = new WeakMap<WordSessionSnapshot, ReturnType<typeof buildProjection>>();

function wordProjection(ast: WordSessionSnapshot) {
  const cached = wordProjections.get(ast);
  if (cached) return cached;
  const projection = buildProjection(ast);
  wordProjections.set(ast, projection);
  return projection;
}

function buildProjection(ast: WordSessionSnapshot) {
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
  return freezeDocxTree({ ...word, stories: wordStories(word, ast.container) });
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
      { ...resource, url: resourceUrlBuilder(filePath, resource.path) },
    ])),
  };
}

function defaultResourceUrl(sourceFilePath: string, partPath: string) {
  const normalized = normalizePartPath(partPath) ?? partPath;
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(normalized)}`;
}
