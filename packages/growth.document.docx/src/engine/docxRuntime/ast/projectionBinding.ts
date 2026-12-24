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
import { optionalField } from '@mokrew/contracts/field-values';
// Native parts may be shared by snapshots with different theme/relationship
// inputs. Bind each projected word root to the version of its native tree.
// Weak keys do not keep abandoned plans or historical snapshots alive.
type Part = {path:string;tree:object};
type Root = {kind?:string;mainPart?:Part;word?:object;xmlParts?:object;container?:object;sourceTextMarkup?:object};
const edits = new WeakMap<object, string>();
const sources = new WeakMap<object, Pick<Root, 'mainPart' | 'xmlParts' | 'container' | 'sourceTextMarkup'>>();

export function bindDocxProjection<T extends Root>(ast:T,paragraphId?:string):T {
  if (!ast.mainPart || !ast.word) throw new TypeError('Missing DOCX native or projected root');
  const {mainPart, xmlParts, container, sourceTextMarkup} = ast;
  if (paragraphId) edits.set(mainPart.tree, paragraphId);
  sources.set(ast.word, {mainPart, ...optionalField('xmlParts', xmlParts), ...optionalField('container', container), ...optionalField('sourceTextMarkup', sourceTextMarkup)});
  return ast;
}

export function assertDocxProjection(ast:Root) {
  if (ast.kind!=='docx.document-ast' || !ast.word || !ast.mainPart) return;
  const {path,tree}=ast.mainPart;
  const source = sources.get(ast.word);
  if (source?.mainPart === ast.mainPart && source.xmlParts === ast.xmlParts && source.container === ast.container
      && source.sourceTextMarkup === ast.sourceTextMarkup) return;
  const nodeId = edits.get(tree) ?? (source?.mainPart && edits.get(source.mainPart.tree)) ?? 'docx:document';
  throw Object.assign(new Error('DOCX projection mismatch at '+path+' ('+nodeId+')'),
    {code:'docx-projection-mismatch',partPath:path,nodeId});
}
