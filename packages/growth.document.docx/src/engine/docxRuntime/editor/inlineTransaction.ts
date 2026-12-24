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
import type { WordSessionSnapshot, WordDocumentEditCommand, WordCommand } from '../wordTypes.js';
import type { DocxParagraph } from '../ast/documentAst.js';
import type { OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { parseWordAst } from './native/wordDocumentEditor.part04.js';
import { createDocxDrafts } from './transaction.js';
import { hasTextVersion, updateWordTextVersion } from './native/wordNativeVersions.js';
import { isDeepStrictEqual } from 'node:util';
import { classifyOoxmlName } from '@mokrew/document/opc/ooxml/index';
import { editDocxSubtree } from '../ast/xmlPart.js';
import { freezeDocxTree } from '../ast/documentAst.js';
import { bindDocxProjection } from '../ast/projectionBinding.js';
import { inlineParagraphId, inlineParagraphInput, projectEditedInlineParagraph } from '../parser/word.part01.js';
import { writeWordTextSelectionEdit } from './native/wordTextSelection.js';
import { stripBlockMetadata, shareParagraphAddresses, paragraphAddress, findParagraph, replaceParagraphAt } from '../ast/documentTree.js';
import { patchParagraphFormat } from './native/wordDocumentEditor.part05.js';
import { replaceEditableParagraphContent } from './native/wordDocumentEditor.part04.js';
import { formatWordRunRange } from './native/runFormatting.js';

type Index = readonly number[];
const indexes = new WeakMap<object, Map<string, Index>>();
function indexOf(ast: WordSessionSnapshot) {
  const prior = indexes.get(ast.mainPart.tree);
  if (prior) return prior;
  const index = new Map<string, Index>();
  const duplicates = new Set<string>();
  function visitXml(node: OoxmlXmlElement | OoxmlXmlDocument, path: number[]) {
    if (node.kind === 'element' && ['sdt', 'txbxContent', 'ins', 'del', 'moveFrom', 'moveTo', 'AlternateContent'].includes(node.name.localName)) return;
    // An edit in a versioned row may advance both text stamps. Let the
    // enclosing transaction reconcile its ancestors in one draft.
    if (node.kind === 'element' && node.name.localName === 'tr' && hasTextVersion(node)) return;
    const id = inlineParagraphId(node);
    if (id) {
      const key = id.toLowerCase();
      if (index.has(key)) duplicates.add(key);
      index.set(key, path);
      return;
    }
    node.children.forEach((child, i) => {
      if (child.kind === 'element') visitXml(child, [...path,i]);
    });
  }
  visitXml(ast.mainPart.tree, []);
  for (const key of duplicates) index.delete(key);
  indexes.set(ast.mainPart.tree, index);
  return index;
}

// Only the inline transaction reuses the native/semantic address index. Its
// ancestor links, stories, resources and all other paragraph IDs are stable.
export function inlineParagraphProjection(before: WordSessionSnapshot, after: WordSessionSnapshot, id: string) {
  const index = indexes.get(after.mainPart.tree);
  if (!index || index !== indexes.get(before.mainPart.tree) || before.preview !== after.preview) return;
  if (!index.has(id.toLowerCase())) return;
  const address = paragraphAddress(after.word.blocks,id);
  if (!address) return;
  const block = findParagraph(after.word.blocks,id)?.paragraph;
  if (!block || block.id !== id) return;
  const path = address.parents.flatMap(([i,r,c])=>[i,'rows',r,'cells',c,'blocks']);
  path.push(address.index);
  const [paragraph] = stripBlockMetadata([block]);
  return Object.freeze({ path: Object.freeze([...path]), paragraph: Object.freeze(paragraph),
    schemaFamilies: after.word.schemaFamilies });
}

// Only inline text may take this path. Range markers, fields, revision markup,
// drawing/numbering changes and alternative content need their dependent indexes.
// Successful checks are valid for the lifetime of this immutable native paragraph.
const checkedParagraphs = new WeakSet<object>();
const textParts = new Set(['rPr', 't', 'br', 'cr', 'tab', 'noBreakHyphen', 'softHyphen']);
function local(node: OoxmlXmlNode, ns: string, parent = ''): boolean {
  if (node.kind !== 'element') return true;
  const name = node.name.localName;
  if (node.name.namespaceUri !== ns || name.endsWith('Change')) return false;
  if ((parent === 'p' && !['pPr', 'r', 'hyperlink'].includes(name))
    || (parent === 'hyperlink' && name !== 'r')
    || (parent === 'r' && !textParts.has(name))) return false;
  return node.children.every(child => local(child, ns, name));
}
function xmlDescendant(source: OoxmlXmlDocument | OoxmlXmlElement, path: Index): OoxmlXmlNode|OoxmlXmlDocument {
  let node:OoxmlXmlNode|OoxmlXmlDocument = source;
  for (const index of path) {
    if (node.kind!=='document' && node.kind!=='element') throw new Error('Invalid DOCX XML ancestor');
    const child: OoxmlXmlNode | undefined = node.children[index];
    if (!child) throw new Error('Missing DOCX XML descendant');
    node=child;
  }
  return node;
}
function adjustCounts(counts: Record<string, number>, node: OoxmlXmlNode, sign: number) {
  if (node.kind !== 'element') return;
  const family = classifyOoxmlName(node.name).family;
  counts[family] = (counts[family] ?? 0) + sign;
  for (const child of node.children) adjustCounts(counts, child, sign);
}

const controlText: Readonly<Record<string, string>> = Object.freeze({
  br:'\n', cr:'\n', tab:'\t', softHyphen:'\u00ad', noBreakHyphen:'\u2011',
});

// Only a literal w:t may take this path. Do not split runs or move markers.
// A run boundary, formatting command, special XML character or a change to
// xml:space is left to the normal selection writer. Offsets are UTF-16.
function textLeaf(source: OoxmlXmlElement, previous: DocxParagraph, command: WordCommand<'word.editTextSelection'>) {
  const { text, startOffset: start, endOffset: end } = command;
  if (command.runs !== undefined || command.styleMode !== undefined
    || command.paragraphFormat || typeof text !== 'string' || text.length > 1_000_000
    || /[\x00-\x1f\u00ad\u2011\ufffe\uffff]/u.test(text)
    || !Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start
    || end > previous.text.length || (command.expectedLength !== undefined && command.expectedLength !== previous.text.length)) return;
  let offset = 0, runIndex = 0, aligned = true, hit: { path: number[]; result: string; unchanged: boolean;
    runIndex: number; offset: number; limit: number } | undefined;
  for (const [i, run] of source.children.entries()) {
    if (run.kind !== 'element' || run.name.localName === 'pPr') continue;
    if (run.name.localName !== 'r') return;
    const j = run.children[0]?.kind==='element' && run.children[0].name.localName === 'rPr' ? 1 : 0;
    if (run.children.length !== j + 1) return;
    const t = run.children[j];
    if (t?.kind !== 'element') return;
    const node=t.children[0];
    // Skip an untouched break/tab run only when its native and projected
    // lengths agree. Edits across it still use the full range writer.
    const marker = controlText[t.name?.localName];
    if (marker) {
      if (t.children?.length || previous.text[offset] !== marker) return;
      if (previous.runs[runIndex++]?.text !== marker) aligned = false;
      offset += marker.length;
      continue;
    }
    if (t.name?.localName !== 't' || t.children?.length !== 1 || node?.kind !== 'text') return;
    const value: string = node.value;
    const limit = offset + value.length;
    if (!value || !previous.text.startsWith(value, offset)) return;
    if (previous.runs[runIndex]?.text !== value) aligned = false;
    if (start >= offset && end <= limit) {
      if ((start === offset && offset !== 0) || (end === limit && limit !== previous.text.length)) return;
      const result = value.slice(0,start-offset) + text + value.slice(end-offset);
      if (!result || /^\s|\s$/u.test(result) && !t.attributes.some(attribute =>
        attribute.name.qualifiedName === 'xml:space' && attribute.value === 'preserve')) return;
      hit = { path: [i,j,0], result, unchanged: result === value, runIndex, offset, limit };
    }
    runIndex++;
    offset = limit;
  }
  if (offset !== previous.text.length || !hit) return;
  return aligned && runIndex === previous.runs.length ? hit : { ...hit, runIndex: -1 };
}

const localProperties = new Set(['alignment','leftIndent','rightIndent','firstLineIndent','hangingIndent',
  'startIndent','endIndent','lineSpacing','lineRule','spaceBefore','spaceAfter','keepNext','keepLines',
  'pageBreakBefore','widowControl','contextualSpacing','suppressLineNumbers','snapToGrid','shading']);
export function editInlineParagraph(ast: WordSessionSnapshot, command: WordDocumentEditCommand,
  entries: ReadonlyMap<string,Uint8Array>) {
  const { word, mainPart } = ast;
  if (command.kind!=='word.editTextSelection' && command.kind!=='word.setRunFormat' &&
      command.kind!=='word.setParagraph' && command.kind!=='word.setParagraphFormat') return;
  if (typeof command.paragraphId !== 'string' || 'beforeInlinePictureId' in command && command.beforeInlinePictureId
    || word.trackChanges || word.settings?.documentProtection?.enforcement) return;
  // w14 effects may add mc:Ignorable on the root. A paragraph-only draft cannot own that change.
  const effects=['glyphFill','glyphOutline','glyphGlow','glyphDepth','glyphShadow','glyphReflection'] as const;
  const runs = 'runs' in command ? command.runs : undefined;
  const format = 'format' in command ? command.format : undefined;
  const validRuns:boolean=isList(runs);
  if(runs && !validRuns) return;
  if ('defaultTabStop' in command && command.defaultTabStop !== undefined ||
    effects.some(key=>format?.[key]!==undefined || runs?.some(run=>run?.[key]!==undefined))) return;
  const properties = 'paragraphFormat' in command ? command.paragraphFormat : undefined;
  if (properties && Object.keys(properties).some(key => !localProperties.has(key))) return;
  if (command.kind === 'word.setParagraphFormat' && !properties) return;
  if (runs && (runs.some(run => typeof run.text !== 'string' || run.href ||
    'revision' in run && run.revision || 'image' in run && run.image ||
    run.noteReference || run.math || 'field' in run && run.field || run.dynamicBlock || run.lastRenderedPageBreak))) return;
  const index = indexOf(ast);
  const xml = index.get(command.paragraphId.toLowerCase());
  const address = paragraphAddress(word.blocks,command.paragraphId);
  if (!xml || !address) return;
  const previous = findParagraph(word.blocks,command.paragraphId)?.paragraph;
  if (!previous || previous.parentContentControlId || previous.outlineLevel !== undefined) return;
  const source = xmlDescendant(mainPart.tree,xml);
  if (source.kind!=='element') return;
  const input = inlineParagraphInput(source, previous);
  if (!input || input.id !== previous.id || (!checkedParagraphs.has(source) && !local(source, source.name.namespaceUri))) return;
  const leaf = command.kind==='word.editTextSelection' ? textLeaf(source, previous, command) : undefined;
  if (leaf?.unchanged) return ast;
  let needsPartWrite=false;
  const next = leaf && !hasTextVersion(source)
    ? editDocxSubtree(mainPart, [...xml, ...leaf.path], node => {
      if (node.kind !== 'text') throw new Error('DOCX text leaf changed');
      node.value = leaf.result;
    })
    : editDocxSubtree(mainPart, xml, draft => {
    if (draft.kind !== 'element') throw new Error('DOCX paragraph changed');
    if (leaf) {
      const node = xmlDescendant(draft,leaf.path);
      if (node.kind!=='text') throw new Error('DOCX text leaf changed');
      node.value=leaf.result;
    } else {
      const workspace=createDocxDrafts(ast,entries,command);
      const context={...parseWordAst(mainPart.tree,mainPart.path,workspace.entries),partChanges:workspace.partChanges};
      if (command.kind === 'word.setRunFormat') formatWordRunRange(context, draft, command, false);
      else if (command.kind === 'word.editTextSelection') writeWordTextSelectionEdit(context, command, draft);
      else {
        if (command.kind === 'word.setParagraph') replaceEditableParagraphContent(context, draft, command.runs);
        if (properties) patchParagraphFormat(context, draft, properties);
      }
      needsPartWrite=workspace.changedParts.size>0;
    }
    updateWordTextVersion(source,draft);
  });
  if (needsPartWrite) return;
  const updated=xmlDescendant(next.tree,xml);
  if (updated.kind!=='element') throw new Error('Missing updated DOCX paragraph');
  if (!leaf) {
    if (isDeepStrictEqual(source, updated)) return ast;
    if (!local(updated, source.name.namespaceUri)) return;
  }
  checkedParagraphs.add(updated);
  const literal = leaf && leaf.runIndex >= 0 ? { ...leaf, previous } : undefined;
  const projected = projectEditedInlineParagraph(updated, input, !!properties, literal);
  const replacement = freezeDocxTree({ ...previous, ...projected });
  let schemaFamilies = word.schemaFamilies;
  if (!leaf) {
    schemaFamilies = { ...schemaFamilies };
    adjustCounts(schemaFamilies, source, -1);
    adjustCounts(schemaFamilies, updated, 1);
  }
  const blocks = replaceParagraphAt(word.blocks,address,replacement);
  const result = Object.freeze({ ...ast, mainPart: next,
    xmlParts: Object.freeze(ast.xmlParts.map(part => part === mainPart ? next : part)),
    word: Object.freeze({ ...word, blocks, schemaFamilies: Object.freeze(schemaFamilies) }) });
  shareParagraphAddresses(word.blocks, blocks);
  indexes.set(next.tree, index);
  return bindDocxProjection(result, previous.id);
}
