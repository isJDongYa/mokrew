import { hasTextVersion, updateWordTextVersion } from './native/wordNativeVersions.js';
import { isDeepStrictEqual } from 'node:util';
import { classifyOoxmlName } from '@mokrew/document/opc/ooxml/index';
import { editDocxSubtree } from '../ast/xmlPart.js';
import { freezeDocxTree } from '../ast/documentAst.js';
import { bindDocxProjection } from '../ast/projectionBinding.js';
import { inlineParagraphId, inlineParagraphInput, projectEditedInlineParagraph } from '../parser/word.part01.js';
import { writeWordTextSelectionEdit } from './native/wordTextSelection.js';
import { stripBlockMetadata, shareParagraphAddresses } from '../ast/documentTree.js';
import { patchParagraphFormat } from './native/wordDocumentEditor.part05.js';
import { replaceEditableParagraphContent } from './native/wordDocumentEditor.part04.js';
import { formatWordRunRange } from './native/runFormatting.js';

type Index = { xml: number[]; semantic: (string | number)[] };
const indexes = new WeakMap<object, Map<string, Index>>();
function indexOf(ast: any) {
  const prior = indexes.get(ast.mainPart.tree);
  if (prior) return prior;
  const index = new Map<string, Index>();
  const duplicates = new Set<string>();
  function visitXml(node: any, path: number[]) {
    if (node.kind === 'element' && ['sdt', 'txbxContent', 'ins', 'del', 'moveFrom', 'moveTo', 'AlternateContent'].includes(node.name.localName)) return;
    // An edit in a versioned row may advance both text stamps. Let the
    // enclosing transaction reconcile its ancestors in one draft.
    if (node.name?.localName === 'tr' && hasTextVersion(node)) return;
    const id = inlineParagraphId(node);
    if (id) {
      const key = id.toLowerCase();
      if (index.has(key)) duplicates.add(key);
      index.set(key, { xml: path, semantic: [] });
      return;
    }
    node.children?.forEach((child: any, i: number) => visitXml(child, [...path, i]));
  }
  function visitBlocks(blocks: any[], path: (string | number)[]) {
    blocks.forEach((block, i) => {
      if (block.type === 'paragraph') {
        const key = block.id.toLowerCase();
        const hit = index.get(key);
        if (!hit) return;
        if (hit.semantic.length) duplicates.add(key);
        hit.semantic = [...path, i];
      }
      block.rows?.forEach((row: any, r: number) => row.cells.forEach((cell: any, c: number) =>
        visitBlocks(cell.blocks, [...path, i, 'rows', r, 'cells', c, 'blocks'])));
    });
  }
  visitXml(ast.mainPart.tree, []);
  visitBlocks(ast.word.blocks, []);
  for (const key of duplicates) index.delete(key);
  indexes.set(ast.mainPart.tree, index);
  return index;
}

// Only the inline transaction reuses the native/semantic address index. Its
// ancestor links, stories, resources and all other paragraph IDs are stable.
export function inlineParagraphProjection(before: any, after: any, id: string) {
  const index = indexes.get(after.mainPart.tree);
  if (!index || index !== indexes.get(before.mainPart.tree) || before.preview !== after.preview) return;
  const path = index.get(id.toLowerCase())?.semantic;
  if (!path?.length) return;
  const block = path.reduce<any>((node, key) => node[key], after.word.blocks);
  if (block.type !== 'paragraph' || block.id !== id) return;
  const [paragraph] = stripBlockMetadata([block]);
  return Object.freeze({ path: Object.freeze([...path]), paragraph: Object.freeze(paragraph),
    schemaFamilies: after.word.schemaFamilies });
}

// Only inline text may take this path. Range markers, fields, revision markup,
// drawing/numbering changes and alternative content need their dependent indexes.
// Successful checks are valid for the lifetime of this immutable native paragraph.
const checkedParagraphs = new WeakSet<object>();
const textParts = new Set(['rPr', 't', 'br', 'cr', 'tab', 'noBreakHyphen', 'softHyphen']);
function local(node: any, ns: string, parent = ''): boolean {
  if (node.kind !== 'element') return true;
  const name = node.name.localName;
  if (node.name.namespaceUri !== ns || name.endsWith('Change')) return false;
  if ((parent === 'p' && !['pPr', 'r', 'hyperlink'].includes(name))
    || (parent === 'hyperlink' && name !== 'r')
    || (parent === 'r' && !textParts.has(name))) return false;
  return node.children.every((child: any) => local(child, ns, name));
}
function replace(node: any, path: (string | number)[], depth: number, value: any): any {
  if (depth === path.length) return value;
  const key = path[depth]!;
  const copy = Array.isArray(node) ? [...node] : { ...node };
  copy[key] = replace(node[key], path, depth + 1, value);
  return Object.freeze(copy);
}
function adjustCounts(counts: Record<string, number>, node: any, sign: number) {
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
function textLeaf(source: any, previous: any, command: any) {
  const { text, startOffset: start, endOffset: end } = command;
  if (command.kind !== 'word.editTextSelection' || command.runs !== undefined || command.styleMode !== undefined
    || command.paragraphFormat || typeof text !== 'string' || text.length > 1_000_000
    || /[\x00-\x1f\u00ad\u2011\ufffe\uffff]/u.test(text)
    || !Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start
    || end > previous.text.length || (command.expectedLength !== undefined && command.expectedLength !== previous.text.length)) return;
  let offset = 0, runIndex = 0, aligned = true, hit;
  for (const [i, run] of source.children.entries()) {
    if (run.kind !== 'element' || run.name.localName === 'pPr') continue;
    if (run.name.localName !== 'r') return;
    const j = run.children[0]?.name?.localName === 'rPr' ? 1 : 0;
    if (run.children.length !== j + 1) return;
    const t = run.children[j], node = t.children?.[0];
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
      if (!result || /^\s|\s$/u.test(result) && !t.attributes.some((attribute: any) =>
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
const localCommands = new Set(['word.editTextSelection','word.setRunFormat','word.setParagraph','word.setParagraphFormat']);

export function editInlineParagraph(ast: any, command: any) {
  const { word, mainPart } = ast;
  if (typeof command.paragraphId !== 'string' || !localCommands.has(command.kind) || command.beforeInlinePictureId
    || word.trackChanges || word.settings?.documentProtection?.enforcement) return;
  // w14 effects may add mc:Ignorable on the root. A paragraph-only draft cannot own that change.
  const effects=['glyphFill','glyphOutline','glyphGlow','glyphDepth','glyphShadow','glyphReflection'];
  if(command.defaultTabStop!==undefined||effects.some(key=>command.format?.[key]!==undefined||
    Array.isArray(command.runs)&&command.runs.some((run:any)=>run?.[key]!==undefined)))return;
  const properties = command.paragraphFormat;
  if (properties && Object.keys(properties).some(key => !localProperties.has(key))) return;
  if (command.kind === 'word.setParagraphFormat' && !properties) return;
  if (command.runs && (!['word.setParagraph','word.editTextSelection'].includes(command.kind) || !Array.isArray(command.runs)
    || command.runs.some((run: any) => typeof run.text !== 'string' || run.href || run.revision || run.image
      || run.noteReference || run.math || run.field || run.dynamicBlock || run.lastRenderedPageBreak))) return;
  const index = indexOf(ast);
  const target = index.get(command.paragraphId.toLowerCase());
  if (!target?.semantic.length) return;
  const previous = target.semantic.reduce<any>((node, key) => node[key], word.blocks);
  if (previous.parentContentControlId || previous.outlineLevel !== undefined) return;
  const source = target.xml.reduce<any>((node, key) => node.children[key], mainPart.tree);
  const input = inlineParagraphInput(source, previous);
  if (!input || input.id !== previous.id || (!checkedParagraphs.has(source) && !local(source, source.name.namespaceUri))) return;
  const root = mainPart.tree.children[target.xml[0]!];
  const context = { wordNamespace: root.name.namespaceUri, wordPrefix: root.name.prefix || 'w', partPath: mainPart.path };
  let updated: any;
  const leaf = textLeaf(source, previous, command);
  if (leaf?.unchanged) return ast;
  const next = leaf && !hasTextVersion(source)
    ? editDocxSubtree(mainPart, [...target.xml, ...leaf.path], node => {
      if (node.kind !== 'text') throw new Error('DOCX text leaf changed');
      node.value = leaf.result;
    })
    : editDocxSubtree(mainPart, target.xml, draft => {
    if (draft.kind !== 'element') throw new Error('DOCX paragraph changed');
    updated = draft;
    if (leaf) leaf.path.reduce((n:any,i:number)=>n.children[i],draft).value=leaf.result;
    else if (command.kind === 'word.setRunFormat') formatWordRunRange(context as Parameters<typeof formatWordRunRange>[0], draft, command, false);
    else if (command.kind === 'word.editTextSelection') writeWordTextSelectionEdit(context as Parameters<typeof writeWordTextSelectionEdit>[0], command, draft);
    else {
      if (command.kind === 'word.setParagraph') replaceEditableParagraphContent(context as Parameters<typeof replaceEditableParagraphContent>[0], draft, command.runs);
      if (properties) patchParagraphFormat(context as Parameters<typeof patchParagraphFormat>[0], draft, properties);
    }
    updateWordTextVersion(source,draft);
  });
  if (leaf) updated = target.xml.reduce<any>((node, key) => node.children[key], next.tree);
  else {
    if (isDeepStrictEqual(source, updated)) return ast;
    if (!local(updated, source.name.namespaceUri)) return;
  }
  checkedParagraphs.add(updated);
  const literal = leaf && leaf.runIndex >= 0 ? { ...leaf, previous } : undefined;
  const projected = projectEditedInlineParagraph(updated, input, !!properties, literal!);
  const replacement = freezeDocxTree({ ...previous, ...projected });
  let schemaFamilies = word.schemaFamilies;
  if (!leaf) {
    schemaFamilies = { ...schemaFamilies };
    adjustCounts(schemaFamilies, source, -1);
    adjustCounts(schemaFamilies, updated, 1);
  }
  const blocks = replace(word.blocks, target.semantic, 0, replacement);
  const result = Object.freeze({ ...ast, mainPart: next,
    xmlParts: Object.freeze(ast.xmlParts.map((part: any) => part === mainPart ? next : part)),
    word: Object.freeze({ ...word, blocks, schemaFamilies: Object.freeze(schemaFamilies) }) });
  shareParagraphAddresses(word.blocks, blocks);
  indexes.set(next.tree, index);
  return bindDocxProjection(result, previous.id);
}
