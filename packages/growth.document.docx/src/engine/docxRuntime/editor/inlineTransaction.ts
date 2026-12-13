import { isDeepStrictEqual } from 'node:util';
import { classifyOoxmlName } from '@mokrew/document/opc/ooxml/index';
import { editDocxSubtree } from '../ast/xmlPart.js';
import { freezeDocxTree } from '../ast/documentAst.js';
import { bindDocxProjection } from '../ast/projectionBinding.js';
import { inlineParagraphId, inlineParagraphInput, projectEditedInlineParagraph } from '../parser/word.part01.js';
import { writeWordTextSelectionEdit } from './native/wordTextSelection.js';
import { shareParagraphAddresses } from '../ast/documentTree.js';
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

// Only inline text may take this path. Range markers, fields, revision markup,
// drawing/numbering changes and alternative content need their dependent indexes.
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
  const copy = Array.isArray(node) ? node.slice() : { ...node };
  copy[key] = replace(node[key], path, depth + 1, value);
  return Object.freeze(copy);
}
function adjustCounts(counts: Record<string, number>, node: any, sign: number) {
  if (node.kind !== 'element') return;
  const family = classifyOoxmlName(node.name).family;
  counts[family] = (counts[family] ?? 0) + sign;
  for (const child of node.children) adjustCounts(counts, child, sign);
}

const localProperties = new Set(['alignment','leftIndent','rightIndent','firstLineIndent','hangingIndent',
  'startIndent','endIndent','lineSpacing','lineRule','spaceBefore','spaceAfter','keepNext','keepLines',
  'pageBreakBefore','widowControl','contextualSpacing','suppressLineNumbers','snapToGrid','shading']);
const localCommands = new Set(['word.editTextSelection','word.setRunFormat','word.setParagraph','word.setParagraphFormat']);

export function editInlineParagraph(ast: any, command: any) {
  const { word, mainPart } = ast;
  if (typeof command.paragraphId !== 'string' || !localCommands.has(command.kind) || command.beforeInlinePictureId
    || word.trackChanges || word.settings?.documentProtection?.enforcement) return;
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
  if (!input || input.id !== previous.id || !local(source, source.name.namespaceUri)) return;
  const root = mainPart.tree.children[target.xml[0]!];
  const context = { wordNamespace: root.name.namespaceUri, wordPrefix: root.name.prefix || 'w', partPath: mainPart.path };
  let updated: any;
  const next = editDocxSubtree(mainPart, target.xml, draft => {
    updated = draft;
    if (command.kind === 'word.setRunFormat') formatWordRunRange(context, draft, command, false);
    else if (command.kind === 'word.editTextSelection') writeWordTextSelectionEdit(context, command, draft);
    else {
      if (command.kind === 'word.setParagraph') replaceEditableParagraphContent(context, draft, command.runs);
      if (properties) patchParagraphFormat(context, draft, properties);
    }
  });
  if (isDeepStrictEqual(source, updated)) return ast;
  if (!local(updated, source.name.namespaceUri)) return;
  const projected = projectEditedInlineParagraph(updated, input, !!properties);
  const replacement = freezeDocxTree({ ...previous, ...projected });
  const schemaFamilies = { ...word.schemaFamilies };
  adjustCounts(schemaFamilies, source, -1);
  adjustCounts(schemaFamilies, updated, 1);
  const blocks = replace(word.blocks, target.semantic, 0, replacement);
  const result = Object.freeze({ ...ast, mainPart: next,
    xmlParts: Object.freeze(ast.xmlParts.map((part: any) => part === mainPart ? next : part)),
    word: Object.freeze({ ...word, blocks, schemaFamilies: Object.freeze(schemaFamilies) }) });
  shareParagraphAddresses(word.blocks, blocks);
  indexes.set(next.tree, index);
  return bindDocxProjection(result, previous.id);
}
