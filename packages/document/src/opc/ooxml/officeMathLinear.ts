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
import { itemAt, isObject, isList } from '@mokrew/contracts/field-values';
import { childOoxmlElements, ooxmlName, setOoxmlAttribute } from './xmlAst.js';
import { combineMathText, formatUnicodeMath, readUnicodeMath } from './unicodeMath.js';
import type { MathSequence, MathTerm } from './unicodeMath.js';

import type { OoxmlXmlElement as XmlNode } from './types.js';
type SourceTerm = { term: MathTerm; nodes: XmlNode[] };
const xmlSpace = ooxmlName('xml', 'space', 'http://www.w3.org/XML/1998/namespace');
const symbols = new Set([...('∫∬∭∮∯∰∑∏∐⋃⋂')]);
const editableArguments = new Set(['num', 'den', 'e', 'sub', 'sup', 'deg', 'lim', 'fName']);
const accents = new Set(['̂', '̃', '̇', '̈', '⃗']);
const blockers = /[\u0000-\u001f\u007f\uFFFE\uFFFF\uD800-\uDFFF]/u;
const elements = (node: XmlNode): XmlNode[] => childOoxmlElements(node);
const isMath = (node: XmlNode, parent: XmlNode) => node.name.namespaceUri === parent.name.namespaceUri;
const children = (node: XmlNode, name: string) => elements(node).filter(child => isMath(child, node) && child.name.localName === name);
const child = (node: XmlNode, name: string): XmlNode | undefined => children(node, name)[0];
const val = (node: XmlNode | undefined): string | undefined => node?.attributes.find(attr => attr.name.localName === 'val' && attr.name.namespaceUri === node.name.namespaceUri)?.value;
const prop = (node: XmlNode, name: string) => {
    const properties = child(node, node.name.localName + 'Pr');
    return properties && child(properties, name);
};
const truthy = (node: XmlNode | undefined): boolean => !!node && !['0','false','off'].includes(val(node) ?? '');
const totalText = (node: XmlNode): string => node.children.map(item => item.kind === 'text' || item.kind === 'cdata' ? item.value : '').join('');
const textPart = (run: XmlNode): XmlNode => {
  const text = children(run, 't');
  if (text.length !== 1 || elements(run).some(node => node !== text[0] && node.name.localName !== 'rPr')
    || elements(itemAt(text, 0)).length || blockers.test(totalText(itemAt(text, 0)))) throw new Error('Unsupported native math run');
  return itemAt(text, 0);
};

function nativeEquation(root: XmlNode): XmlNode {
  if (root.name.localName === 'oMath' || editableArguments.has(root.name.localName)) return root;
  const nested = children(root, 'oMath');
  if (root.name.localName !== 'oMathPara' || nested.length !== 1
    || elements(root).some(node => node !== nested[0] && !['oMathParaPr'].includes(node.name.localName))) {
    throw new Error('Multiple equations or unknown content in one native math paragraph');
  }
  return itemAt(nested, 0);
}
function requireArgument(node: XmlNode, name: string): XmlNode {
  const matches = children(node, name);
  if (matches.length !== 1) throw new Error('Unsupported native math argument');
  return itemAt(matches, 0);
}

function sourceItems(container: XmlNode, depth: number): SourceTerm[] {
  if (depth > 48) throw new Error('OMML formula is too deeply nested for linear editing');
  const result: SourceTerm[] = [];
  for (const node of elements(container)) {
    if (!isMath(node, container)) throw new Error('Unsupported content in native math argument');
    const kind = node.name.localName;
    if (kind === 'argPr') continue;
    const term = readTerm(node, depth + 1);
    const previous = result.at(-1);
    if (previous?.term.kind === 'text' && term.kind === 'text') {
      previous.term.value += term.value;
      previous.nodes.push(node);
    } else result.push({ term, nodes: [node] });
  }
  return result;
}

function readTerm(node: XmlNode, depth: number): MathTerm {
  const { localName: name } = node.name;
  const slot = (key: string) => combineMathText(sourceItems(requireArgument(node, key), depth + 1).map(item => item.term));
  const body = () => slot('e');
  const recognised = (allowed: readonly string[]) => {
    if (elements(node).some(item => !isMath(item, node) || !allowed.includes(item.name.localName) && item.name.localName !== name + 'Pr')) {
      throw new Error('Unsupported native property or argument in ' + name);
    }
  };
  if (name === 'r') return { kind: 'text', value: totalText(textPart(node)) };
  switch (name) {
    case 'f':
      recognised(['num','den']);
      if (prop(node, 'type') && val(prop(node, 'type')) !== 'bar') throw new Error('Unsupported native fraction type');
      return { kind: 'fraction', numerator: slot('num'), denominator: slot('den') };
    case 'rad': {
      recognised(['deg','e']);
      const degree = slot('deg');
      const hide = truthy(prop(node, 'degHide'));
      if (hide && degree.length) throw new Error('Native radical has a preserved hidden degree');
      return { kind: 'root', radicand: body(), ...(hide ? {} : { degree }) };
    }
    case 'sSub':
    case 'sSup':
    case 'sSubSup':
    case 'sPre':
      recognised(['e','sub','sup']);
      return { kind: 'script', base: body(), ...(name !== 'sSup' ? { sub: slot('sub') } : {}),
        ...(name !== 'sSub' ? { sup: slot('sup') } : {}), ...(name === 'sPre' ? { pre: true } : {}) };
    case 'd': {
      recognised(['e']);
      const open = val(prop(node, 'begChr')) ?? '(';
      const close = val(prop(node, 'endChr')) ?? ')';
      if ({ '(': ')', '[': ']', '{': '}' }[open] !== close) throw new Error('Unsupported native delimiter pair');
      return { kind: 'fence', open, close, body: body() };
    }
    case 'm': {
      recognised(['mr']);
      const rows = children(node, 'mr').map(row => {
        if (elements(row).some(cell => !isMath(cell, row) || cell.name.localName !== 'e')) throw new Error('Unsupported native matrix row');
        return children(row, 'e').map(cell => combineMathText(sourceItems(cell, depth + 1).map(item => item.term)));
      });
      const columns = rows[0]?.length;
      if (!columns || rows.some(row => row.length !== columns)) throw new Error('Unsupported native matrix dimensions');
      return { kind: 'matrix', rows };
    }
    case 'acc': {
      recognised(['e']);
      const mark = val(prop(node, 'chr')) ?? '̂';
      if (!accents.has(mark)) throw new Error('Unsupported native accent');
      return { kind: 'accent', mark, body: body() };
    }
    case 'bar':
      recognised(['e']);
      return { kind: 'accent', mark: val(prop(node, 'pos')) === 'bot' ? '_' : '¯', body: body() };
    case 'nary': {
      recognised(['sub','sup','e']);
      const symbol = val(prop(node, 'chr')) ?? '∫';
      if (!symbols.has(symbol)) throw new Error('Unsupported native large operator');
      const sub = slot('sub');
      const sup = slot('sup');
      const hideSub = truthy(prop(node, 'subHide'));
      const hideSup = truthy(prop(node, 'supHide'));
      if (hideSub && sub.length || hideSup && sup.length) throw new Error('Native operator has preserved hidden limits');
      return { kind: 'operator', symbol, ...(!hideSub ? { lower: sub } : {}), ...(!hideSup ? { upper: sup } : {}), body: body() };
    }
    default:
      throw new Error('Unsupported native math object ' + name);
  }
}

function same(a: MathSequence, b: MathSequence): boolean {
  const stable = (v: unknown): unknown => isList(v) ? v.map(stable)
    : isObject(v) ? Object.fromEntries(Object.entries(v).filter(([, member]) => member !== undefined)
      .sort(([a], [b]) => a.localeCompare(b)).map(([key, value]) => [key, stable(value)])) : v;
  return JSON.stringify(stable(a)) === JSON.stringify(stable(b));
}

export const equivalentOfficeMathLinear = (source: string, edited: string): boolean => same(readUnicodeMath(source), readUnicodeMath(edited));

export function officeMathLinearSource(root: XmlNode): string | undefined {
  try {
    const sequence = combineMathText(sourceItems(nativeEquation(root), 0).map(item => item.term));
    const text = formatUnicodeMath(sequence);
    return same(sequence, readUnicodeMath(text)) ? text : undefined;
  } catch {
    return undefined;
  }
}

function setText(node: XmlNode, value: string): void {
  if (value === totalText(node)) return;
  node.children = value ? [{ kind: 'text', value }] : [];
  if (value.trim() !== value) setOoxmlAttribute(node, xmlSpace, 'preserve');
}

function originalMarkup(node: XmlNode): boolean {
  return node.attributes.some(attr => attr.name.localName !== 'space' || attr.name.namespaceUri !== 'http://www.w3.org/XML/1998/namespace')
    || node.children.some(child => child.kind === 'comment' || child.kind === 'processing-instruction')
    || elements(node).some(child => !isMath(child, node) || child.name.localName.endsWith('Pr') || originalMarkup(child));
}

function patchText(nodes: XmlNode[], before: string, after: string): XmlNode[] {
  if (before === after) return nodes;
  if (nodes.length === 1) { setText(textPart(itemAt(nodes, 0)), after); return nodes }
  let start = 0;
  let end = before.length;
  let tail = after.length;
  while (start < end && start < tail && before[start] === after[start]) start++;
  while (end > start && tail > start && before[end - 1] === after[tail - 1]) { end--; tail-- }
  let offset = 0;
  for (const run of nodes) {
    const nativeText = textPart(run);
    const previous = totalText(nativeText);
    if (offset <= start && end <= offset + previous.length) {
      setText(nativeText, previous.slice(0, start - offset) + after.slice(start, tail) + previous.slice(end - offset));
      return nodes;
    }
    offset += previous.length;
  }
  if (nodes.some(originalMarkup)) throw new Error('UnicodeMath edit crosses differently formatted native runs');
  setText(textPart(itemAt(nodes, 0)), after);
  return [itemAt(nodes, 0)];
}

const nativeName = (term: MathTerm) => {
  switch (term.kind) {
    case 'text': return 'r';
    case 'fraction': return 'f';
    case 'root': return 'rad';
    case 'script': return term.pre ? 'sPre' : term.sub !== undefined && term.sup !== undefined ? 'sSubSup'
      : term.sub !== undefined ? 'sSub' : 'sSup';
    case 'fence': return 'd';
    case 'matrix': return 'm';
    case 'accent': return term.mark === '_' || term.mark === '¯' ? 'bar' : 'acc';
    case 'operator': return 'nary';
  }
};
const slots = (term: Exclude<MathTerm, { kind: 'text' } | { kind: 'matrix' }>): [string, MathSequence][] => {
  switch (term.kind) {
    case 'fraction': return [['num',term.numerator],['den',term.denominator]];
    case 'root': return [['deg',term.degree ?? []],['e',term.radicand]];
    case 'script': {
      if (term.pre) return [['sub',term.sub ?? []],['sup',term.sup ?? []],['e',term.base]];
      const parts: [string, MathSequence][] = [['e',term.base]];
      if (term.sub !== undefined) parts.push(['sub',term.sub]);
      if (term.sup !== undefined) parts.push(['sup',term.sup]);
      return parts;
    }
    case 'operator': return [['sub',term.lower ?? []],['sup',term.upper ?? []],['e',term.body]];
    case 'fence':
    case 'accent': return [['e',term.body]];
  }
};

function builder(root: XmlNode) {
  const q = (name: string) => ooxmlName(root.name.prefix || 'm', name, root.name.namespaceUri);
  const element = (name: string, nodes: XmlNode[] = [], value?: string): XmlNode => ({
    kind: 'element', name: q(name), attributes: value === undefined ? [] : [{ name: q('val'), value }], children: nodes,
  });
  const group = (name: string, terms: MathSequence): XmlNode => element(name, terms.map(build));
  function build(term: MathTerm): XmlNode {
    const name = nativeName(term);
    if (term.kind === 'text') {
      const value = element('t');
      setText(value, term.value);
      return element('r',[value]);
    }
    if (term.kind === 'matrix') return element(name, term.rows.map(row => element('mr', row.map(cell => group('e',cell)))));
    let options: XmlNode[] = [];
    if (term.kind === 'root' && term.degree === undefined) options = [element('degHide', [], '1')];
    if (term.kind === 'fence') options = [element('begChr', [], term.open), element('endChr', [], term.close)];
    if (term.kind === 'accent') options = [name === 'bar' ? element('pos', [], term.mark === '_' ? 'bot' : 'top') : element('chr', [], term.mark)];
    if (term.kind === 'operator') options = [element('chr', [], term.symbol),
      element('limLoc', [], '∫∬∭∮∯∰'.includes(term.symbol) ? 'subSup' : 'undOvr'),
      ...(term.lower === undefined ? [element('subHide', [], '1')] : []),
      ...(term.upper === undefined ? [element('supHide', [], '1')] : [])];
    return element(name, [...(options.length ? [element(name + 'Pr',options)] : []), ...slots(term).map(([slot,terms]) => group(slot,terms))]);
  }
  return build;
}

function sameOptions(a: MathTerm, b: MathTerm): boolean {
  if (a.kind !== b.kind || nativeName(a) !== nativeName(b)) return false;
  if (a.kind === 'root' && b.kind === 'root') return (a.degree === undefined) === (b.degree === undefined);
  if (a.kind === 'fence' && b.kind === 'fence') return a.open === b.open && a.close === b.close;
  if (a.kind === 'accent' && b.kind === 'accent') return a.mark === b.mark;
  if (a.kind === 'matrix' && b.kind === 'matrix') return a.rows.length === b.rows.length && a.rows[0]?.length === b.rows[0]?.length;
  if (a.kind === 'operator' && b.kind === 'operator') return a.symbol === b.symbol
    && (a.lower === undefined) === (b.lower === undefined) && (a.upper === undefined) === (b.upper === undefined);
  return true;
}

export function replaceOfficeMathLinear(root: XmlNode, expected: unknown, edited: unknown): void {
  if (typeof expected !== 'string' || typeof edited !== 'string' || !edited.trim()) throw new TypeError('Expected UnicodeMath text');
  const canonical = officeMathLinearSource(root);
  if (canonical === undefined) throw new Error('This formula contains native objects that cannot be edited in UnicodeMath');
  if (canonical !== expected) throw new Error('The source formula changed. Reopen linear view.');
  const desired = readUnicodeMath(edited);
  const build = builder(root);
  function reconcileGroup(container: XmlNode, requested: MathSequence, depth: number): void {
    const old = sourceItems(container, depth);
    if (same(combineMathText(old.map(item => item.term)), requested)) return;
    let first = 0;
    let end = old.length;
    let stop = requested.length;
    while (first < end && first < stop && same([itemAt(old, first).term], [itemAt(requested, first)])) first++;
    while (end > first && stop > first && same([itemAt(old, end - 1).term], [itemAt(requested, stop - 1)])) { end--; stop-- }
    const replace = old.slice(first, end);
    const next = requested.slice(first, stop);
    if (replace.slice(next.length).some(item => item.nodes.some(originalMarkup))) {
      throw new Error('UnicodeMath edit would discard native formula formatting or properties');
    }
    const rebuilt = next.flatMap((term, index) => patch(replace[index], term, depth + 1));
    const remove = new Set(replace.flatMap(item => item.nodes));
    const before = replace[0]?.nodes[0] ?? old[end]?.nodes[0];
    const insertion = before ? container.children.indexOf(before) : container.children.length;
    container.children = [...container.children.slice(0,insertion), ...rebuilt,
      ...container.children.slice(insertion).filter(node => node.kind !== 'element' || !remove.has(node))];
  }
  function patch(current: SourceTerm | undefined, term: MathTerm, depth: number): XmlNode[] {
    if (!current) return [build(term)];
    const old = current.term;
    if (old.kind === 'text' && term.kind === 'text') return patchText(current.nodes, old.value, term.value);
    if (!sameOptions(old, term)) {
      if (current.nodes.some(originalMarkup)) throw new Error('UnicodeMath edit would discard native formula formatting or properties');
      return [build(term)];
    }
    const node = itemAt(current.nodes, 0);
    if (term.kind === 'matrix') {
      for (const [row, cells] of children(node,'mr').entries()) {
        for (const [column, cell] of children(cells,'e').entries()) reconcileGroup(cell, itemAt(itemAt(term.rows, row), column), depth);
      }
    } else if (term.kind !== 'text') {
      for (const [name, content] of slots(term)) reconcileGroup(requireArgument(node, name), content, depth);
    }
    return [node];
  }
  const equation = nativeEquation(root);
  reconcileGroup(equation, desired, 0);
}


type OfficeMathElement = {
  kind: 'element';
  name: string;
  namespaceUri: string | null;
  linear?: string;
  attributes: { name: string; namespaceUri: string | null; value: string }[];
  children: (OfficeMathElement | { kind: 'text'; text: string })[];
};

export function parseOfficeMathElement(element: XmlNode, editableGroups = false, depth = 0): OfficeMathElement {
  const linear = editableGroups && depth < 16 && editableArguments.has(element.name.localName)
    && elements(element).some(node => node.name.localName !== 'argPr') ? officeMathLinearSource(element) : undefined;
  return {
    ...(linear === undefined ? {} : { linear }),
    kind: 'element',
    name: element.name.localName,
    namespaceUri: element.name.namespaceUri,
    attributes: element.attributes.map(attribute => ({
      name: attribute.name.localName, namespaceUri: attribute.name.namespaceUri, value: attribute.value,
    })),
    children: element.children.flatMap((child): OfficeMathElement['children'] => {
      if (child.kind === 'element') return [parseOfficeMathElement(child, editableGroups, depth + 1)];
      if (child.kind === 'text' || child.kind === 'cdata') return [{ kind: 'text', text: child.value }];
      return [];
    }),
  };
}

export function createOfficeMath(namespaceUri: string, unicodeMath: string): XmlNode {
  if (typeof unicodeMath !== 'string' || !unicodeMath.trim()) throw new TypeError('Expected UnicodeMath text');
  const root: XmlNode = { kind: 'element', name: ooxmlName('m', 'oMath', namespaceUri), attributes: [], children: [] };
  root.children = readUnicodeMath(unicodeMath).map(builder(root));
  return root;
}

export function setOfficeMathSlot(root: XmlNode, address: unknown, expected: unknown, replacement: unknown,
  nativeSources?: WeakMap<XmlNode, XmlNode>): void {
  if (typeof address !== 'string' || !/^[0-9]{1,6}(?:\.[0-9]{1,6}){0,63}$/u.test(address)
    || typeof expected !== 'string' || typeof replacement !== 'string' || replacement.length > 4096 || blockers.test(replacement)) {
    throw new TypeError('Expected a math slot and valid replacement text');
  }
  let node = root;
  for (const index of address.split('.')) {
    const next = elements(node)[Number(index)];
    if (!next || !isMath(next, root)) throw new Error('This native math slot no longer exists');
    node = next;
  }
  if (nativeSources) {
    node = nativeSources.get(node) ?? node;
    root = nativeSources.get(root) ?? root;
  }
  if (node.name.localName === 't' && !elements(node).length) {
    if (totalText(node) !== expected) throw new Error('The source math slot changed');
    setText(node, replacement);
    return;
  }
  if (editableArguments.has(node.name.localName) && expected) {
    replaceOfficeMathLinear(node, expected, replacement);
    return;
  }
  if (expected || !editableArguments.has(node.name.localName)
    || node.children.some(item => item.kind === 'element' ? item.name.localName !== 'argPr' : item.kind === 'text' && item.value.trim())) {
    throw new Error('This native math slot is not editable');
  }
  node.children.push(...readUnicodeMath(replacement).map(builder(root)));
}
