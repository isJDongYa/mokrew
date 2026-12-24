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
import type { parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';

type PptxOfficeMathNode = ReturnType<typeof parseOfficeMathElement>;
export type PptxMathProjection = Readonly<{
  id: string;
  ordinal: number;
  display: 'inline' | 'block';
  ast: PptxOfficeMathNode;
}>;
type Run = Readonly<{ text?: string; math?: PptxMathProjection }>;
type Text = Readonly<{ paragraphs: readonly Readonly<{ runs?: readonly Run[] }>[] }>;
type Fields = Readonly<Record<string, unknown>>;
const mathArguments: ReadonlySet<string> = new Set(['num', 'den', 'e', 'sub', 'sup', 'deg', 'lim', 'fName']);
const mathAddressPattern = /^(?:[0-9]{1,6}(?:\.[0-9]{1,6}){0,63})?$/u;

function children(node: PptxOfficeMathNode): PptxOfficeMathNode[] {
  return node.children.filter((child): child is PptxOfficeMathNode => child.kind === 'element');
}

export function pptxMathOverview(math: PptxMathProjection) {
  return { id: math.id, ordinal: math.ordinal, display: math.display, name: math.ast.name, childCount: children(math.ast).length };
}

function index(value: unknown, name: string): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) throw new RangeError(`PPTX ${name} 必须为非负整数。`);
  return value;
}

function page<T, R>(values: readonly T[], offset: number, limit: number, select: (value: T, position: number) => R) {
  const items = values.slice(offset, offset + limit).map((value, position) => select(value, offset + position));
  const next = offset + items.length;
  return { total: values.length, offset, ...(next < values.length ? { nextOffset: next } : {}), items };
}

function nodeText(node: PptxOfficeMathNode): string {
  return node.children.flatMap(child => child.kind === 'text' ? [child.text] : []).join('');
}

function currentSlot(node: PptxOfficeMathNode, namespace: string | null): string | undefined {
  if (node.namespaceUri !== namespace) return undefined;
  if (node.name === 't' && !children(node).length) return nodeText(node);
  if (mathArguments.has(node.name) && node.linear !== undefined) return node.linear;
  if (mathArguments.has(node.name) && node.children.every(child =>
    child.kind === 'element' ? child.name === 'argPr' && child.namespaceUri === namespace : !child.text.trim())) return '';
  return undefined;
}

function projection(node: PptxOfficeMathNode, address: string, namespace: string | null) {
  const expected = address ? currentSlot(node, namespace) : undefined;
  const text = expected ?? nodeText(node);
  return {
    address, name: node.name, namespaceUri: node.namespaceUri, childCount: children(node).length,
    ...(text ? { text: text.slice(0, 280), ...(text.length > 280 ? { textLength: text.length } : {}) } : {}),
    editable: expected !== undefined,
  };
}

export function selectPptxOfficeMath(text: Text | undefined, options: Fields, offset: number, limit: number) {
  const paragraphs = text?.paragraphs ?? [];
  const paragraphIndex = options.paragraph === undefined ? undefined : index(options.paragraph, 'paragraph');
  const formulae = (paragraph: Text['paragraphs'][number] | undefined) =>
    (paragraph?.runs ?? []).flatMap(run => run.math ? [{ math: run.math, text: run.text ?? '' }] : []);
  if (options.equation === undefined && options.address === undefined) {
    if (paragraphIndex !== undefined && paragraphIndex >= paragraphs.length) throw new Error('PPTX 公式段落已不存在。');
    const listed = paragraphIndex === undefined
      ? paragraphs.flatMap((paragraph, position) => formulae(paragraph).map(value => ({ ...value, paragraph: position })))
      : formulae(paragraphs[paragraphIndex]).map(value => ({ ...value, paragraph: paragraphIndex }));
    return { equations: page(listed, offset, limit, ({ math, text: preview, paragraph }) => ({
      ...pptxMathOverview(math), paragraph, equation: math.ordinal, text: preview.slice(0, 360),
    })) };
  }
  const paragraph = paragraphIndex ?? 0;
  const equation = options.equation === undefined ? 0 : index(options.equation, 'equation');
  const formula = formulae(paragraphs[paragraph]).find(({ math }) => math.ordinal === equation);
  if (!formula) throw new Error('PPTX 公式已失效或不存在，请重新读取形状中的公式。');
  const address = options.address ?? '';
  if (typeof address !== 'string' || !mathAddressPattern.test(address)) throw new TypeError('需要有效的 PPTX 公式子式地址。');
  let selected = formula.math.ast;
  if (address) for (const step of address.split('.')) {
    const next = children(selected)[Number(step)];
    if (!next) throw new Error('PPTX 公式子式已失效或不存在，请重新读取公式。');
    selected = next;
  }
  const namespace = formula.math.ast.namespaceUri;
  const expected = address ? currentSlot(selected, namespace) : undefined;
  return {
    formula: { ...pptxMathOverview(formula.math), paragraph, equation },
    node: {
      ...projection(selected, address, namespace),
      attributes: selected.attributes.slice(0, 24).map(attribute => ({ ...attribute, value: attribute.value.slice(0, 240) })),
      ...(selected.attributes.length > 24 ? { attributeCount: selected.attributes.length } : {}),
      ...(expected !== undefined && expected.length <= 4096 ? { expected } : {}),
    },
    children: page(children(selected), offset, limit, (child, position) =>
      projection(child, address ? address + '.' + position : String(position), namespace)),
  };
}
