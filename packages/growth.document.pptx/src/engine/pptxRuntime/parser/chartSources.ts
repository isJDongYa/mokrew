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
import { readChartSourceExtensions } from './chartLabelExtensions.js';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxChartCache, PptxChartPoint, PptxChartSeriesSources, PptxChartSource } from '../ast/chartSources.js';

type ChartNode = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
const cacheNames = {
  strRef: 'strCache', numRef: 'numCache', multiLvlStrRef: 'multiLvlStrCache', strLit: 'strLit', numLit: 'numLit',
} as const;

function isSourceKind(name: string): name is keyof typeof cacheNames {
  return Object.hasOwn(cacheNames, name);
}

function nodes(node: ChartNode | undefined, name?: string): ChartNode[] {
  return node ? childOoxmlElements(node, node.name.namespaceUri, name) : [];
}

function child(node: ChartNode | undefined, name: string): ChartNode | undefined {
  return nodes(node, name)[0];
}

function text(node: ChartNode | undefined): string {
  return node?.children.map(item => 'value' in item ? item.value : '').join('') ?? '';
}

function unsigned(value: string | undefined): number | undefined {
  const token = value?.trim();
  if (!token || !/^\+?\d+$/u.test(token)) return undefined;
  const number = Number(token);
  return number <= 0xffffffff ? number : undefined;
}

function points(level: ChartNode): readonly PptxChartPoint[] {
  return Object.freeze(nodes(level, 'pt').flatMap(point => {
    const index = unsigned(getOoxmlAttribute(point, '', 'idx'));
    return index === undefined ? [] : [Object.freeze({ index, value: text(child(point, 'v')) })];
  }).sort((left, right) => left.index - right.index));
}

function readSource(owner: ChartNode | undefined): PptxChartSource | undefined {
  if (!owner) return undefined;
  const source = nodes(owner).find(node => isSourceKind(node.name.localName));
  if (!source) {
    const literal = child(owner, 'v');
    return literal ? Object.freeze({ kind: 'literal', literal: text(literal) }) : undefined;
  }
  const kind = source.name.localName;
  if (!isSourceKind(kind)) return undefined;
  const formula = child(source, 'f');
  const cacheKind = cacheNames[kind];
  const cache = kind === cacheKind ? source : child(source, cacheKind);
  const formatCode = child(cache, 'formatCode');
  const parsed: PptxChartCache | undefined = cache && Object.freeze({
    kind: cacheKind, ...optionalField('count', unsigned(getOoxmlAttribute(child(cache, 'ptCount'), '', 'val'))),
    ...(formatCode ? { formatCode: text(formatCode) } : {}),
    levels: Object.freeze((cacheKind === 'multiLvlStrCache' ? nodes(cache, 'lvl') : [cache]).map(points)),
  });
  return Object.freeze({ kind, ...readChartSourceExtensions(source), ...(formula ? { formula: text(formula) } : {}), ...(parsed ? { cache: parsed } : {}) });
}

export function readPptxChartSeriesSources(series: ChartNode, chartNamespace = series.name.namespaceUri): PptxChartSeriesSources {
  const keys = { name: 'tx', categories: 'cat', values: 'val', xValues: 'xVal', yValues: 'yVal', bubbleSizes: 'bubbleSize' } as const;
  return Object.freeze(Object.fromEntries(Object.entries(keys).flatMap(([key, node]) => {
    const source = readSource(childOoxmlElements(series, chartNamespace, node)[0]);
    return source ? [[key, source]] : [];
  })));
}
