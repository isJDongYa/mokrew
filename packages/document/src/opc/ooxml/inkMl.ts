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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlDocument, OoxmlXmlElement } from './types.js';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml, visitOoxmlElements } from './xmlAst.js';

export const INKML_NAMESPACE = 'http://www.w3.org/2003/InkML';
function optional<K extends string, V>(name: K, value: V | undefined): Partial<Record<K, V>> {
    const field: Partial<Record<K, V>> = {};
    if (value !== undefined) field[name] = value;
    return field;
}
const elementAttribute = (element: OoxmlXmlElement, name: string) => getOoxmlAttribute(element, undefined, name);
function allElements(root: OoxmlXmlElement) {
    const elements = [root];
    for (const child of childOoxmlElements(root)) visitOoxmlElements({ kind: 'document', children: [child] }, element => elements.push(element));
    return elements;
}
function descendantsByLocalName(root: OoxmlXmlElement, name: string) {
    return allElements(root).slice(1).filter(element => element.name.localName === name);
}
function elementText(node: OoxmlXmlElement): string {
    return node.children.map(child => child.kind === 'element' ? elementText(child)
        : child.kind === 'text' || child.kind === 'cdata' ? child.value : '').join('');
}

export function parseInkMl(source: string | OoxmlXmlDocument, partPath: string) {
    if (!source)
        return undefined;
    const document = typeof source === 'string' ? parseOoxmlXml(source, partPath) : source;
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.namespaceUri === INKML_NAMESPACE && node.name.localName === 'ink');
    if (!root)
        return undefined;
    return projectInkMl(root, partPath);
}

export function projectInkMl(root: OoxmlXmlElement, partPath: string) {
    const traceFormats = allElements(root)
        .filter((element) => element.name.namespaceUri === INKML_NAMESPACE && element.name.localName === 'traceFormat')
        .map((format) => ({
        ...optional('id', xmlId(format)),
        channels: descendantsByLocalName(format, 'channel')
            .filter((channel) => channel.name.namespaceUri === INKML_NAMESPACE)
            .map((channel) => ({
            ...optional('id', xmlId(channel)),
            name: elementAttribute(channel, 'name') ?? '',
            ...optional('type', elementAttribute(channel, 'type')),
            ...optional('defaultValue', elementAttribute(channel, 'default')),
            ...optional('min', finiteNumber(elementAttribute(channel, 'min'))),
            ...optional('max', finiteNumber(elementAttribute(channel, 'max'))),
            ...optional('orientation', elementAttribute(channel, 'orientation')),
            ...optional('respectTo', elementAttribute(channel, 'respectTo')),
            ...optional('units', elementAttribute(channel, 'units')),
        })).filter(({ name }) => Boolean(name)),
    }));
    const brushes = allElements(root)
        .filter((element) => element.name.namespaceUri === INKML_NAMESPACE && element.name.localName === 'brush')
        .map((brush) => {
        const properties = descendantsByLocalName(brush, 'brushProperty')
            .filter((property) => property.name.namespaceUri === INKML_NAMESPACE)
            .flatMap((property) => {
            const name = elementAttribute(property, 'name');
            const value = elementAttribute(property, 'value');
            return name && value !== undefined ? [{
                    name,
                    value,
                    ...optional('units', elementAttribute(property, 'units')),
                }] : [];
        });
        const value = (name: string) => properties.find((property) => property.name === name)?.value;
        const width = finiteNumber(value('width'));
        return {
            ...optional('id', xmlId(brush)),
            ...optional('brushRef', elementAttribute(brush, 'brushRef')),
            properties,
            ...optional('color', value('color')),
            ...optional('width', width),
            ...optional('height', finiteNumber(value('height')) ?? width),
            ...optional('tip', value('tip')),
        };
    });
    const contexts = allElements(root)
        .filter((element) => element.name.namespaceUri === INKML_NAMESPACE && element.name.localName === 'context')
        .map((context) => ({
        ...optional('id', xmlId(context)),
        ...optional('contextRef', elementAttribute(context, 'contextRef')),
        ...optional('canvasRef', elementAttribute(context, 'canvasRef')),
        ...optional('canvasTransformRef', elementAttribute(context, 'canvasTransformRef')),
        ...optional('traceFormatRef', elementAttribute(context, 'traceFormatRef')),
        ...optional('inkSourceRef', elementAttribute(context, 'inkSourceRef')),
        ...optional('brushRef', elementAttribute(context, 'brushRef')),
        ...optional('timestampRef', elementAttribute(context, 'timestampRef')),
    }));
    const traceFormatById = new Map(traceFormats.flatMap((format) => format.id ? [[`#${format.id}`, format]] : []));
    const contextById = new Map(contexts.flatMap((context) => context.id ? [[`#${context.id}`, context]] : []));
    const traces = allElements(root)
        .filter((element) => element.name.namespaceUri === INKML_NAMESPACE && element.name.localName === 'trace')
        .map((trace) => {
        const raw = elementText(trace).trim();
        const contextRef = elementAttribute(trace, 'contextRef');
        const format = traceFormatById.get(contextRef ? contextById.get(contextRef)?.traceFormatRef ?? '' : '')
            ?? traceFormats[0];
        const samples = parseInkTraceSamples(raw);
        return {
            ...optional('id', xmlId(trace)),
            ...optional('type', elementAttribute(trace, 'type')),
            ...optional('continuation', elementAttribute(trace, 'continuation')),
            ...optional('priorRef', elementAttribute(trace, 'priorRef')),
            ...optional('contextRef', contextRef),
            ...optional('brushRef', elementAttribute(trace, 'brushRef')),
            ...optional('duration', finiteNumber(elementAttribute(trace, 'duration'))),
            ...optional('timeOffset', finiteNumber(elementAttribute(trace, 'timeOffset'))),
            raw,
            samples,
            points: inkTracePoints(samples, format?.channels ?? []),
        };
    });
    let bounds: { minX: number; minY: number; maxX: number; maxY: number } | undefined;
    for (const trace of traces) {
        for (const { x, y } of trace.points) {
            if (bounds) {
                bounds.minX = Math.min(bounds.minX, x);
                bounds.minY = Math.min(bounds.minY, y);
                bounds.maxX = Math.max(bounds.maxX, x);
                bounds.maxY = Math.max(bounds.maxY, y);
            } else bounds = { minX: x, minY: y, maxX: x, maxY: y };
        }
    }
    return {
        partPath,
        mimeType: 'application/inkml+xml',
        ast: parseInkElement(root),
        traceFormats,
        brushes,
        contexts,
        traces,
        ...optional('bounds', bounds),
    };
}

interface InkElement {
    kind: 'element';
    name: string;
    namespaceUri: string;
    attributes: { name: string; namespaceUri: string; value: string }[];
    children: (InkElement | { kind: 'text'; text: string })[];
}

type InkEncoding = 'explicit' | 'single-difference' | 'second-difference';
export function parseInkElement(element: OoxmlXmlElement): InkElement {
    return {
        kind: 'element',
        name: element.name.localName,
        namespaceUri: element.name.namespaceUri,
        attributes: element.attributes.map((attribute) => ({
            name: attribute.name.localName,
            namespaceUri: attribute.name.namespaceUri,
            value: attribute.value,
        })),
        children: element.children.flatMap<InkElement['children'][number]>((child) => {
            if (child.kind === 'element')
                return [parseInkElement(child)];
            if (child.kind === 'text' || child.kind === 'cdata')
                return [{ kind: 'text', text: child.value }];
            return [];
        }),
    };
}

export function parseInkTraceSamples(raw: string) {
    const previous: (number | null)[] = [];
    const beforePrevious: (number | null)[] = [];
    const previousMode: InkEncoding[] = [];
    const previousEncoded: number[] = [];
    return raw.split(/\s*,\s*/u).filter(Boolean).map((point) => {
        const tokens = [...point.matchAll(/([!'"]?)([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|[?*TF])/gu)];
        const values: (number | null)[] = [];
        const modes: (InkEncoding | 'missing')[] = [];
        for (let index = 0; index < tokens.length; index += 1) {
            const [, prefix, source] = itemAt(tokens, index);
            const encoding = prefix === '!' ? 'explicit' : prefix === "'" ? 'single-difference'
                : prefix === '"' ? 'second-difference' : previousMode[index] ?? 'explicit';
            const mode = source === '?' ? 'missing' : encoding;
            const encoded = source === '*' ? previousEncoded[index] ?? null : source === 'T' ? 1 : source === 'F' ? 0 : finiteNumber(source) ?? null;
            const prior = previous[index];
            const priorPrior = beforePrevious[index];
            const resolved = encoded === null
                ? null
                : mode === 'single-difference' && prior !== null && prior !== undefined
                    ? prior + encoded
                    : mode === 'second-difference' && prior !== null && prior !== undefined && priorPrior !== null && priorPrior !== undefined
                        ? (2 * prior) - priorPrior + encoded
                        : encoded;
            values.push(resolved);
            modes.push(mode);
            previousMode[index] = encoding;
            if (encoded !== null) previousEncoded[index] = encoded;
        }
        for (let index = 0; index < values.length; index += 1) {
            beforePrevious[index] = previous[index] ?? null;
            previous[index] = values[index] ?? null;
        }
        return { values, modes };
    });
}

export function inkTracePoints(samples: readonly { values: readonly (number | null)[] }[], channels: readonly { name: string }[]) {
    const names = channels.length > 0 ? channels.map(({ name }) => name.toUpperCase()) : ['X', 'Y', 'F', 'T'];
    const xIndex = Math.max(0, names.indexOf('X'));
    const yIndex = names.indexOf('Y') >= 0 ? names.indexOf('Y') : 1;
    const pressureIndex = names.indexOf('F');
    const timeIndex = names.indexOf('T');
    return samples.flatMap(({ values }) => {
        const x = values[xIndex];
        const y = values[yIndex];
        if (x === null || x === undefined || y === null || y === undefined)
            return [];
        const pressure = pressureIndex >= 0 ? values[pressureIndex] : undefined;
        const time = timeIndex >= 0 ? values[timeIndex] : undefined;
        return [{
                x,
                y,
                ...(pressure !== null && pressure !== undefined ? { pressure } : {}),
                ...(time !== null && time !== undefined ? { time } : {}),
            }];
    });
}

export function xmlId(element: OoxmlXmlElement) {
    return element.attributes.find(({ name }) => name.localName === 'id')?.value;
}

export function finiteNumber(value: string | undefined) {
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}

