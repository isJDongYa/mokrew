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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

const svgNamespace = 'http://www.w3.org/2000/svg';
const xlinkNamespace = 'http://www.w3.org/1999/xlink';
const shapes = new Set(['circle', 'ellipse', 'line', 'path', 'polygon', 'polyline', 'rect', 'text', 'tspan', 'textPath', 'use']);
const definitions = new Set(['defs', 'symbol']);
const resources = new Set(['clipPath', 'mask', 'marker', 'pattern', 'linearGradient', 'radialGradient', 'filter']);

type SvgElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Paint = { channel: 'fill' | 'stroke'; color: string; width?: number };
type SvgPaintCommand = { sourceHash: unknown; paint: unknown; targets: unknown };
const elements = (part: Pick<SvgElement, 'children'>) => part.children.filter((node): node is SvgElement => node.kind === 'element');
const attribute = (node: SvgElement, name: string, ns = '') =>
  node.attributes.find(item => item.name.localName === name && item.name.namespaceUri === ns)?.value;

function validatedPaint(value: unknown): Paint {
  if (!value || typeof value !== 'object' || !('channel' in value) || !('color' in value)
      || (value.channel !== 'fill' && value.channel !== 'stroke') || typeof value.color !== 'string' || !/^#[A-Fa-f0-9]{6}$/u.test(value.color)) {
    throw new TypeError('PPTX SVG paint requires a solid RGB color and a fill or stroke channel');
  }
  const width = 'width' in value ? value.width : undefined;
  if (width !== undefined && (value.channel !== 'stroke' || typeof width !== 'number' || !Number.isFinite(width) || width <= 0 || width > 10_000)) {
    throw new RangeError('PPTX SVG stroke width must be a positive SVG length of at most 10000');
  }
  return { channel: value.channel, color: value.color.toLowerCase(), ...optionalField('width', width) };
}

function editableSvgNodes(root: SvgElement) {
  const byId = new Map<string, SvgElement>();
  const duplicateIds = new Set<string>();
  const nodes: { node: SvgElement; definition: boolean; resource: boolean }[] = [];
  const index = (node: SvgElement, definition: boolean, resource: boolean) => {
    const svg = node.name.namespaceUri === svgNamespace;
    nodes.push({ node, definition, resource });
    const id = attribute(node, 'id');
    if (id && svg) {
      if (byId.has(id)) duplicateIds.add(id);
      byId.set(id, node);
    }
    for (const child of elements(node)) index(child, definition || definitions.has(node.name.localName),
      resource || !svg || resources.has(node.name.localName));
  };
  index(root, false, false);

  const reference = (node: SvgElement) => {
    const href = attribute(node, 'href') ?? attribute(node, 'href', xlinkNamespace);
    const id = href?.startsWith('#') ? href.slice(1) : '';
    return id && !duplicateIds.has(id) ? byId.get(id) : undefined;
  };
  const reserved = new Set<SvgElement>();
  const painted = new Set<SvgElement>();
  const reach = (node: SvgElement, visited: Set<SvgElement>) => {
    if (visited.has(node) || node.name.namespaceUri !== svgNamespace) return;
    visited.add(node);
    if (node.name.localName === 'use') {
      const target = reference(node);
      if (target) reach(target, visited);
    }
    for (const child of elements(node)) reach(child, visited);
  };
  for (const { node, definition, resource } of nodes) {
    if (node.name.localName !== 'use' || node.name.namespaceUri !== svgNamespace || (definition && !resource)) continue;
    const target = reference(node);
    if (target) reach(target, resource ? reserved : painted);
  }
  return nodes.map(({ node, definition, resource }) => node.name.namespaceUri === svgNamespace
    && shapes.has(node.name.localName) && !resource && !reserved.has(node) && (!definition || painted.has(node)) ? node : undefined);
}

// Use a declaration boundary that won't close an authored string, quoted data URL or comment.
function appendDeclarations(source: string, declarations: string) {
  let quote = '';
  let comment = false;
  let escaped = false;
  const groups: string[] = [];
  for (let index = 0; index < source.length; index++) {
    const char = source.charAt(index);
    const next = source[index + 1];
    if (comment) {
      if (char === '*' && next === '/') { comment = false; index++; }
    } else if (escaped) {
      escaped = false;
    } else if (char === '\\') {
      escaped = true;
    } else if (quote) {
      if (char === quote || char === '\n' || char === '\r' || char === '\f') quote = '';
    } else if (char === '"' || char === "'") {
      quote = char;
    } else if (char === '/' && next === '*') {
      comment = true;
      index++;
    } else if (char === '(' || char === '[' || char === '{') {
      groups.push(char === '(' ? ')' : char === '[' ? ']' : '}');
    } else if (char === groups.at(-1)) {
      groups.pop();
    }
  }
  // Complete any open lexical construct before starting the new property.
  return source + (escaped ? '\n' : '') + (comment ? '*/' : quote) + groups.reverse().join('') + ';' + declarations;
}

export function paintPptxSvg(bytes: Uint8Array, command: SvgPaintCommand): Buffer {
  if (bytes.byteLength > 12 * 1024 * 1024) throw new RangeError('PPTX SVG picture is too large to recolor');
  if (typeof command.sourceHash !== 'string' || command.sourceHash !== sha256Hex(bytes)) {
    throw new Error('PPTX SVG source changed before paint could be saved');
  }
  const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  if (/<!DOCTYPE\b/iu.test(source)) throw new TypeError('PPTX SVG paint requires a standalone SVG document');
  const document = parseOoxmlXml(source, 'SVG picture', { maxElements: 100_000, maxDepth: 256 });
  const root = elements(document)[0];
  if (root?.name.namespaceUri !== svgNamespace || root.name.localName !== 'svg') throw new TypeError('PPTX graphic is not SVG');

  const paint = validatedPaint(command.paint);
  if (!isList(command.targets) || !command.targets.length || command.targets.length > 100_000
      || new Set(command.targets).size !== command.targets.length) throw new TypeError('PPTX SVG paint needs distinct target nodes');
  const allowed = editableSvgNodes(root);
  const styles = paint.channel + ':' + paint.color + ' !important;'
    + (paint.width === undefined ? '' : 'stroke-width:' + paint.width + ' !important;');
  for (const index of command.targets) {
    const target = typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 ? allowed[index] : undefined;
    if (!target) throw new RangeError('Invalid or nonpaintable PPTX SVG target');
    const before = attribute(target, 'style') ?? '';
    if (before === styles || before.endsWith(';' + styles)) continue;
    const after = before ? appendDeclarations(before, styles) : styles;
    setOoxmlAttribute(target, ooxmlName('', 'style', ''), after);
  }
  const output = Buffer.from(serializeOoxmlXml(document), 'utf8');
  if (output.byteLength > 12 * 1024 * 1024) throw new RangeError('PPTX SVG picture is too large after applying paint');
  return output;
}
