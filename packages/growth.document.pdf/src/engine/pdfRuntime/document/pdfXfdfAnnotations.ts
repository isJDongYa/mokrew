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
import { isBox } from '@mokrew/contracts/pdf-values';
import { setOptionalField, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { getOoxmlAttribute, childOoxmlElements, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { deflateSync, inflateSync } from 'node:zlib';
import { escapePdfXfdfText as escape, parsePdfXfdfRoot, xfdfChildren, xfdfNamespace } from './pdfXfdf.js';

type XmlElement = OoxmlXmlElement;
const elements = (node: Parameters<typeof xfdfChildren>[0], name?: string): XmlElement[] => xfdfChildren(node, name);
const subtypes = ['Text', 'FreeText', 'Line', 'Square', 'Circle', 'Polygon', 'PolyLine', 'Highlight',
  'Underline', 'Squiggly', 'StrikeOut', 'Stamp', 'Caret', 'Ink', 'Popup', 'Redact', 'FileAttachment'] as const;
export type XfdfSubtype = typeof subtypes[number];
export type XfdfRect = [number, number, number, number];
export type XfdfAnnotation = {
  subtype: XfdfSubtype;
  pageNumber: number;
  rect: XfdfRect;
  name?: string;
  title?: string;
  subject?: string;
  createdAt?: string;
  modifiedAt?: string;
  contents?: string;
  richText?: string;
  flags?: number;
  color?: number[];
  interiorColor?: number[];
  opacity?: number;
  width?: number;
  style?: string;
  dash?: number[];
  iconName?: string;
  symbol?: string;
  open?: boolean;
  inReplyTo?: string;
  replyType?: string;
  state?: string;
  stateModel?: string;
  quadPoints?: number[];
  linePoints?: number[];
  lineEndings?: [string, string];
  vertices?: number[];
  inkList?: number[][];
  intent?: string;
  defaultAppearance?: string;
  defaultStyle?: string;
  justification?: number;
  inset?: number[];
  overlayText?: string;
  repeat?: boolean;
  attachment?: { filename: string; contentType?: string; bytes: Uint8Array };
  popup?: XfdfAnnotation;
};

export const xfdfSubtype = (tag: string) => subtypes.find(subtype => subtype.toLowerCase() === tag);
const flags = ['invisible', 'hidden', 'print', 'nozoom', 'norotate', 'noview', 'readonly',
  'locked', 'togglenoview', 'lockedcontents'];
const endings = new Set(['None', 'Square', 'Circle', 'Diamond', 'OpenArrow', 'ClosedArrow', 'Butt',
  'ROpenArrow', 'RClosedArrow', 'Slash']);
const borderStyles: Readonly<Record<string, string>> = { solid: 'S', dash: 'D', bevelled: 'B', inset: 'I', underline: 'U' } as const;
const namedBorderStyles = new Map(Object.entries(borderStyles).map(([key, value]) => [value, key]));
const justify = ['left', 'centered', 'right'];
const states: Record<string, string[]> = { Marked: ['Marked', 'Unmarked'], Review: ['None', 'Accepted', 'Rejected', 'Cancelled', 'Completed'] };
const isMarkup = (type: XfdfSubtype) => ['Highlight', 'Underline', 'Squiggly', 'StrikeOut'].includes(type);

function xmlText(node: XmlElement): string {
  return (node.children ?? []).map(child => child.kind === 'text' || child.kind === 'cdata' ? child.value ?? ''
    : child.kind === 'element' ? xmlText(child) : '').join('');
}

function finite(value: string, label: string): number {
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(value.trim())) throw new TypeError('Invalid XFDF ' + label);
  const number = Number(value);
  if (!Number.isFinite(number) || Math.abs(number) > 1e10) throw new RangeError('XFDF ' + label + ' is outside document coordinates');
  return number;
}

function coordinates(source: string, label: string, minimum: number, step = minimum, max = 32_768) {
  const tokens = source.trim().split(/[;,\s]+/u);
  if (tokens.length < minimum || tokens.length > max || tokens.length % step) throw new TypeError('Invalid XFDF ' + label);
  return tokens.map(value => finite(value, label));
}

function rgb(source: string): number[] {
  if (!/^#[\da-f]{6}$/iu.test(source)) throw new TypeError('Invalid XFDF annotation color');
  return [1, 3, 5].map(i => Number.parseInt(source.slice(i, i + 2), 16) / 255);
}

function decodeFlags(source: string): number {
  let value = 0;
  for (const item of source.split(',').map(flag => flag.trim().toLowerCase()).filter(Boolean)) {
    const index = flags.indexOf(item);
    if (index < 0) throw new TypeError('Unsupported XFDF annotation flag: ' + item);
    value |= 1 << index;
  }
  return value;
}

const attribute = (node: OoxmlXmlElement | undefined, name: string): string | undefined =>
  getOoxmlAttribute(node, '', name);

function annotation(node: XmlElement, parentPage?: number): XfdfAnnotation {
  const type = xfdfSubtype(node.name.localName);
  if (!type) throw new TypeError('Unsupported XFDF annotation: ' + node.name.localName);
  if (type === 'Popup' && parentPage === undefined) throw new TypeError('A standalone XFDF popup needs its parent annotation');
  const attr = (key: string) => attribute(node, key);
  const page = attr('page');
  const index = page === undefined ? (parentPage ?? 0) - 1 : finite(page, 'page index');
  if (!Number.isSafeInteger(index) || index < 0 || parentPage !== undefined && index + 1 !== parentPage) throw new RangeError('Invalid XFDF annotation page');
  const box = coordinates(attr('rect') ?? '', 'rectangle', 4, 4, 4);
  if (!isBox(box)) throw new RangeError('Invalid XFDF annotation rectangle');
  const rect: XfdfRect = [Math.min(box[0], box[2]), Math.min(box[1], box[3]), Math.max(box[0], box[2]), Math.max(box[1], box[3])];
  if (rect[0] === rect[2] || rect[1] === rect[3]) throw new RangeError('XFDF annotation rectangle must have positive size');
  const data: XfdfAnnotation = { subtype: type, pageNumber: index + 1, rect };
  for (const [field, name] of [
    ['name', 'name'], ['title', 'title'], ['subject', 'subject'], ['createdAt', 'creationdate'], ['modifiedAt', 'date'],
    ['iconName', 'icon'], ['symbol', 'symbol'], ['inReplyTo', 'inreplyto'], ['replyType', 'replyType'],
    ['state', 'state'], ['stateModel', 'statemodel'], ['intent', 'intent'], ['style', 'style'],
    ['overlayText', 'overlay-text'],
  ] as const) {
    const value = attr(name);
    if (value !== undefined) data[field] = value;
  }
  if (data.inReplyTo !== undefined && !data.inReplyTo || data.name !== undefined && !data.name) throw new TypeError('Empty XFDF annotation identity');
  if (data.replyType && !['R', 'Group'].includes(data.replyType)) throw new TypeError('Invalid XFDF reply type');
  if (data.name && data.name === data.inReplyTo) throw new TypeError('XFDF annotation cannot reply to itself');
  if ((data.state !== undefined || data.stateModel !== undefined)
    && (type !== 'Text' || !data.inReplyTo || !states[data.stateModel ?? '']?.includes(data.state ?? ''))) {
    throw new TypeError('Invalid XFDF review state or missing reply parent');
  }
  for (const [field, name] of [['color', 'color'], ['interiorColor', 'interior-color']] as const) {
    const value = attr(name);
    if (value !== undefined) data[field] = rgb(value);
  }
  if (data.style !== undefined && Object.hasOwn(borderStyles, data.style)) setOptionalField(data, 'style', borderStyles[data.style]);
  const alignment = attr('justification');
  if (alignment !== undefined) {
    const index = justify.indexOf(alignment.toLowerCase().replace('-justified', ''));
    data.justification = index >= 0 ? index : finite(alignment, 'justification');
  }
  for (const [field, name] of [['flags', 'flags'], ['opacity', 'opacity'], ['width', 'width']] as const) {
    const value = attr(name);
    if (value !== undefined) data[field] = field === 'flags' ? decodeFlags(value) : finite(value, name);
  }
  if (data.opacity !== undefined && (data.opacity < 0 || data.opacity > 1)) throw new RangeError('Invalid XFDF opacity');
  if (data.width !== undefined && data.width < 0) throw new RangeError('Invalid XFDF border width');
  if (data.justification !== undefined && ![0, 1, 2].includes(data.justification)) throw new RangeError('Invalid XFDF text justification');
  for (const [field, name] of [['open', 'open'], ['repeat', 'repeat']] as const) {
    const value = attr(name) ?? (type === 'Popup' && name === 'open' ? attr('Open') : undefined);
    if (value === undefined) continue;
    if (!['true', 'false', 'yes', 'no', '1', '0'].includes(value)) throw new TypeError('Invalid XFDF ' + name);
    data[field] = ['true', 'yes', '1'].includes(value);
  }
  for (const [field, name] of [['contents', 'contents'], ['defaultAppearance', 'defaultappearance'], ['defaultStyle', 'defaultstyle']] as const) {
    const child = elements(node, name)[0];
    if (!child) continue;
    if (childOoxmlElements(child, undefined, undefined).length) throw new TypeError('XFDF ' + name + ' requires text');
    data[field] = xmlText(child);
  }
  const rich = elements(node, 'contents-richtext')[0];
  if (rich) {
    const body = childOoxmlElements(rich, 'http://www.w3.org/1999/xhtml', 'body')[0];
    if (body) {
      data.richText = serializeOoxmlXml({ kind: 'document', children: [body] });
      if (data.contents === undefined) data.contents = xmlText(body);
    }
  }
  const dash = attr('dashes');
  if (dash) {
    data.dash = coordinates(dash, 'dash pattern', 1, 1, 64);
    if (data.dash.some(value => value < 0) || !data.dash.some(value => value > 0)) throw new RangeError('Invalid XFDF dash pattern');
  }
  const inset = attr('fringe');
  if (inset) data.inset = coordinates(inset, 'border inset', 4, 4, 4);
  const quad = attr('coords');
  if (isMarkup(type) || quad !== undefined) data.quadPoints = coordinates(quad ?? '', 'markup coordinates', 8);
  if (type === 'Line') {
    data.linePoints = [...coordinates(attr('start') ?? '', 'line start', 2, 2, 2), ...coordinates(attr('end') ?? '', 'line end', 2, 2, 2)];
  }
  if (type === 'FreeText' && data.intent === undefined) setOptionalField(data, 'intent', attr('tail'));
  else if (attr('head') !== undefined || attr('tail') !== undefined) {
    data.lineEndings = [attr('head') ?? 'None', attr('tail') ?? 'None'];
    if (!data.lineEndings.every(value => endings.has(value))) throw new TypeError('Unsupported XFDF line ending');
  }
  if (type === 'Polygon' || type === 'PolyLine') {
    const child = elements(node, 'vertices')[0];
    data.vertices = coordinates(child ? xmlText(child) : '', 'vertices', type === 'Polygon' ? 6 : 4, 2);
  }
  if (type === 'Ink') {
    const paths = elements(elements(node, 'inklist')[0] ?? { children: [] }, 'gesture');
    if (!paths.length || paths.length > 500) throw new TypeError('XFDF ink must contain one or more paths');
    data.inkList = paths.map(gesture => coordinates(xmlText(gesture), 'ink path', 4, 2));
  }
  if (type === 'FileAttachment') {
    const filename = attr('file') ?? attr('File');
    const payload = elements(node, 'data')[0];
    if (!filename || !payload) throw new TypeError('An XFDF file attachment requires an embedded payload and filename');
    const mode = attribute(payload, 'mode');
    const encoding = attribute(payload, 'encoding');
    const filter = attribute(payload, 'filter');
    const source = xmlText(payload);
    if (!['raw', 'filtered'].includes(mode ?? '')) throw new TypeError('Invalid XFDF attachment stream mode');
    let bytes: Uint8Array;
    if (encoding === 'hex') {
      const hex = source.replace(/\s+/gu, '');
      if (!/^(?:[\da-f]{2})+$/iu.test(hex)) throw new TypeError('Invalid XFDF attachment hex data');
      bytes = Buffer.from(hex, 'hex');
    } else if (encoding === 'ascii' && /^[\x00-\x7f]+$/u.test(source)) bytes = Buffer.from(source, 'ascii');
    else throw new TypeError('Unsupported XFDF attachment stream encoding');
    const length = attribute(payload, 'length');
    if (length !== undefined && finite(length, 'attachment length') !== bytes.length) throw new RangeError('Incorrect XFDF attachment stream length');
    if (mode === 'raw' && filter) {
      if (filter !== 'FlateDecode') throw new RangeError('Unsupported XFDF attachment stream filter: ' + filter);
      bytes = inflateSync(bytes, { maxOutputLength: 4_000_000 });
    }
    if (bytes.length > 4_000_000) throw new RangeError('XFDF attachment exceeds the supported file size');
    const size = attr('size');
    if (size !== undefined && finite(size, 'attachment size') !== bytes.length) throw new RangeError('Incorrect XFDF attachment size');
    data.attachment = { filename, ...optionalField('contentType', attr('mimetype')?.replace(/#2f/giu, '/')), bytes };
  }
  const popups = elements(node, 'popup');
  if (popups.length > 1 || popups.length && type === 'Popup') throw new TypeError('Invalid XFDF popup nesting');
  if (popups[0]) data.popup = annotation(popups[0], data.pageNumber);
  return data;
}

export function parsePdfXfdfAnnotations(bytes: Uint8Array,model?:Parameters<typeof parsePdfXfdfRoot>[1]): XfdfAnnotation[] {
  const root = parsePdfXfdfRoot(bytes,model);
  const nodes = elements(root, 'annots').flatMap(container => elements(container));
  if (nodes.length > 1000) throw new RangeError('An XFDF file can import up to 1,000 annotations at a time');
  return nodes.map(node => annotation(node));
}

function hexColor(channels: number[]): string | undefined {
  if (!channels.every(channel => Number.isFinite(channel) && channel >= 0 && channel <= 1)) return undefined;
  const rgb = channels.length === 1 ? [itemAt(channels,0), itemAt(channels,0), itemAt(channels,0)]
    : channels.length === 4 ? channels.slice(0, 3).map(value => (1 - value) * (1 - itemAt(channels,3))) : channels;
  return rgb.length === 3 ? '#' + rgb.map(value => Math.round(value * 255).toString(16).padStart(2, '0')).join('').toUpperCase() : undefined;
}

const pairs = (values: number[]) => values.reduce<string[]>((result, value, index) => {
  if (index % 2 === 0) result.push(value + ',' + values[index + 1]);
  return result;
}, []).join(';');

function markup(annotation: XfdfAnnotation, indent: string): string {
  const tag = annotation.subtype.toLowerCase();
  const attrs: Record<string, string | number | boolean | undefined> = {
    page: annotation.pageNumber - 1, rect: annotation.rect.join(','), name: annotation.name, title: annotation.title,
    subject: annotation.subject, creationdate: annotation.createdAt, date: annotation.modifiedAt,
    flags: annotation.flags === undefined ? undefined : flags.filter((_, i) => (annotation.flags ?? 0) & 1 << i).join(','),
    color: annotation.color && hexColor(annotation.color), 'interior-color': annotation.interiorColor && hexColor(annotation.interiorColor),
    opacity: annotation.opacity, width: annotation.width, style: annotation.style && (namedBorderStyles.get(annotation.style) ?? annotation.style), dashes: annotation.dash?.join(','),
    icon: annotation.iconName, symbol: annotation.symbol, [annotation.subtype === 'Popup' ? 'Open' : 'open']: annotation.open === undefined ? undefined : annotation.open ? 'yes' : 'no',
    inreplyto: annotation.inReplyTo, replyType: annotation.replyType, state: annotation.state, statemodel: annotation.stateModel,
    coords: annotation.quadPoints?.join(','), start: annotation.linePoints?.slice(0, 2).join(','), end: annotation.linePoints?.slice(2).join(','),
    head: annotation.lineEndings?.[0], tail: annotation.subtype === 'FreeText' && annotation.intent !== 'FreeText' ? annotation.intent : annotation.lineEndings?.[1],
    intent: annotation.subtype === 'FreeText' ? undefined : annotation.intent,
    justification: annotation.justification === undefined ? undefined : justify[annotation.justification],
    fringe: annotation.inset?.join(','), 'overlay-text': annotation.overlayText, repeat: annotation.repeat,
    file: annotation.attachment?.filename, mimetype: annotation.attachment?.contentType,
    size: annotation.attachment?.bytes.length,
  };
  const start = indent + '<' + tag + Object.entries(attrs).map(([name, value]) =>
    value === undefined ? '' : ' ' + name + '="' + escape(String(value), true) + '"').join('');
  const nested: string[] = [];
  const content = (tag: string, value?: string) => {
    if (value !== undefined) nested.push(indent + '  <' + tag + '>' + escape(value) + '</' + tag + '>');
  };
  content('contents', annotation.contents);
  if (annotation.richText) nested.push(indent + '  <contents-richtext>' + annotation.richText + '</contents-richtext>');
  content('defaultappearance', annotation.defaultAppearance);
  content('defaultstyle', annotation.defaultStyle);
  if (annotation.vertices) content('vertices', pairs(annotation.vertices));
  if (annotation.inkList?.length) {
    nested.push(indent + '  <inklist>');
    for (const path of annotation.inkList) nested.push(indent + '    <gesture>' + pairs(path) + '</gesture>');
    nested.push(indent + '  </inklist>');
  }
  if (annotation.attachment) {
    const compressed = deflateSync(annotation.attachment.bytes);
    nested.push(indent + '  <data length="' + compressed.length + '" filter="FlateDecode" mode="raw" encoding="hex">'
      + compressed.toString('hex').toUpperCase() + '</data>');
  }
  if (annotation.popup) nested.push(markup(annotation.popup, indent + '  '));
  return nested.length ? start + '>\n' + nested.join('\n') + '\n' + indent + '</' + tag + '>' : start + '/>';
}

export function serializePdfXfdfAnnotations(annotations: XfdfAnnotation[], filename: string, ids=''): string {
  return '<?xml version="1.0" encoding="UTF-8"?>\n<xfdf xmlns="' + xfdfNamespace + '" xml:space="preserve">\n'
    + ids + '  <f href="' + escape(filename, true) + '"/>\n  <annots>\n' + annotations.map(item => markup(item, '    ')).join('\n')
    + '\n  </annots>\n</xfdf>\n';
}
