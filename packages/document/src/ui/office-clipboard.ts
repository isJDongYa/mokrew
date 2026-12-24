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
import { allowedFormat, clipboardHref, type ClipboardRun } from '../clipboard.js';
import { itemAt, object, type Fields } from '@mokrew/contracts/field-values';

export type OfficePasteMode = 'source' | 'destination' | 'plain';
export type OfficeClipboardData = { plain: string; html?: string; images?: Blob[] };

export const qualifiedImages = new Set(['image/png', 'image/jpeg', 'image/gif']);
const blocks = new Set(['P', 'DIV', 'PRE', 'LI', 'BLOCKQUOTE', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'TR']);
const ignored = new Set(['SCRIPT', 'STYLE', 'META', 'LINK', 'HEAD', 'TEMPLATE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG']);
export const normalizeNewlines = (text: string) => text.replace(/\r\n?/gu, '\n');
export async function readOfficeClipboard(mode: OfficePasteMode): Promise<OfficeClipboardData> {
  if (mode === 'plain') return { plain: await navigator.clipboard.readText() };
  const images: Blob[] = [];
  const result: OfficeClipboardData = { plain: '', images };
  let clipboard: ClipboardItems;
  try { clipboard = await navigator.clipboard.read() }
  catch { return { plain: await navigator.clipboard.readText() } }
  for (const item of clipboard) {
    if (item.types.includes('text/plain') && !result.plain) result.plain = await (await item.getType('text/plain')).text();
    if (item.types.includes('text/html') && !result.html) result.html = await (await item.getType('text/html')).text();
    const type = item.types.find(value => qualifiedImages.has(value));
    if (type) images.push(await item.getType(type));
  }
  return result;
}

function formatCss(color: string): string | undefined {
  if (!color || !CSS.supports('color',color)) return undefined;
  const context = document.createElement('canvas').getContext('2d');
  if (!context) return undefined;
  context.fillStyle = color;
  const serialized = context.fillStyle;
  if (/^#[\da-f]{6}$/iu.test(serialized)) return serialized.slice(1).toUpperCase();
  return undefined;
}

function directClipboardFormat(node: HTMLElement): Fields {
  const style = node.style;
  const tag = node.tagName;
  const format: Fields = {};
  if (tag === 'STRONG' || tag === 'B' || style.fontWeight) format.bold = tag === 'STRONG' || tag === 'B'
    || style.fontWeight === 'bold' || Number(style.fontWeight) >= 600;
  if (tag === 'I' || tag === 'EM' || style.fontStyle) format.italic = tag === 'I' || tag === 'EM'
    || style.fontStyle.startsWith('italic') || style.fontStyle.startsWith('oblique');
  const decoration = style.textDecorationLine || style.textDecoration;
  if (tag === 'U' || decoration.includes('underline')) format.underlineStyle = style.textDecorationStyle === 'double' ? 'double' : 'single';
  if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL' || decoration.includes('line-through')) format.strike = true;
  if (tag === 'SUP' || style.verticalAlign === 'super') format.verticalAlign = 'superscript';
  if (tag === 'SUB' || style.verticalAlign === 'sub') format.verticalAlign = 'subscript';
  const size = /^(\d+(?:\.\d+)?)(px|pt)$/u.exec(style.fontSize || style.getPropertyValue('--run-size'));
  if (size) format.fontSize = Number(size[1]) * (size[2] === 'px' ? .75 : 1);
  const family = (style.fontFamily || node.getAttribute('face') || '').split(',')[0]?.trim().replace(/^["']|["']$/gu,'');
  if (family && !['inherit','initial','serif','sans-serif','monospace','unset'].includes(family)) format.fontFamily = family;
  const ink = formatCss(style.color || node.getAttribute('color') || '');
  if (ink) format.color = ink;
  return allowedFormat(format);
}

function namedStyle(value: string | undefined): ClipboardRun['named'] {
  if (!value || value.length > 2048) return undefined;
  try {
    const parsed: unknown = JSON.parse(value);
    const source = object(parsed);
    if (typeof source.name === 'string' && source.name.trim() && source.name.length <= 224
      && !/[\u0000-\u001f\u007f]/u.test(source.name) && source.format && typeof source.format === 'object') {
      return { name: source.name.trim(), format: allowedFormat(object(source.format)),
        direct: allowedFormat(object(source.direct)) };
    }
  } catch { /* Clipboard markup may come from another application. */ }
  return undefined;
}

export function officeClipboardRuns(html: string, mode: OfficePasteMode, onParagraph?: (node: Element) => void): ClipboardRun[] {
  if (!html || html.length > 3_000_000) return [];
  const template = document.createElement('template');
  template.innerHTML = html;
  const independentParagraphs = Array.from(template.content.children).find(node => node.hasAttribute('data-echo-word-selection'));
  const output: ClipboardRun[] = [];
  let separateBlock = false, budget = 5000;
  const append = (text: string, format?: Fields, named?: ClipboardRun['named'], href?: string) => {
    if (!text) return;
    if (separateBlock && output.length && !itemAt(output, output.length - 1).text.endsWith('\n')) output.push({ text: '\n', paragraphBreak: true });
    separateBlock = false;
    output.push({ text: normalizeNewlines(text), ...(href ? { href } : {}), ...(format && Object.keys(format).length ? { format } : {}), ...(named ? { named } : {}) });
  };
  function walk(node: Node, format: Fields, named: ClipboardRun['named'], depth: number, link?: string): void {
    if (--budget < 0 || depth > 48) return;
    if (node.nodeType === Node.TEXT_NODE) {
      const value = node.textContent ?? '';
      if ((!value.trim() && separateBlock) || !value) return;
      append(value, format, named, link);
      return;
    }
    if (!(node instanceof HTMLElement) || ignored.has(node.tagName) || node.hidden || node.getAttribute('aria-hidden') === 'true'
      || node.style.display === 'none' || node.style.visibility === 'hidden' || node.style.visibility === 'collapse') return;
    if (node.tagName === 'BR') { append('\n'); return }
    const block = blocks.has(node.tagName);
    if (block && output.length) separateBlock = true;
    const style = { ...format, ...directClipboardFormat(node) };
    if (mode === 'destination') for (const key of ['fontFamily', 'fontSize', 'color', 'characterSpacing']) delete style[key];
    const inherited = mode === 'source' ? namedStyle(node.dataset.echoWordStyle) ?? named : undefined;
    const href = node.tagName === 'A' ? clipboardHref(node.getAttribute('href')) : link;
    for (const child of node.childNodes) walk(child, style, inherited, depth + 1, href);
    if (block) separateBlock = true;
  }
  if (independentParagraphs?.childElementCount) {
    for (const [index, paragraph] of Array.from(independentParagraphs.children).entries()) {
      if (mode==='source') onParagraph?.(paragraph);
      if (index) output.push({ text: '\n', paragraphBreak: true });
      separateBlock = false;
      for (const child of paragraph.childNodes) walk(child, {}, undefined, 0);
    }
  } else {
    for (const child of template.content.childNodes) walk(child, {}, undefined, 0);
  }
  return output;
}
