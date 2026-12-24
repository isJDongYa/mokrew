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
import type { Rect } from '../workbench.js';

export function element<K extends keyof HTMLElementTagNameMap>(tag: K, name = '', text?: string): HTMLElementTagNameMap[K] {
  const value = document.createElement(tag);
  value.className = name;
  if (text !== undefined) value.textContent = text;
  return value;
}
export function icon(name: string): HTMLElement {
  const entry = element('span', 'icon');
  entry.setAttribute('aria-hidden', 'true');
  entry.style.setProperty('--icon', 'url("/vendor/icons/' + name + '.svg")');
  return entry;
}
export function resourceIcon(name: string, mime?: string): HTMLElement {
  let kind = 'other';
  let glyph = 'file';
  if (mime?.startsWith('image/') || /\.(png|jpe?g|gif|webp|svg|avif|heic|heif|bmp|tiff?)$/i.test(name)) {
    kind = 'image';
    glyph = 'file-image';
  } else if (mime?.startsWith('audio/') || /\.(wav|mp3|m4a|ogg|flac|aac|opus|aiff)$/iu.test(name)) {
    kind = 'audio';
    glyph = 'file-audio';
  } else if (mime?.startsWith('video/') || /\.(mp4|mov|mkv|webm|avi|m4v|ogv)$/iu.test(name)) {
    kind = 'video';
    glyph = 'file-video';
  } else if (mime === 'application/pdf' || /\.pdf$/i.test(name)) {
    kind = 'pdf';
    glyph = 'file-text';
  } else if (mime?.includes('spreadsheet') || mime === 'application/vnd.ms-excel' || /\.(xlsx|xls|csv|tsv)$/i.test(name)) {
    kind = 'sheet';
    glyph = 'file-spreadsheet';
  } else if (mime?.includes('presentation') || mime === 'application/vnd.ms-powerpoint' || /\.pptx?$/i.test(name)) {
    kind = 'slides';
    glyph = 'presentation';
  } else if (mime?.includes('wordprocessing') || mime === 'application/msword' || /\.(docx?|odt|rtf)$/i.test(name)) {
    kind = 'word';
    glyph = 'file-text';
  } else if (/\.(md|markdown)$/i.test(name)) {
    kind = 'markdown';
    glyph = 'file-text';
  } else if (/\.txt$/i.test(name)) glyph = 'file-text';
  else if (/\.(?:[cm]?[jt]sx?|py|html?|s?css|rs|sh|go|java|jsonc?|ya?ml|toml|xml)$/i.test(name)) {
    kind = 'code';
    glyph = 'file-code';
  } else if (/\.(zip|rar|tar|gz|7z)$/i.test(name)) {
    kind = 'archive';
    glyph = 'file-archive';
  }
  const badge = icon(glyph);
  badge.dataset.kind = kind;
  return badge;
}
export function button(label: string, callback: (event: MouseEvent) => void, glyph?: string, css?: string): HTMLButtonElement {
  const control = element('button', [glyph ? 'icon-button' : '', css ?? ''].join(' '), glyph ? undefined : label);
  control.type = 'button';
  if (glyph) control.dataset.hint = label;
  control.setAttribute('aria-label', label);
  if (glyph) control.append(icon(glyph));
  control.addEventListener('click', callback);
  return control;
}
export function textButton(label: string, callback: (event: MouseEvent) => void, glyph: string, css = ''): HTMLButtonElement {
  const control = button(label, callback, undefined, 'text-button ' + css);
  control.prepend(icon(glyph));
  return control;
}
export function updateIconButton(control: HTMLButtonElement, label: string, glyph: string): void {
  control.dataset.hint = label;
  control.setAttribute('aria-label', label);
  control.replaceChildren(icon(glyph));
}
export function input(placeholder: string, value = '', type = 'text'): HTMLInputElement {
  const entry = element('input');
  entry.type = type;
  entry.placeholder = placeholder;
  entry.setAttribute('aria-label', placeholder);
  entry.value = value;
  return entry;
}
export function field(label: string, control: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement): HTMLLabelElement {
  const wrapper = element('label', 'field');
  wrapper.append(element('span', '', label), control);
  return wrapper;
}
export type Anchor = HTMLElement | Rect;
export interface MenuAction {
  label: string;
  icon?: string;
  shortcut?: string;
  sample?: () => HTMLElement;
  swatch?: string;
  leadingSample?: () => HTMLElement;
  danger?: boolean;
  disabled?: boolean;
  disabledReason?: string;
  checked?: boolean;
  checkbox?: boolean;
  toggle?: boolean;
  checkedRole?: 'menuitemcheckbox' | 'menuitemradio';
  separated?: boolean;
  preview?: (active: boolean) => void;
  run: () => void;
  children?: MenuAction[];
  hoverOpen?: boolean;
  splitLabel?: string;
}

export function cursor(event: MouseEvent): Rect {
  return { x: event.clientX, y: event.clientY, width: 0, height: 0 };
}

export function syncChildren(parent: HTMLElement, children: HTMLElement[]): void {
  const visible = new Set<Element>(children);
  for (const child of [...parent.children]) if (!visible.has(child)) child.remove();
  let next = parent.firstElementChild;
  for (const child of children) {
    if (child === next) next = next.nextElementSibling;
    else parent.insertBefore(child, next);
  }
}

export function eventElement(event: Event): HTMLElement {
  const node = event.currentTarget;
  if (!(node instanceof HTMLElement)) throw new TypeError('Expected an HTML control');
  return node;
}

export function requiredElement(id: string): HTMLElement {
  const node = document.getElementById(id);
  if (!node) throw new Error('Missing application element #' + id);
  return node;
}
