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
import { abortReason } from './slide-inputs.js';
const svgNamespace = 'http://www.w3.org/2000/svg';
const xlinkNamespace = 'http://www.w3.org/1999/xlink';
const geometry = new Set(['circle', 'ellipse', 'line', 'path', 'polygon', 'polyline', 'rect', 'text', 'tspan', 'textPath']);
const resources = new Set(['clipPath', 'mask', 'marker', 'pattern', 'linearGradient', 'radialGradient', 'filter']);
const definitions = new Set(['defs', 'symbol']);
export type SlideSvgPaint = { channel: 'fill' | 'stroke'; color: string; width?: number };

export async function slideSvgPaintTargets(source: Uint8Array, paint: SlideSvgPaint, signal?: AbortSignal): Promise<number[]> {
  if (source.length > 12 * 1024 * 1024) throw new RangeError('SVG picture is too large to recolor');
  const svg = new TextDecoder('utf-8', { fatal: true }).decode(source);
  if (/<!DOCTYPE\b/iu.test(svg)) throw new TypeError('The graphic must be a standalone SVG');
  const parser = new DOMParser().parseFromString(svg, 'image/svg+xml');
  if (parser.documentElement.namespaceURI !== svgNamespace || parser.documentElement.localName !== 'svg') throw new TypeError('Invalid SVG graphic');

  // Inert same-origin markup lets Chromium resolve CSS without running the picture's script or loading external resources.
  const frame = document.createElement('iframe');
  frame.sandbox.add('allow-same-origin');
  frame.tabIndex = -1;
  frame.setAttribute('aria-hidden', 'true');
  frame.style.cssText = 'position:fixed;left:-11000px;top:0;width:1024px;height:768px;pointer-events:none';
  frame.srcdoc = '<!doctype html><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'; img-src data:; font-src data:"><body style="margin:0">';
  signal?.throwIfAborted();
  const boot = new Promise<void>((resolve, reject) => {
    const cancel = () => reject(abortReason(signal));
    frame.addEventListener('load', () => {
      signal?.removeEventListener('abort', cancel);
      resolve();
    }, { once: true });
    signal?.addEventListener('abort', cancel, { once: true });
  });
  document.body.append(frame);
  try {
    await boot;
    signal?.throwIfAborted();
    const preview = frame.contentDocument;
    const win = frame.contentWindow;
    if (!preview || !win) throw new Error('SVG paint inspection is unavailable');
    const svgRoot = parser.querySelector('svg');
    if (!svgRoot || !svgRoot.isSameNode(parser.documentElement)) throw new TypeError('Invalid SVG graphic');
    const root = preview.importNode(svgRoot, true);
    const ordered = [root, ...Array.from(root.querySelectorAll<SVGElement>('*'))];
    if (ordered.length > 100_000) throw new RangeError('SVG picture has too many elements to recolor');
    const ordinals = new Map(ordered.map((node, index) => [node, index]));
    for (const node of ordered) {
      if (node.namespaceURI !== svgNamespace || ['script', 'foreignObject', 'set', 'animate', 'animateMotion', 'animateTransform', 'discard'].includes(node.localName)) {
        node.remove();
        continue;
      }
      for (const attribute of Array.from(node.attributes)) {
        if (/^on/iu.test(attribute.localName) || (attribute.localName === 'href'
          && !attribute.value.startsWith('#') && !(node.localName === 'image' && attribute.value.startsWith('data:image/')))) {
          node.removeAttributeNode(attribute);
        }
      }
    }
    preview.body.append(root);
    return resolvePaint(root, win, ordinals, paint);
  } finally {
    frame.remove();
  }
}

function resolvePaint(root: SVGSVGElement, win: Window, ordinals: Map<SVGElement, number>, paint: SlideSvgPaint): number[] {
  // The SVG lives in a separate preview document. Use its own constructor
  // when visiting children, including descendants of referenced symbols.
  const Svg = root.ownerDocument.defaultView?.SVGElement ?? SVGElement;
  const selected = new Set<SVGElement>();
  const protectedNodes = new Set<SVGElement>();
  const ids = new Map<string, SVGElement | undefined>();
  for (const node of root.querySelectorAll<SVGElement>('[id]')) ids.set(node.id, ids.has(node.id) ? undefined : node);
  const reference = (use: SVGElement) => {
    const href = use.getAttribute('href') ?? use.getAttributeNS(xlinkNamespace, 'href');
    return href?.startsWith('#') ? ids.get(href.slice(1)) : undefined;
  };

  function reserve(node: SVGElement) {
    if (protectedNodes.has(node)) return;
    protectedNodes.add(node);
    if (node.localName === 'use') {
      const target = reference(node);
      if (target) reserve(target);
    }
    for (const child of node.children) if (child instanceof Svg) reserve(child);
  }
  for (const node of root.querySelectorAll<SVGElement>('clipPath,mask,marker,pattern,linearGradient,radialGradient,filter')) reserve(node);

  function visibleGeometry(node: SVGElement, list: SVGElement[]) {
    const name = node.localName;
    if (node.namespaceURI !== svgNamespace || resources.has(name) || definitions.has(name)) return;
    const style = win.getComputedStyle(node);
    if (style.display === 'none' || Number(style.opacity) === 0) return;
    if ((geometry.has(name) || name === 'use') && style.visibility === 'visible') list.push(node);
    for (const child of node.children) if (child instanceof Svg) visibleGeometry(child, list);
  }

  const fillable = (node: SVGElement, style: CSSStyleDeclaration) => node.localName !== 'line'
    && style.fill !== 'none' && Number(style.fillOpacity) > 0;
  const eligible = (node: SVGElement, style: CSSStyleDeclaration) => paint.channel === 'fill' ? fillable(node, style)
    : Number(style.strokeOpacity) > 0 && (style.stroke !== 'none' || fillable(node, style));

  function scopeProperties(parent: Element & ElementCSSInlineStyle, properties: readonly (readonly [string, string])[], run: () => void) {
    const original = parent.getAttribute('style');
    for (const [name, value] of properties) parent.style.setProperty(name, value, 'important');
    try { run(); } finally {
      if (original === null) parent.removeAttribute('style');
      else parent.setAttribute('style', original);
    }
  }

  // CSS applies selectors to the author tree and inherits the referenced root's paint from its use host.
  // Probe that inheritance before choosing a host override. Targets with explicit paint stay on the author tree.
  const activeReferences = new Set<SVGElement>();
  const inheritProbe = 'rgb(2, 11, 19)';
  let instances = 0;
  function inspectInstance(use: SVGElement) {
    const target = reference(use);
    const parent = target?.parentElement;
    if (!target || !parent || activeReferences.has(target) || activeReferences.size >= 64) return;
    if (++instances > 2048) throw new RangeError('SVG picture has too many instances to recolor');
    const host = win.getComputedStyle(use);
    const keys = ['fill', 'stroke', 'stroke-width', 'fill-opacity', 'stroke-opacity', 'color', 'visibility'];
    const inherited = keys.map(name => [name, host.getPropertyValue(name)] as const);
    activeReferences.add(target);
    try {
      scopeProperties(parent, inherited, () => {
        const branches: SVGElement[] = [];
        if (target.localName === 'symbol') {
          for (const child of target.children) if (child instanceof Svg) visibleGeometry(child, branches);
        } else visibleGeometry(target, branches);
        const leaves = branches.filter(node => node.localName !== 'use');
        const candidates = new Set(leaves.filter(node => eligible(node, win.getComputedStyle(node))));
        const passing = new Set<SVGElement>();
        scopeProperties(parent, [[paint.channel, inheritProbe]], () => {
          for (const node of leaves) if (win.getComputedStyle(node).getPropertyValue(paint.channel) === inheritProbe) passing.add(node);
        });
        const canStyleHost = !protectedNodes.has(use) && !branches.some(node => node.localName === 'use')
          && passing.size > 0 && [...passing].every(node => candidates.has(node));
        if (canStyleHost) selected.add(use);
        for (const node of candidates) {
          if (!protectedNodes.has(node) && !(canStyleHost && passing.has(node))) selected.add(node);
        }
        for (const node of branches) if (node.localName === 'use') inspectInstance(node);
      });
    } finally {
      activeReferences.delete(target);
    }
  }

  const onCanvas: SVGElement[] = [];
  visibleGeometry(root, onCanvas);
  for (const node of onCanvas) {
    if (node.localName === 'use') inspectInstance(node);
    else if (!protectedNodes.has(node) && eligible(node, win.getComputedStyle(node))) selected.add(node);
  }
  if (!selected.size) throw new Error('This SVG graphic has no editable paint in the selected channel');
  return [...selected].map(node => ordinals.get(node)).filter(index => index !== undefined).sort((a, b) => a - b);
}
