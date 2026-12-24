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
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { freezePptxTextMarkup } from './textBody.js';

type Syntax = OoxmlXmlNode;
export type PictureEffect = Readonly<{
  kind: string;
  amount?: number;
  brightness?: number;
  contrast?: number;
  useAlpha?: boolean;
  to?: Readonly<{ color?: string; transparency?: number }>;
}>;
type EffectNode = Readonly<{ node: OoxmlXmlElement; value: PictureEffect }>;
export type PictureEffectMarkup = Readonly<{
  namespace: string;
  children: readonly Syntax[];
  effects: readonly EffectNode[];
}>;

export function isPictureBlipExtension(node: Syntax, namespace: string) {
  return node.kind === 'element' && node.name.namespaceUri === namespace && node.name.localName === 'extLst';
}

export function readPptxPictureEffectMarkup<T extends OoxmlXmlElement>(blip: T, effects: readonly { node: T; value: PictureEffect }[], source: (node: T) => T): PictureEffectMarkup {
  const raw = source(blip);
  const namespace = raw.name.namespaceUri;
  // The extension list owns resources and is maintained by the picture source compiler.
  // Keep its position while preserving the authored effect and compatibility markup around it.
  const children = raw.children.map(node => isPictureBlipExtension(node, namespace)
    && node.kind === 'element' ? Object.freeze({ kind: 'element' as const, name: node.name, attributes: [], children: [] }) : freezePptxTextMarkup(node));
  return Object.freeze({ namespace, children: Object.freeze(children),
    effects: Object.freeze(effects.map(({ node, value }) => Object.freeze({ node: source(node), value }))) });
}

export function projectPptxPictureEffectMarkup(values: readonly PictureEffect[]) {
  const alpha = values.filter(effect => effect.kind === 'alphaModFix');
  const opacity = alpha.reduce((current, effect) => current * Math.min(100, Math.max(0, effect.amount ?? 100)) / 100, 100);
  return {
    pictureEffects: values.length ? Object.freeze(values) : undefined,
    transparency: alpha.length ? Math.round((100 - opacity) * 10_000) / 10_000 : undefined,
  };
}

export function snapshotPptxPictureEffect(node: OoxmlXmlElement, value: PictureEffect): EffectNode {
  return Object.freeze({ node: freezePptxTextMarkup(node), value: Object.freeze(value) });
}

export function updatePptxPictureEffectMarkup(markup: PictureEffectMarkup,
  replacements: ReadonlyMap<OoxmlXmlElement, EffectNode | undefined>, addition?: EffectNode, prepend = false): PictureEffectMarkup {
  const patch = (nodes: readonly Syntax[]): Syntax[] => {
    const next = nodes.flatMap<Syntax>(node => {
      if (node.kind !== 'element') return [node];
      if (replacements.has(node)) {
        const replacement = replacements.get(node);
        return replacement ? [replacement.node] : [];
      }
      if (!node.children?.length) return [node];
      const children = patch(node.children);
      if (children.every((child, index) => child === node.children[index]) && children.length === node.children.length) return [node];
      Object.freeze(children);
      return [Object.freeze({ ...node, children })];
    });
    return next;
  };
  const children = [...patch(markup.children)];
  const effects = markup.effects.flatMap(effect => {
    if (!replacements.has(effect.node)) return [effect];
    const replacement = replacements.get(effect.node);
    return replacement ? [replacement] : [];
  });
  if (addition) {
    const extension = children.findIndex(node => isPictureBlipExtension(node, markup.namespace));
    children.splice(prepend ? 0 : extension === -1 ? children.length : extension, 0, addition.node);
    if (prepend) effects.unshift(addition);
    else effects.push(addition);
  }
  return Object.freeze({ namespace: markup.namespace, children: Object.freeze(children), effects: Object.freeze(effects) });
}
