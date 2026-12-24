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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { snapshotPptxPictureEffect, updatePptxPictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import type { PictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { validateColor } from '../presentation/editorXmlSupport.js';

type EffectCommand = Readonly<{
  kind: string;
  transparency?: number;
  brightness?: number;
  mapping?: 'none' | 'grayscale' | 'monochrome';
  contrast?: number;
  color?: string | null;
  sourceOpacity?: number;
}>;
type EffectNode = PictureEffectMarkup['effects'][number];
type Syntax = EffectNode['node'];

export const pptxPictureEffectCommands = new Set([
  'presentation.setImageTransparency', 'presentation.setImageLuminance', 'presentation.setImageTransparentColor',
]);

function percent(value: number | undefined, property: string, minimum = 0) {
  if (value === undefined || !Number.isFinite(value) || value < minimum || value > 100) {
    throw new RangeError(`PPTX ${property} must be between ${minimum} and 100`);
  }
  return Math.round(value * 1000) || 0;
}

function element(namespace: string, name: string, attributes: Record<string, number | string> = {}, children: Syntax[] = []): Syntax {
  return {
    kind: 'element', name: ooxmlName('a', name, namespace),
    attributes: Object.entries(attributes).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })),
    children,
  };
}

function declareNamespace(node: ReturnType<typeof element>, namespace: string) {
  setOoxmlAttribute(node, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), namespace);
}

export function editPptxPictureEffectMarkup(markup: PictureEffectMarkup, command: EffectCommand): PictureEffectMarkup {
  const { namespace, effects } = markup;
  const replacements = new Map<Syntax, EffectNode | undefined>();
  if (command.kind === 'presentation.setImageTransparency') {
    const amount = 100_000 - percent(command.transparency, 'image transparency');
    const existing = effects.filter(({ value }) => value.kind === 'alphaModFix');
    if (existing.length === 1 && itemAt(existing, 0).value.amount === amount / 1000) return markup;
    if (!existing.length && amount === 100_000) return markup;
    for (const effect of existing) replacements.set(effect.node, undefined);
    if (amount === 100_000) return updatePptxPictureEffectMarkup(markup, replacements);
    const node = element(namespace, 'alphaModFix', { amt: amount });
    declareNamespace(node, namespace);
    const effect = snapshotPptxPictureEffect(node, { kind: 'alphaModFix', amount: amount / 1000 });
    if (!existing.length) return updatePptxPictureEffectMarkup(markup, replacements, effect);
    replacements.set(itemAt(existing, 0).node, effect);
    return updatePptxPictureEffectMarkup(markup, replacements);
  }

  if (command.kind === 'presentation.setImageLuminance' && command.mapping !== undefined) {
    if (!['none','grayscale','monochrome'].includes(command.mapping) ||
        command.brightness !== undefined || command.contrast !== undefined) {
      throw new TypeError('Specify a picture recoloring mode separately from brightness and contrast');
    }
    const existing = effects.filter(({value}) => value.kind === 'grayscl' || value.kind === 'duotone');
    for (const item of existing) replacements.set(item.node, undefined);
    if (command.mapping === 'none') return existing.length ? updatePptxPictureEffectMarkup(markup, replacements) : markup;
    const colors = command.mapping === 'grayscale' ? [] : [validateColor(command.color ?? undefined),'#FFFFFF'];
    const kind = colors.length ? 'duotone' : 'grayscl';
    const node = element(namespace, kind, {}, colors.map(color => element(namespace, 'srgbClr', {val:color.slice(1)})));
    declareNamespace(node,namespace);
    const value = colors.length ? {kind,colors:Object.freeze(colors.map(color=>Object.freeze({color})))} : {kind};
    if (existing.length===1 && JSON.stringify(itemAt(existing, 0).value)===JSON.stringify(value)) return markup;
    const effect = snapshotPptxPictureEffect(node,value);
    if (!existing.length) return updatePptxPictureEffectMarkup(markup,replacements,effect);
    replacements.set(itemAt(existing, 0).node,effect);
    return updatePptxPictureEffectMarkup(markup,replacements);
  }

  if (command.kind === 'presentation.setImageLuminance') {
    const changes = Object.entries({ bright: command.brightness, contrast: command.contrast })
      .filter(([, value]) => value !== undefined).map(([key, value]) => [key, percent(value, key, -100)] as const);
    if (!changes.length) throw new TypeError('PPTX picture brightness or contrast is required');
    const existing = effects.findLast(({ value }) => value.kind === 'lum');
    const node = existing ? cloneOoxmlNode(existing.node) : element(namespace, 'lum');
    const previous = { bright: existing?.value.brightness ?? 0, contrast: existing?.value.contrast ?? 0 };
    const values = { ...previous };
    for (const [key, value] of changes) {
      values[key as keyof typeof values] = value / 1000;
      setOoxmlAttribute(node, ooxmlName('', key, ''), value ? String(value) : undefined);
    }
    if (values.bright === previous.bright && values.contrast === previous.contrast) return markup;
    if (existing && node.attributes.every(({ name }: { name: { namespaceUri: string } }) => name.namespaceUri === OOXML_NAMESPACE.xmlns)
      && !node.children.some(({ kind }: { kind: string }) => kind === 'element')) {
      replacements.set(existing.node, undefined);
      return updatePptxPictureEffectMarkup(markup, replacements);
    }
    if (!existing) declareNamespace(node as Parameters<typeof declareNamespace>[0], namespace);
    const effect = snapshotPptxPictureEffect(node, { kind: 'lum', brightness: values.bright, contrast: values.contrast });
    if (!existing) return updatePptxPictureEffectMarkup(markup, replacements, effect);
    replacements.set(existing.node, effect);
    return updatePptxPictureEffectMarkup(markup, replacements);
  }

  const existing = effects.findLast(({ value }) => value.kind === 'clrChange' && value.useAlpha && value.to?.transparency === 100);
  if (command.color === null) {
    if (!existing) return markup;
    replacements.set(existing.node, undefined);
    return updatePptxPictureEffectMarkup(markup, replacements);
  }
  const color = validateColor(command.color ?? undefined).slice(1);
  const opacity = percent(command.sourceOpacity ?? 100, 'source color opacity');
  const rgb = (alpha: number) => element(namespace, 'srgbClr', { val: color },
    alpha === 100_000 ? [] : [element(namespace, 'alpha', { val: alpha })]);
  const node = element(namespace, 'clrChange', { useA: 1 }, [
    element(namespace, 'clrFrom', {}, [rgb(opacity)]), element(namespace, 'clrTo', {}, [rgb(0)]),
  ]);
  declareNamespace(node, namespace);
  const value = { kind: 'clrChange', useAlpha: true,
    from: Object.freeze({ color: '#' + color, ...(opacity === 100_000 ? {} : { transparency: (100_000 - opacity) / 1000 }) }),
    to: Object.freeze({ color: '#' + color, transparency: 100 }) };
  if (existing && JSON.stringify(existing.value) === JSON.stringify(value)) return markup;
  const effect = snapshotPptxPictureEffect(node, value);
  if (!existing) return updatePptxPictureEffectMarkup(markup, replacements, effect, true);
  replacements.set(existing.node, effect);
  return updatePptxPictureEffectMarkup(markup, replacements);
}
