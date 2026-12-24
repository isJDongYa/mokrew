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
import type {PresentationBodyProperties} from '../presentationTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';

type MarkupNode = {
  kind: string;
  name?: object;
  attributes?: readonly { name: object }[];
  children?: readonly MarkupNode[];
};

/** Text syntax belongs to the snapshot. Editors clone the selected body before changing it. */
export function freezePptxTextMarkup<T extends MarkupNode>(node: T): Readonly<T> {
  if (node.name) Object.freeze(node.name);
  if (node.attributes) {
    for (const attribute of node.attributes) {
      Object.freeze(attribute.name);
      Object.freeze(attribute);
    }
    Object.freeze(node.attributes);
  }
  if (node.children) {
    for (const child of node.children) freezePptxTextMarkup(child);
    Object.freeze(node.children);
  }
  return Object.freeze(node);
}

// Replace disjoint nodes in a frozen diagram part. Unchanged branches and
// the old revision remain shared. Each replacement belongs to this edit.
export function replacePptxDiagramNodes(source: OoxmlXmlDocument, edits: ReadonlyMap<OoxmlXmlElement, OoxmlXmlElement>): OoxmlXmlDocument {
  if (!Object.isFrozen(source)) throw new Error('Diagram source must be immutable');
  let replaced = 0;
  const visit = (node: OoxmlXmlElement | OoxmlXmlDocument): OoxmlXmlElement | OoxmlXmlDocument => {
    const edit = node.kind === 'element' && edits.get(node);
    if (edit) {
      replaced++;
      return freezePptxTextMarkup(edit);
    }
    if (!node.children?.length) return node;
    let children: OoxmlXmlNode[] | undefined;
    for (let index = 0; index < node.children.length; index++) {
      const child = itemAt(node.children, index);
      if (child.kind !== 'element') continue;
      const next = visit(child);
      if (next.kind !== 'element' || next === child) continue;
      children ??= node.children.slice();
      children[index] = next;
    }
    if (!children) return node;
    Object.freeze(children);
    return Object.freeze({ ...node, children });
  };
  const updated = visit(source);
  if (updated.kind !== 'document' || replaced !== edits.size) throw new Error('Missing or overlapping diagram edit targets');
  return updated;
}

// Apply CT_TextBodyProperties defaults only after the layout/master cascade.
// This is a point-based projection. Never use its values as authored markup.
const defaults = {
  verticalOverflow: 'overflow', horizontalOverflow: 'overflow', vertical: 'horizontal', wrap: 'square',
  leftInset: 7.2, topInset: 3.6, rightInset: 7.2, bottomInset: 3.6, columns: 1, columnSpacing: 0,
  rightToLeftColumns: false, fromWordArt: false, anchor: 'top', anchorCenter: false,
  forceAntiAlias: false, compatibleLineSpacing: false,
};
Object.freeze(defaults);
const strictDefaults = Object.freeze({ ...defaults, rotation: 0, spaceFirstLastParagraph: false });

type EffectiveBody = typeof defaults & PresentationBodyProperties;
export function effectivePptxBodyProperties(
  properties?: PresentationBodyProperties, strict = false,
): Readonly<EffectiveBody> {
  const base = strict ? strictDefaults : defaults;
  if (!properties) return base;
  const result: EffectiveBody = { ...base };
  const apply = <K extends keyof PresentationBodyProperties>(
    target: {-readonly [P in keyof PresentationBodyProperties]:PresentationBodyProperties[P]}, name:K, value:PresentationBodyProperties[K],
  ) => {
    if (value !== undefined) target[name] = value;
  };
  for (const name in properties) if (hasProperty(properties, name)) apply(result, name, properties[name]);
  return Object.freeze(result);
}

function hasProperty<T extends object>(source:T, name:string):name is keyof T & string {
  return Object.hasOwn(source, name);
}
