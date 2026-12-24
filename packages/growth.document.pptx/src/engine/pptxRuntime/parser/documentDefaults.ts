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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { RecentColor } from '../ast/documentDefaults.js';

type Element = { name: { namespaceUri: string; localName: string } };
const components: Record<RecentColor['kind'], readonly string[]> = {
  srgbClr:['val'], scrgbClr:['r','g','b'], hslClr:['hue','sat','lum'],
  schemeClr:['val'], sysClr:['val','lastClr'], prstClr:['val'],
};

function isRecentColor(kind: string): kind is RecentColor['kind'] {
  return Object.hasOwn(components, kind);
}

export function readRecentColors(settings: Element | undefined, profile: { presentationml:string; drawingml:string }) {
  if (!settings) return undefined;
  const list = childOoxmlElements(settings, profile.presentationml, 'clrMru')[0];
  if (!list) return undefined;
  const colors: RecentColor[] = [];
  for (const node of childOoxmlElements(list,profile.drawingml,undefined)) {
    const kind = node.name.localName;
    if (!isRecentColor(kind)) continue;
    const fields: Record<string,string> = {};
    for (const key of components[kind]) {
      const raw = getOoxmlAttribute(node,'',key);
      if (raw !== undefined) fields[key] = raw;
    }
    const transforms = childOoxmlElements(node,profile.drawingml,undefined).map((el: Element) => {
      const value = getOoxmlAttribute(el,'','val');
      return Object.freeze({ name: el.name.localName, ...(value === undefined ? {} : { value }) });
    });
    colors.push(Object.freeze({ kind, components:Object.freeze(fields), transforms:Object.freeze(transforms) }));
  }
  return Object.freeze(colors);
}
