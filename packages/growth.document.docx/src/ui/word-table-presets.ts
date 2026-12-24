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
import type { Fields } from '@mokrew/contracts/field-values';

// A style ID is local to its styles part. Presets identify a family and
// accent, but all previews and edits must use the document's actual style.
export const standardTablePresets = ['TableNormal','LightShading','LightList','MediumList1','MediumList2','TableGrid',
  'MediumShading1','TableGrid','MediumGrid1','MediumGrid2','LightGrid','MediumGrid3'];
export const otherTablePresets = ['ColorfulShading','ColorfulGrid','MediumShading2','ColorfulList','DarkList','MediumGrid3','MediumShading1','MediumShading2'];
const families = [...standardTablePresets,...otherTablePresets];
const names = new Map(families.map(family => [family.toLowerCase(),family]));
names.set('normaltable','TableNormal');

function identify(label: unknown) {
  if (typeof label !== 'string') return;
  const key = label.toLowerCase().replace(/[\s-]/gu,'');
  const accent = /accent([1-6])$/u.exec(key);
  const family = names.get(accent ? key.slice(0,accent.index) : key);
  if (family) return {family,accent:Number(accent?.[1] ?? 0)};
  return undefined;
}

export function tableStylePresets(styles: Fields[]) {
  const entries = new Map<string,Fields | undefined>();
  const accents = new Map<Fields,number>();
  const key = (family:string,accent:number) => family + ':' + accent;
  for (const style of styles) {
    if (style.type !== 'table' || !style.id || style.customStyle === true) continue;
    const named = identify(style.name);
    const byId = identify(style.id);
    if (named && byId && (named.family !== byId.family || named.accent !== byId.accent)) continue;
    const identity = named ?? byId;
    if (!identity) continue;
    const id = key(identity.family,identity.accent);
    // A duplicate has no unique target. The full gallery still lists both.
    entries.set(id,entries.has(id) ? undefined : style);
    accents.set(style,identity.accent);
  }
  return {
    accent: (item?: Fields) => item ? accents.get(item) ?? 0 : 0,
    find(family: string, accent: number) {
      const id = key(family,accent);
      return entries.has(id) ? entries.get(id) : entries.get(key(family,0));
    },
  };
}
