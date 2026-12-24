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
import { posix } from 'node:path';

export const PPTX_DEFAULTS_NODE = 'pptx:presentation:document-defaults';
export type RecentColor = Readonly<{
  kind: 'srgbClr' | 'scrgbClr' | 'hslClr' | 'schemeClr' | 'sysClr' | 'prstClr';
  components: Readonly<Record<string,string>>;
  transforms: readonly Readonly<{ name: string; value?: string }>[];
}>;

export function tableStylePartPath(mainPart: string, occupied: Iterable<string, void, void>) {
  const used = new Set([...occupied].map(name => name.toLowerCase()));
  for (let n = 0; ; n++) {
    const name = posix.join(posix.dirname(mainPart), 'tableStyles' + (n || '') + '.xml');
    if (!used.has(name.toLowerCase())) return name;
  }
}
