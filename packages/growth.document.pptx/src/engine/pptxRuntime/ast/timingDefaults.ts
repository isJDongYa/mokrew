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
// ISO/IEC 29500-1 and -4:2026, pml.xsd. Both schemas add these defaults.
// Resolve on the typed, MCE-selected AST only. They must never become
// authored attributes merely because the file was inspected or saved.
const defaults = {
  CT_TLTimeCondition: { delay: '0' },
  CT_TLCommonTimeNodeData: {
    presetSubtype: '0', dur: '0', restart: 'always', display: 'true', afterEffect: 'false', nodePh: 'false',
  },
  CT_TLCommonBehaviorData: { additive: 'base', accumulate: 'none', xfrmType: 'pt', override: 'normal' },
  CT_TLAnimateBehavior: { calcmode: 'lin', valueType: 'num' },
  CT_TLAnimateColorBehavior: { clrSpc: 'rgb' },
  CT_TLAnimateMotionBehavior: { origin: 'parent', path: '', pathEditMode: 'relative', rAng: '0' },
  CT_TLAnimateScaleBehavior: { zoomContents: 'false' },
  CT_TLCommandBehavior: { type: 'call' },
} as const;

type TimingKind = keyof typeof defaults;
type Authored = { readonly name: { namespaceUri: string; localName: string }; readonly value: string };
type Resolution = Readonly<{ value: string; source: 'explicit' | 'iso-2026-default' }>;
export type PptxTimingValues = Readonly<Record<string, Resolution>>;

export function effectivePptxTimingValue<K extends TimingKind, A extends keyof typeof defaults[K]>(
  kind: K, name: A, authored: string | undefined,
) {
  return authored ?? defaults[kind][name];
}

function isTimingKind(kind: string): kind is TimingKind {
  return Object.hasOwn(defaults, kind);
}

export function effectivePptxTimingAttributes(kind: string, attributes: readonly Authored[]): PptxTimingValues | undefined {
  if (!isTimingKind(kind)) return undefined;
  const result: Record<string,Resolution> = {};
  for (const [name,fallback] of Object.entries(defaults[kind])) {
    const explicit = attributes.find(attr => !attr.name.namespaceUri && attr.name.localName === name);
    result[name] = Object.freeze(explicit
      ? { value: explicit.value, source: 'explicit' }
      : { value: fallback, source: 'iso-2026-default' });
  }
  return Object.freeze(result);
}
