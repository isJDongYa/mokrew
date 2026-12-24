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
const milliseconds = { h: 3_600_000, min: 60_000, s: 1_000, ms: 1, 'µs': .001, ns: .000001 } as const;

function isTimeUnit(unit: string): unit is keyof typeof milliseconds {
  return Object.hasOwn(milliseconds, unit);
}

/** Decode an MS-PPTX ST_UniversalTimeOffset, whose implicit unit is the millisecond. */
export function parsePptxUniversalTimeOffset(value: unknown): number | undefined {
  if (typeof value !== 'string') return undefined;
  const match = /^(\d+(?:\.\d+)?)(h|min|s|ms|µs|ns)?$/u.exec(value);
  if (!match) return undefined;
  const unit = match[2] ?? 'ms';
  if (!isTimeUnit(unit)) return undefined;
  const measured = Number(match[1]) * milliseconds[unit];
  return measured <= Number.MAX_SAFE_INTEGER ? measured : undefined;
}
