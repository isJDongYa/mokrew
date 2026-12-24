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
declare module 'opencc-js' {
  type LocaleCode = 'cn' | 't' | 'tw' | 'twp' | 'hk' | 'jp';
  type Conversion = { from: LocaleCode; to: LocaleCode };
  type Dictionary = string | readonly (readonly string[])[];
  export function Converter(options: Conversion): (text: string) => string;
  export const Locale: {
    from: { cn: Dictionary[]; twp: Dictionary[] };
    to: { cn: Dictionary[]; twp: Dictionary[] };
  };
}
