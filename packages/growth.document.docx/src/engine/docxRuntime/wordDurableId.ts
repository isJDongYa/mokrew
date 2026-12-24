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
import { optionalField } from '@mokrew/contracts/field-values';
// MS-DOCX 2.8.2 and 5.4. A commentId always uses ST_LongHexNumber.
// Numbering has both the decimaldurableId attribute group and a global
// hexadecimal attribute with the same QName; plain decimal digits overlap.
export function commentDurableId(value?: string) {
  if (!value || !/^[0-9a-f]{8}$/iu.test(value)) return;
  const id = value.toUpperCase();
  if (id > '00000000' && id < '7FFFFFFF') return id;
  return undefined;
}

type NumberingInstance = {
  id: string;
  durableId?: string;
  durableIdValue?: number;
  durableIdEncoding?: 'decimal' | 'hex' | 'ambiguous';
  durableIdHexCandidate?: number;
};
type Issue = {part: string; code: string; id?: string; durableId: string; otherId?: string};

export function numberingIdentityIndex(part: string, issues: Pick<Issue[], 'push'>) {
  const owners = new Map<number, NumberingInstance>();
  return (raw: string | undefined, id: string | undefined, instance?: NumberingInstance) => {
    if (raw === undefined) return;
    const lexical = raw.trim();
    const decimal = /^\+?\d+$/u.test(lexical) ? Number(lexical) : NaN;
    const isDecimal = decimal > 0 && decimal < 0x7fffffff;
    const hex = commentDurableId(lexical);
    if (!isDecimal && !hex) {
      issues.push({part, code:'invalid-numbering-durable-id', ...optionalField('id', id), durableId:raw});
      return;
    }
    if (!instance) {
      issues.push({part, code:'orphan-numbering-durable-id', ...optionalField('id', id), durableId:raw});
      return;
    }
    const hexValue = hex ? Number.parseInt(hex,16) : undefined;
    const value = isDecimal ? decimal : hexValue;
    if (value === undefined) return;
    const prior = owners.get(value);
    if (prior) {
      issues.push({part, code:'duplicate-numbering-durable-id', ...optionalField('id', id), durableId:raw, otherId:prior.id});
      delete prior.durableId;
      delete prior.durableIdValue;
      delete prior.durableIdEncoding;
      delete prior.durableIdHexCandidate;
      return;
    }
    owners.set(value,instance);
    instance.durableId = raw;
    instance.durableIdValue = value;
    instance.durableIdEncoding = isDecimal ? 'decimal' : 'hex';
    if (isDecimal && hexValue !== undefined && hexValue !== decimal) {
      instance.durableIdEncoding = 'ambiguous';
      instance.durableIdHexCandidate = hexValue;
    }
  };
}
