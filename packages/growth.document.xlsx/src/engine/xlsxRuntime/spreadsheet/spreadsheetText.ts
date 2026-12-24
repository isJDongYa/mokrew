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
// ST_Xstring escapes are decoded once, after XML parsing. Escaping the
// leading underscore protects literal tokens, including _x005F_ itself.
export function validateSpreadsheetText(value: string) {
  const invalid = /[\uD800-\uDFFF]/u.exec(value);
  if (invalid) throw Object.assign(new TypeError('Invalid UTF-16 in XLSX text'), {
    code:'XLSX_INVALID_ARGUMENT', field:'text', offset:invalid.index,
  });
  return value;
}

export function encodeSpreadsheetText(value:string) {
  return validateSpreadsheetText(value).replace(/_(?=x[\da-fA-F]{4}_)|[\u0000-\u0008\u000b-\u000d\u000e-\u001f\ufffe\uffff]/gu,
    c => '_x' + c.charCodeAt(0).toString(16).toUpperCase().padStart(4,'0') + '_');
}

export function decodeSpreadsheetText(value:string) {
  return validateSpreadsheetText(value.replace(/_x([\da-fA-F]{4})_/gu, (_, hex: string) => String.fromCharCode(parseInt(hex,16))));
}
