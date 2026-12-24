import { hasKey } from './field-values.js';
export const textEncodings = {
  'utf-8': 'UTF-8',
  'utf-16le': 'UTF-16 LE',
  'utf-16be': 'UTF-16 BE',
  gb18030: 'GB18030',
  gbk: 'GBK',
  big5: 'Big5',
  shift_jis: 'Shift JIS',
  'euc-jp': 'EUC-JP',
  'euc-kr': 'EUC-KR',
  'windows-1252': 'Windows-1252',
  'iso-8859-1': 'ISO-8859-1',
} satisfies Record<string, string>;

export type TextEncoding = keyof typeof textEncodings;

const aliases: Record<string, TextEncoding> = {
  utf8: 'utf-8', utf16le: 'utf-16le', utf16be: 'utf-16be',
  gb2312: 'gbk', cp936: 'gbk', 'big5-hkscs': 'big5',
  'shift-jis': 'shift_jis', sjis: 'shift_jis', cp932: 'shift_jis', 'windows-31j': 'shift_jis',
  cp1252: 'windows-1252', ansi: 'windows-1252', latin1: 'iso-8859-1',
};

export function textEncoding(value: string): TextEncoding | undefined {
  const normalized = value.trim().toLowerCase();
  if (hasKey(textEncodings, normalized)) return normalized;
  return Object.hasOwn(aliases, normalized) ? aliases[normalized] : undefined;
}
