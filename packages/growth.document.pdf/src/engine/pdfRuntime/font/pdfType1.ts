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
import { pdfType1Outline } from './pdfType1Outline.js';

const maxFontBytes = 32 * 1024 * 1024;
const defaultMatrix = [0.001,0,0,0.001,0,0];
const limit = 65_536;

function decode(data: Uint8Array, seed: number, skip: number): Uint8Array {
  const result = new Uint8Array(Math.max(0, data.length - skip));
  let state = seed;
  for (let i = 0; i < data.length; i++) {
    const cipher = data[i] ?? 0;
    if (i >= skip) result[i-skip] = cipher ^ (state >>> 8);
    state = ((cipher + state) * 52845 + 22719) & 0xffff;
  }
  return result;
}

function splitProgram(data: Buffer, clearLength?: number, encryptedLength?: number) {
  if (data[0] === 128 && data[1] === 1) {
    const first = data.readUInt32LE(2) + 6;
    if (first + 6 > data.length || data[first] !== 128 || data[first+1] !== 2) return undefined;
    return { clear:data.subarray(6,first), encrypted:data.subarray(first+6,first+6+data.readUInt32LE(first+2)) };
  }
  const declared = typeof clearLength==='number' && Number.isSafeInteger(clearLength) && clearLength > 0 && clearLength < data.length;
  const boundary = declared ? clearLength : /\beexec[ \t]*(?:\r\n?|\n| )/u.exec(data.subarray(0,1_048_576).toString('latin1'));
  const start = typeof boundary === 'number' ? boundary : boundary ? boundary.index + boundary[0].length : undefined;
  if (!start) return undefined;
  const clear = data.subarray(0,start);
  if (!clear.toString('latin1').includes('eexec')) return undefined;
  const end = encryptedLength && encryptedLength > 0 ? Math.min(data.length,start+encryptedLength) : data.length;
  let encrypted = data.subarray(start,end);
  const leading = encrypted.subarray(0,48).toString('latin1');
  if (/^[\da-f \r\n\t]{16,}$/iu.test(leading)) {
    const hex = /^[\da-f \r\n\t]+/iu.exec(encrypted.toString('latin1'))?.[0];
    if (!hex) return undefined;
    encrypted = Buffer.from(hex.replace(/\s+/gu,''),'hex');
  }
  return { clear, encrypted };
}

export function parsePdfType1(data: Buffer, clearLength?: number, encryptedLength?: number) {
  if (data.length < 12 || data.length > maxFontBytes) return null;
  const program = splitProgram(data,clearLength,encryptedLength);
  if (!program) return null;
  const clear = program.clear.toString('latin1');
  const declarations = Buffer.from(decode(program.encrypted,55665,4));
  const privateText = declarations.toString('latin1');
  const length = /\/lenIV\s+(-?\d+)\s/gu.exec(privateText.slice(0,128*1024));
  const skip = length ? Number(length[1]) : 4;
  if (skip < -1 || skip > 32) return null;
  const glyphPrograms: Uint8Array[] = [];
  const subrs = new Map<number,Uint8Array>();
  const names = new Map<string,number>();
  const matrixValue = /\/FontMatrix\s*[\[{]([-.+eE\d\s]+)[\]}]/u.exec(clear)?.[1];
  const values = matrixValue?.trim().split(/\s+/u).map(Number);
  const matrix = values?.length === 6 && values.every(value=>Number.isFinite(value) && Math.abs(value)<1000) ? values : defaultMatrix;
  const encoding = new Map<number,string>();
  const declaredEncoding = /\/Encoding\s+256\s+array/u.exec(clear);
  if (declaredEncoding) {
    for (const entry of clear.slice(declaredEncoding.index).matchAll(/\bdup\s+(\d{1,3})\s+\/([^\s/]+)\s+put\b/gu)) {
      const code = Number(entry[1]);
      if (code < 256 && entry[2]!==undefined) encoding.set(code,entry[2]);
    }
  }
  const charstringsStart = /\/CharStrings\s+\d+/u.exec(privateText)?.index;
  const readData = /(?:\bdup\s+(\d+)|\/([^\s/[\]{}()]+))\s+(\d+)\s+(?:RD|-\|)[\0\t\n\f\r ]/gu;
  let record: RegExpExecArray | null;
  while ((record=readData.exec(privateText)) !== null && (glyphPrograms.length + subrs.size) < limit) {
    const size = Number(record[3]);
    const start = readData.lastIndex;
    if (!Number.isSafeInteger(size) || size < 1 || size > 1_048_576 || start + size > declarations.length) return null;
    const bytes = declarations.subarray(start,start+size);
    const decoded = skip === -1 ? bytes : decode(bytes,4330,skip);
    readData.lastIndex = start + size;
    if (record[1] !== undefined && (charstringsStart === undefined || record.index < charstringsStart)) subrs.set(Number(record[1]),decoded);
    if (record[2] && charstringsStart !== undefined && record.index > charstringsStart) {
      names.set(record[2],glyphPrograms.length);
      glyphPrograms.push(decoded);
    }
  }
  if (!names.size) return null;
  const cache = new Map<number,ReturnType<typeof pdfType1Outline>>();
  return {
    unitsPerEm:1000, encoding,
    glyphIndexForGlyphName(name: string) { return names.get(name) ?? null; },
    glyphPath(index: number) {
      if (!cache.has(index)) cache.set(index, pdfType1Outline(glyphPrograms,index,subrs,names,matrix));
      return cache.get(index) ?? null;
    },
  };
}
