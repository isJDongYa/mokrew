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
import { createHash, timingSafeEqual } from 'node:crypto';

type Protection = NonNullable<import('@mokrew/document/opc/ooxml/index').OfficeWordDocumentSettings['documentProtection']>;
const algorithms = new Map([['SHA-1','sha1'],['SHA-256','sha256'],['SHA-384','sha384'],['SHA-512','sha512']]);
const legacy = new Map([[4,'SHA-1'],[12,'SHA-256'],[13,'SHA-384'],[14,'SHA-512']]);

function encoded(value: unknown): Buffer | undefined {
  if (typeof value !== 'string' || !value || value.length > 512) return;
  const bytes = Buffer.from(value,'base64');
  if (bytes.toString('base64') === value) return bytes;
  return undefined;
}

// Edit restrictions are independent of file encryption. Only a single salted
// digest crosses the renderer boundary. Verify against the current AST, never
// a verifier, algorithm or cost supplied by the command.
export function canStopWordRestriction(protection: Protection, command: import('./wordTypes.js').WordDocumentEditCommand): boolean {
  if ((['hashValue','hash','saltValue','salt','algorithmName','cryptAlgorithmSid','spinCount','cryptSpinCount'] as const)
    .every(key=>protection[key] === undefined)) return true;
  if (command.kind !== 'word.setDocumentProtection' || command.protection !== null) return false;
  const modern = protection.hashValue !== undefined;
  const algorithm = algorithms.get(modern ? String(protection.algorithmName) : legacy.get(Number(protection.cryptAlgorithmSid)) ?? '');
  const iterations = Number(modern ? protection.spinCount : protection.cryptSpinCount);
  const salt = encoded(modern ? protection.saltValue : protection.salt);
  const expected = encoded(modern ? protection.hashValue : protection.hash);
  if (!algorithm || !expected || !salt?.length || !Number.isSafeInteger(iterations) || iterations < 1 || iterations > 1_000_000 ||
      (modern && protection.hash !== undefined) || expected.length !== createHash(algorithm).digest().length)
    throw new Error('当前不支持这份文档的编辑限制验证方式，原限制已保留。');
  let digest = encoded(command.editRestrictionProof);
  if (digest?.length === expected.length) {
    const index = Buffer.alloc(4);
    for (let i = 0; i < iterations; i++) {
      index.writeUInt32LE(i);
      digest = createHash(algorithm).update(digest).update(index).digest();
    }
    if (timingSafeEqual(digest,expected)) return true;
  }
  throw new Error('编辑限制密码不正确，原限制已保留。');
}
