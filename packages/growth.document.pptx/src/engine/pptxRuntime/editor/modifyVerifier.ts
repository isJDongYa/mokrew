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
import { createHash, getHashes, timingSafeEqual } from 'node:crypto';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/document-engine';
import type { PptxModificationVerifier } from '../ast/modifyVerifier.js';

const supportedHashes = new Set(getHashes());

export function createPptxModificationGate(verifier: PptxModificationVerifier | undefined) {
  let writable = verifier === undefined || verifier.kind === 'passwordless';
  return (password?: string): true | undefined => {
    if (writable) return undefined;
    if (verifier?.kind !== 'hash' || !supportedHashes.has(verifier.algorithm)) {
      throw new Error('此演示文稿的修改密码验证方式不受支持，当前只能预览。');
    }
    const expected = Buffer.from(verifier.hash, 'base64');
    if (expected.length !== createHash(verifier.algorithm).digest().length) {
      throw new Error('此演示文稿的修改密码验证数据无效，当前只能预览。');
    }
    if (typeof password !== 'string' || !matchesPassword(password, verifier, expected)) {
      throw Object.assign(new Error('请输入正确的演示文稿修改密码。'), { code: pptxModifyPasswordRequiredCode });
    }
    writable = true;
    return true;
  };
}

function matchesPassword(password: string, verifier: Extract<PptxModificationVerifier, { kind: 'hash' }>,
  expected: Buffer): boolean {
  const encoded = Buffer.from(password.slice(0, 255), 'utf16le');
  try {
    const content = encoded[0] === 0xff && encoded[1] === 0xfe ? encoded.subarray(2) : encoded;
    const hash = () => createHash(verifier.algorithm);
    let value = hash().update(Buffer.from(verifier.salt, 'base64')).update(content).digest();
    const counter = Buffer.alloc(4);
    for (let index = 0; index < verifier.spins; index++) {
      counter.writeUInt32LE(index);
      value = hash().update(value).update(counter).digest();
    }
    return timingSafeEqual(value, expected);
  } finally { encoded.fill(0) }
}
