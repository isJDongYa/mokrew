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
import { randomBytes } from 'node:crypto';
import { freezePptxSnapshot } from './ast/immutable.js';

type Fragment = { dataBase64: string; slideNumbers: readonly number[] };
type Reference = { duplicateIds: readonly string[]; revision: number };
type Selection = { parts: [string, string][] };
type Entry = {
  token: string;
  owner?: string;
  resolve: (sameSession: boolean, native?: boolean) => Fragment | Reference | Selection;
  selection?: Selection;
};

// Scoped to one format provider. The web clipboard marker never contains the
// token, file paths, or the source package. A new copy replaces the old one.
export class PptxSlideClipboard {
  private current?: Entry;
  capture(owner: string, resolve: Entry['resolve']) {
    const token = randomBytes(24).toString('hex');
    this.current = { token, owner, resolve };
    return token;
  }
  read(token: string, owner: string, sameDocument: boolean, native = false) {
    const entry = this.current;
    if (!entry || entry.token !== token) throw new Error('复制的幻灯片已失效，请重新复制。');
    const local = sameDocument && entry.owner === owner;
    if (native && local && entry.selection) return { clipboardToken: token };
    const result = entry.resolve(local, native && local);
    if ('parts' in result) {
      entry.selection = freezePptxSnapshot(result);
      return { clipboardToken: token };
    }
    return 'duplicateIds' in result ? { ...result, duplicateIds: [...result.duplicateIds] }
      : { ...result, slideNumbers: [...result.slideNumbers] };
  }
  // Build the isolated donor at preview time. A transaction can only consume
  // an already prepared immutable selection belonging to the same session.
  prepared(token: string, owner: string) {
    const entry = this.current;
    if (!entry?.selection || entry.token !== token || entry.owner !== owner) {
      throw new Error('复制的幻灯片已失效，请重新复制。');
    }
    return { kind: 'presentation.importSlides', sameDocument: true, fragment: entry.selection };
  }
  detach(owner: string, retain: boolean) {
    const entry = this.current;
    if (!entry || entry.owner !== owner) return;
    delete this.current;
    if (!retain) return;
    try {
      const fragment = entry.resolve(false);
      if ('dataBase64' in fragment) this.current = detached(entry.token, fragment);
    } catch {
      // Unsupported or oversized fragments expire. Never keep an AST alive
      // or prevent a document from closing when export fails.
    }
  }
}

function detached(token: string, fragment: Fragment): Entry {
  return { token, resolve: () => fragment };
}
