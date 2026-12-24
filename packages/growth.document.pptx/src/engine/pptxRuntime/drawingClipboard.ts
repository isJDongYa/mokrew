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
import type { DrawingFragment } from './parser/shapeClipboard.js';
import { randomBytes } from 'node:crypto';
import { freezePptxSnapshot } from './ast/immutable.js';

const purposes = {
  copy: 'presentation.pasteShapes',
  format: 'presentation.paintShapeFormat',
  animation: 'presentation.paintShapeAnimation',
} as const;
type Purpose = keyof typeof purposes;
type DrawingEntry = {
  owner?: string;
  kind: string;
  fragment: DrawingFragment;
};

// One copy per provider. Brushes belong to their editing session and do not
// replace the clipboard. Only detached syntax and reachable resources survive.
export class PptxDrawingClipboard {
  private readonly entries = new Map<string, DrawingEntry>();

  capture(owner: string, purpose: Purpose, fragment: DrawingFragment) {
    if (!Object.hasOwn(purposes, purpose)) throw new TypeError('Unknown PPTX clipboard operation');
    const kind = purposes[purpose];
    const token = randomBytes(24).toString('hex');
    freezePptxSnapshot(fragment);
    for (const [key, entry] of this.entries) {
      if (entry.kind === kind && (purpose === 'copy' || entry.owner === owner)) this.entries.delete(key);
    }
    this.entries.set(token, { owner, kind, fragment });
    return token;
  }

  read(owner: string, token: string, kind: string) {
    const entry = this.entries.get(token);
    if (!entry || kind !== entry.kind || (kind !== purposes.copy && entry.owner !== owner)) {
      throw new Error('复制的对象或格式已失效，请重新复制。');
    }
    return { kind, fragment: entry.fragment, sameDocument: entry.owner === owner };
  }

  detach(owner: string, retain: boolean) {
    for (const [key, entry] of this.entries) {
      if (entry.owner !== owner) continue;
      if (retain && entry.kind === purposes.copy) delete entry.owner;
      else this.entries.delete(key);
    }
  }
}
