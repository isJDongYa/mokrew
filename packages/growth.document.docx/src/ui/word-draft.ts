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
import { readDraft, readRevision } from './word-action-results.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { wordPasteCommands } from './word-clipboard.js';

interface DraftOptions {
  names: ReadonlySet<string>;
  scope: Record<string, unknown>;
  open(name: string, options: Record<string, unknown>): Promise<{ id: string; name: string } | undefined>;
  initialText?: string;
  wordTemplate?: string;
}

export async function createWordDraft(app: Workbench, options: DraftOptions) {
  const { names, scope, open, wordTemplate, initialText } = options;
  const base = app.language === 'en' ? 'Document' : '文字文稿';
  let index = 1;
  while (names.has(base + index + '.docx')) index++;
  const name = base + index + '.docx';
  const draft = await open(name, { ...scope, editor: true, newWordDraft: name, ...(wordTemplate ? { wordTemplate } : {}) });
  if (!draft) return;
  const address = { ...scope, id: draft.id };
  try {
    const { revision } = await app.api('document.mode', { ...address, edit: true }).then(readRevision);
    if (initialText) {
      const { content } = await app.api(
        'document.preview', { ...address, view: 'workbench', revision }).then(readDraft);
      const paragraphId = content.word.blocks[0]?.id;
      if (!paragraphId) throw new Error(app.language === 'en' ? 'The draft has no initial paragraph.' : '草稿中缺少起始段落。');
      const commands = await wordPasteCommands({ plain: initialText }, 'plain', { paragraphId, startOffset: 0, endOffset: 0 }, []);
      await app.api('document.command', { ...address, revision, command: { kind: 'document.batch', commands } });
    }
    return draft;
  } catch (error) {
    // The workbench has not attached a tab to this fresh draft yet.
    await app.api('document.discard', address).catch(() => {});
    throw error;
  }
}
