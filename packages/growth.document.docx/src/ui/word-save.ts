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
import { readExtension, readTarget, readSaved } from './word-action-results.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type SaveScope = Parameters<Workbench['saveDocumentAs']>[0];
type WordFile = {
  name: string;
  path?: string;
  docxRecovery?: { source?: string };
};

const extensionPattern = /\.do[ct][xm]$/iu;
const validExtension = (value?: string): value is string => Boolean(value && /^\.do[ct][xm]$/iu.test(value));
export function wordFileExtension(name: string, expected?: string): string {
  return validExtension(expected) ? expected : extensionPattern.exec(name)?.[0] ?? '.docx';
}

// Never overwrite the original of a recovered document or use an extension
// that describes a different package type.
export function wordSaveDestination(source: WordFile, copy = false, expected?: string) {
  const extension = wordFileExtension(source.name, expected);
  const recovered = source.path && source.docxRecovery?.source === source.path;
  if (!copy && source.path && !recovered && (!validExtension(expected) ||
      source.path.toLowerCase().endsWith(expected.toLowerCase()))) return;
  const name = recovered && !copy ? source.name.replace(/(\.[^.]+)$/u, '-recovered$1') : source.name;
  return { name: name.replace(/\.do(?:c|[ct][xm])$/iu, extension), path: source.path, extension };
}

// Background tabs have no live editor snapshot. Resolve the package type from
// the same AST revision as the pending save, including a misnamed OOXML file.
export async function wordTabDestination(app: Workbench, scope: SaveScope,
    source: WordFile & { id: string; revision: number }, copy = false) {
  if (!source.path) return wordSaveDestination(source, copy);
  const { document, content } = await app.api(
    'document.preview', { ...scope, view: 'word-save-extension' }).then(readExtension);
  if (document.id !== source.id || document.revision !== source.revision) {
    throw new Error(app.language === 'en' ? 'Document changed. Please save again.' : '文档已更改，请重新保存。');
  }
  return wordSaveDestination(source, copy, content);
}

export function saveWordAs(app: Workbench, scope: SaveScope,
    destination: NonNullable<ReturnType<typeof wordSaveDestination>>, accepted: () => void | Promise<void>) {
  const { name, path, extension } = destination;
  app.saveDocumentAs(scope, { name, ...optionalField('path', path), format: 'docx' }, accepted, {
    async write(selected) {
      const path = extensionPattern.test(selected) ? selected : selected + extension;
      const replaceWordTarget = await app.api(
        'document.save', { ...scope, path, checkWordTarget: true }).then(readTarget);
      if (replaceWordTarget && !await confirmWordReplacement(app, replaceWordTarget.path)) return;
      return app.api('document.save', {
        ...scope, path, ...(replaceWordTarget ? { replaceWordTarget } : {}),
      }).then(readSaved);
    },
  });
}

function confirmWordReplacement(app: Workbench, path: string): Promise<boolean> {
  const english = app.language === 'en';
  const dialog = element('dialog','word-settings word-replace-file');
  const title = english ? 'Replace existing document?' : '替换同名文档？';
  dialog.setAttribute('aria-label',title);
  const target = element('p','',path);
  target.style.overflowWrap = 'anywhere';
  const cancel = button(app.tr('cancel'), () => dialog.close(), undefined, 'flat-button');
  const replace = button(english ? 'Replace' : '替换', () => dialog.close('replace'), undefined, 'primary-button');
  const footer = element('div','word-settings-footer');
  footer.append(cancel, replace);
  dialog.append(element('h2','',title),target,element('p','',english
    ? 'This file already exists. Replacing it will overwrite its contents.'
    : '文件已存在。替换后，目标文件的内容将被当前文档覆盖。'),footer);
  return new Promise(resolve => {
    dialog.onclose = () => { dialog.remove(); resolve(dialog.returnValue === 'replace') };
    document.body.append(dialog);
    dialog.showModal();
    cancel.focus();
  });
}
