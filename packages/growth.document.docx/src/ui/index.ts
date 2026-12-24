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
export const uiVersion = 1;
export { documentImages } from '@mokrew/document/ui/office-images';
export { default as stylesheet } from './controls.css.js';
export { plainWordSelection } from './word-reading-tools.js';

export { inspectBackgroundWord } from './word-file-details.js';
export type { WordFileAction } from './word-file-menu.js';
export type { WordTextUpdate } from './word-view-revisions.js';

export type { WordHistorySelection } from './word-paper-input.js';
export { rememberWordDocument } from './word-open-document.js';

export { previewWordPages } from './word-paper-renderer.js';
export type { WordPositionChange } from '@mokrew/docx-shared/positions';
export { createWordDraft } from './word-draft.js';
export { renderOfficePageImages } from './page-images.js';
export type { WordPaperChange } from './word-typing.js';
export { createWordEditor } from './word-editor.js';
export { openWordTabList } from './word-tab-list.js';
export { relativeFileLink } from './word-link-dialog.js';

export { wordTabDestination, saveWordAs } from './word-save.js';
