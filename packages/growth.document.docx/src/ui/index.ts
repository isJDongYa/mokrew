export const uiVersion = 1;
export { documentImages } from '@mokrew/document/ui/office-images';
export { default as stylesheet } from './controls.css.js';
export { missingWordFonts, wordFontReplacement, readWordTypography } from './word-typography.js';
export { plainWordSelection } from './word-reading-tools.js';
export { mapWordPoint } from '@mokrew/docx-shared/positions';

export { inspectBackgroundWord } from './word-file-details.js';
export type { WordFileAction } from './word-file-menu.js';
export { patchWordProjection } from './word/word-paragraph-update.js';

export type { WordHistorySelection } from './word-paper-input.js';
export { rememberWordDocument } from './word-open-document.js';

export { previewWordPages } from './word-paper-renderer.js';
export type { WordPositionChange } from '@mokrew/docx-shared/positions';
export { createWordDraft } from './word-draft.js';
export { wordParagraphSelection } from './word-paragraphs.js';
export { renderOfficePageImages } from './page-images.js';
export type { WordPaperChange } from './word-typing.js';
export { createWordEditor } from './word-editor.js';
export { openWordTabList } from './word-tab-list.js';
export { relativeFileLink } from './word-link-dialog.js';
