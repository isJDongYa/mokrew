export { wordConversationAnchor, revealWordAnchor } from './word-conversation.js';
export const uiVersion = 1;
export { documentImages } from '@mokrew/document/ui/office-images';
export { default as stylesheet } from './controls.css.js';
export { missingWordFonts, wordFontReplacement, readWordTypography } from './word-typography.js';
export { wordVersionPreview } from './word-version-preview.js';
export { openWordComparison, type WordComparison } from './word-compare-dialog.js';
export { plainWordSelection } from './word-reading-tools.js';
export { mapWordPoint } from '@mokrew/docx-shared/positions';

export { openWordConformanceDialog } from './word-conformance-dialog.js';
export { openWordFileDetails } from './word-file-details.js';
export { openWordFileMenu, type WordFileAction } from './word-file-menu.js';
export { patchWordProjection } from './word/word-paragraph-update.js';

export { wordSignatureStatus } from './word-inspector.js';
export { openWordDocumentInspection } from './word-document-inspection.js';
export { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
export { preserveWordSettings } from './word-settings.js';
export { openWordDocument, rememberWordDocument, wordRecentDocuments } from './word-open-document.js';

export { previewWordPages } from './word-paper-renderer.js';
export type { WordPositionChange } from '@mokrew/docx-shared/positions';
export { createWordDraft } from './word-draft.js';
export { wordParagraphSelection } from './word-paragraphs.js';
export { renderOfficePageImages } from './page-images.js';
export type { WordPaperChange } from './word-typing.js';
export { createWordEditor } from './word-editor.js';
