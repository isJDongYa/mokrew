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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordRunPatch } from '../engine/docxRuntime/wordCommandInputs.js';

export type WordRibbonCommand = WordDocumentEditCommand
  | (WordCommand<'word.editTextSelection'> & {placeCaretAfter:number})
  | {kind:'word.insertLineBreak'; paragraphId:string; offset:number}
  | {kind:'word.setTypingFormat'; paragraphId:string; offset:number; format:WordRunPatch};

export type WordTools = OfficeTools<WordRibbonCommand>;
