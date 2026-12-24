import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordRunPatch } from '../engine/docxRuntime/wordCommandInputs.js';

export type WordRibbonCommand = WordDocumentEditCommand
  | (WordCommand<'word.editTextSelection'> & {placeCaretAfter:number})
  | {kind:'word.insertLineBreak'; paragraphId:string; offset:number}
  | {kind:'word.setTypingFormat'; paragraphId:string; offset:number; format:WordRunPatch};

export type WordTools = OfficeTools<WordRibbonCommand>;
