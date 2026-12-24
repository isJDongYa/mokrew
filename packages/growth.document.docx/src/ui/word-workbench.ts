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
import type { WordRibbonCommand } from './word-tools.js';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import type { WordRevisionRange } from '@mokrew/docx-shared/revision-selection';
import type { WordListRange } from './word-list-marker.js';
import type { WordCellRange, WordTableMetrics } from './word-table-selection.js';
import type { WordColorSampler } from './word-color-sample.js';
import type { bindWordPen } from './word-draw-tools.js';
import type { wordStylePane } from './word-style-pane.js';

export type WordWorkbench = OfficeView<WordRibbonCommand> & {
  selectFieldSource: OfficeView['file'];
  readWordVector?: (drawingId:string,resource:string)=>Promise<{base64:string;valid:()=>boolean}>;
  wordObjects?: {
    active: () => boolean; toggle: () => void; boxActive: () => boolean;
    toggleBox: () => void; toggleCells: () => void;
    arrangement: ReturnType<typeof import('./word-grouping.js').wordGroupSelection>['homeArrangement'];
    drawingGrid:ReturnType<typeof import('./word-drawing-grid.js').wordDrawingGrid>;
  };
  previewWordBackground?: (color?: string) => void;
  previewWordParagraphSurface?: (paragraphIds: string[], format?: Fields) => void;
  readonly wordTypography: OfficeTypography | undefined;
  previewWordFont?: (format?: Fields, paragraph?: boolean) => void;
  transparentWordPicture?: (picture:Fields)=>void;
  processWordPictures?: (task:import('./word-picture-batch.js').WordPictureTask,id:string)=>void;
  canRestoreWordOutline?: (drawingId: string) => boolean;
  wordPictureImage?: (drawingId:string)=>HTMLImageElement|null;
  previewWordWrap?: (drawingId: string, wrap?: string) => void;
  wordStyles?: ReturnType<typeof wordStylePane>;
  wordTaskPane?:(name:'properties'|'styles'|'objects')=>void;
  openWordBookmark?:(name:string)=>void;
  wordLinkLocation?:()=>{path?:string;workspace?:string};
  wordFullScreen?:()=>void;
  wordCapture?:{
    hidden:boolean;
    open:(shape:import('@mokrew/document/ui/office-capture').CaptureShape,readText:boolean)=>void;
    hide:(hidden:boolean)=>void;
  };
  wordClip?:(target:Fields)=>void;
  pickWordColor?:WordColorSampler;
  wordPen?:ReturnType<typeof bindWordPen>;
  wordSectionNavigation?:()=>void;
  wordExportPdf?:()=>void;
  wordImportPdf?:()=>void;
  wordImageText?:(mode:import('./word-image-text.js').ImageTextMode,picture?:Fields)=>void;
  compressWordCopy?:()=>void;
  wordDocumentOutput?:(anchor:HTMLElement,mode:'split'|'merge')=>void;
  wordEditArt?:(anchor:HTMLElement)=>void;
  wordNavigationPane?:(mode:'outline'|'pages'|'sections'|'bookmarks'|'find')=>void;
  wordNavigationPosition?:()=> 'left'|'right'|'hidden';
  wordDockNavigation?:(position:'left'|'right'|'hidden')=>void;
  wordSwitchTab?: (id:'mailings'|'reference'|'draw'|'review'|'layout'|'developer'|'tools')=>void;
  wordStepNote?: (type:'footnote'|'endnote',direction:-1|1)=>void;
  wordGoTo?: (anchor:HTMLElement)=>void;
  selectWordTablePart?: (scope: 'cell' | 'row' | 'column' | 'table') => void;
  holdWordColorTarget?: () => (() => void) | undefined;
};

export type WordSelection = {
  attachment?: Fields;
  webLayout?: boolean;
  paragraph?: Fields;
  picture?: Fields;
  chart?: Fields;
  diagram?: Fields;
  shape?: Fields;
  textBox?: Fields;
  textBoxes?: Fields[];
  floatingPeers?: string[];
  start?: number;
  end?: number;
  typingFormat?: Fields;
  listRange?: WordListRange;
  revisionRange?: WordRevisionRange;
  nestedTextRange?: boolean;
  backward?: boolean;
  cellRange?: WordCellRange;
  tableMetrics?: WordTableMetrics;
  table?: Fields;
  row?: Fields;
  cell?: Fields;
};
