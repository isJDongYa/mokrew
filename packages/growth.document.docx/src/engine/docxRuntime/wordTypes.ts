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
import { type resolveTableDesign } from '@mokrew/docx-shared/table-designs';
import { type selectedChartRelationship } from './wordChartDrawing.js';
import type { RunProperties } from './ast/wordFormatting.js';
import type {
  OfficeAltChunkSourceElement, OoxmlDraftEntries, OoxmlXmlAttribute,
  OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlParent,
} from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import type { WordAdditionalInputs, PictureGeometry, PictureAppearance, ChartOption } from './wordCommandInputs.js';
type WordAttachmentImage = {
  fileName: string;
  mimeType: 'image/png' | 'image/jpeg' | 'image/gif';
  base64: string;
};

export type WordFileInsertion = {
  fileName: string;
  previewImage: WordAttachmentImage;
  afterParagraphId?: string;
  drawAspect?: 'content' | 'icon';
} & ({ base64: string; linkPath?: undefined } | { linkPath: string; base64?: undefined });

export type WordFileReplacement = Pick<WordFileInsertion, 'fileName' | 'base64'> & {
  drawingId: string;
  previewImage?: WordAttachmentImage;
};

export type WordEmbeddedPreview = { drawingId: string; previewImage: WordAttachmentImage };

export type NumberingLevel = import('@mokrew/docx-shared/clipboard-paste').ClipboardList['definition'] & {
  styleId?: string;
};

export type WordListRequest = {
  action:'set'|'level'|'continue'|'restart'; startParagraphId:string; endParagraphId?:string;
  scope?:'selected'|'entire'|'following'; listType?:'bullet'|'number'|'none'; levels?:readonly NumberingLevel[];
  paragraphLevels?:readonly number[];targetLevel?:number;delta?:number;start?:number;
};
export type WordNumberingChange = {
  paragraphId:string;nodeId:string;numberingId?:string;level:number;styleId?:string;continuation?:number;
};
export type WordListInstance = {
  listType?:'bullet'|'number';levels?:readonly NumberingLevel[];source?:string;starts?:Record<number,number>;level?:number;start?:number;
};
type WordListPlan = {edits:readonly WordNumberingChange[];create?:WordListInstance;continuations:readonly WordListInstance[]};

// Commands implemented by the individual editors carry editor-specific fields.
type WordEditorInputs = WordAdditionalInputs & {
  'word.insertHardBreak': {paragraphId:string;offset:number;breakType:'page'|'column'|'blank';count?:number};
  'word.deleteHardBreak': {paragraphId:string;ordinal:number;breakType:'page'|'column'};
  'word.moveChapter': {sourceHeadingId:string;targetHeadingId:string;position:'before'|'after';endBeforeId?:string;insertBeforeId?:string};
  'word.insertBookmark': {name:string;startParagraphId:string;startOffset:number;endParagraphId:string;endOffset:number;bookmarkId?:string};
  'word.deleteBookmark': {bookmarkId:string};
  'word.editList':WordListRequest;
  'word.applyListEdits':WordListPlan;
  'word.insertFileAttachment': WordFileInsertion;
  'word.replaceFileAttachment': WordFileReplacement;
  'word.setEmbeddedObjectPreview': WordEmbeddedPreview;
  'word.insertDiagramNode': {drawingId:string;nodeId?: string; position?: 'child' | 'before' | 'after'; text: string};
  'word.changeDiagramLevel': {drawingId:string;nodeId:string} & (
    { direction:'promote'|'demote'|'earlier'|'later' } |
    { direction:'move'; parentId:string; index?:number }
  );
};

type WordExtensionCommand = {
  [K in keyof WordEditorInputs]: {readonly kind:K} & WordEditorInputs[K]
}[keyof WordEditorInputs];

export type WordTableOptions = {
    firstParagraphId?: string;
    tableSizing?: 'fixed' | 'contents' | 'window';
    columnWidth?: number;
    design?: Parameters<typeof resolveTableDesign>[2];
    contentTemplate?: Parameters<typeof resolveTableDesign>[3];
    rowHeight?: number;
    indent?: number;
};

export type WordDocumentEditCommand = (WordExtensionCommand | WordCoreCommand) & {
  readonly revisionDate?: string;
  readonly revisionAuthor?: string;
};

type WordCommandByKind = {[C in WordDocumentEditCommand as C['kind']]: C};
export type WordCommand<K extends keyof WordCommandByKind> = WordCommandByKind[K];

type WordCoreCommand =
  | Readonly<{
      readonly kind: 'word.setParagraph';
      adjacentInsertionId?:string; materializeDirect?:boolean;
      readonly paragraphId: string;
      readonly runs: readonly WordTextRunEdit[];
      readonly paragraphFormat?: WordParagraphFormatEdit;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.setParagraphFormat';
      defaultTabStop?:number;materializeDirect?:boolean;
      readonly paragraphId: string;
      readonly paragraphFormat: WordParagraphFormatEdit;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.setParagraphs';
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
      readonly paragraphs: readonly Readonly<{
        readonly paragraphId: string;
        readonly runs: readonly WordTextRunEdit[];
        readonly paragraphFormat?: WordParagraphFormatEdit;
      }>[];
    }>
  | Readonly<{
      readonly kind: 'word.pasteParagraphs';
      fragment:import('@mokrew/docx-shared/clipboard-paste').Fragment;
      readonly paragraphId:string;
      readonly startOffset:number;
      readonly endOffset:number;
      readonly target?:{storyId?:string;tableId?:string;rowId?:string;cellId?:string;kind?:string};
      readonly expectedText?:string;
      readonly styleMode?:'source'|'destination';
      readonly paragraphs?:never;
    }>
  | Readonly<{
      readonly kind:'word.pasteParagraphs';
      readonly fragment?:never;
      readonly paragraphId: string;
      readonly removeParagraphIds?: readonly string[];
      readonly beforeRuns: readonly WordTextRunEdit[];
      readonly paragraphs: readonly Readonly<{
        readonly runs: readonly WordTextRunEdit[];
        readonly paragraphFormat?: WordParagraphFormatEdit;
      }>[];
      readonly afterRuns: readonly WordTextRunEdit[];
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.insertParagraph';
      readonly paragraphId?:string;
      readonly position?:'before'|'after';
      readonly afterParagraphId?: string;
      readonly text: string;
      readonly styleId?: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteParagraph';
      readonly paragraphId: string;
    }>
  | Readonly<{
      readonly kind: 'word.moveText';
      copy?:boolean;newParagraphIds?:string[];
      readonly startParagraphId: string;
      readonly startOffset: number;
      readonly endParagraphId: string;
      readonly endOffset: number;
      readonly targetParagraphId: string;
      readonly targetOffset: number;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.moveParagraphs';
      readonly paragraphIds: readonly string[];
      readonly targetParagraphId: string;
      readonly position: 'before' | 'after';
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<WordTableOptions & {
      readonly kind: 'word.insertTable';
      position?:'before'|'after';
      readonly afterParagraphId?: string;
      readonly rows: number;
      readonly columns: number;
    }>
  | Readonly<{
      readonly kind: 'word.setTableProperties';
      readonly tableId: string;
      readonly properties: WordTablePropertiesEdit;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.setTableRowProperties';
      readonly tableId: string;
      readonly rowId: string;
      readonly properties: WordTableRowPropertiesEdit;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.setTableCellProperties';
      readonly tableId: string;
      readonly cellId: string;
      readonly properties: WordTableCellPropertiesEdit;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.insertTableRow';
      readonly tableId: string;
      readonly referenceRowId: string;
      readonly position: 'before' | 'after';
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteTableRow';
      readonly tableId: string;
      readonly rowId: string;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.insertTableColumn';
      cellId?:string;
      readonly tableId: string;
      readonly referenceCellId: string;
      readonly gridOffset: number;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteTableColumn';
      referenceCellId?:string;
      readonly tableId: string;
      readonly cellId: string;
      readonly revisionAuthor?: string;
      readonly revisionDate?: string;
    }>
  | Readonly<{
      readonly kind: 'word.mergeTableCells';
      readonly cellIds?:readonly string[];
      readonly tableId: string;
      readonly startCellId: string;
      readonly endCellId: string;
    }>
  | Readonly<{
      readonly kind: 'word.splitTableCell';
      readonly rows?: number;
      readonly columns?: number;
      readonly columnRatio?: number;
      readonly tableId: string;
      readonly cellId: string;
    }>
  | Readonly<{
      readonly kind: 'word.insertPageBreak';
      position?:'before'|'after';tableId?:string;
      readonly afterParagraphId?: string;
    }>
  | Readonly<{
      readonly kind: 'word.insertSectionBreak';
      readonly afterParagraphId?: string;
      readonly paragraphId?: string;
      readonly offset?:number;
      readonly blankOrientation?: 'portrait'|'landscape';
      readonly atDocumentEnd?:boolean;
      readonly sectionStart: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage';
    }>
  | Readonly<{
      readonly kind: 'word.deleteSectionBreak';
      readonly sectionId: string;
    }>
  | Readonly<{
      readonly kind: 'word.setHeaderFooter';
      readonly sectionId: string;
      readonly story: 'header' | 'footer';
      readonly type: 'default' | 'first' | 'even';
      readonly text: string;
      readonly pageNumber?: 'page' | 'pageOfPages';
      readonly alignment?: 'left' | 'center' | 'right';
    }>
  | Readonly<{
      readonly kind: 'word.deleteHeaderFooter';
      readonly sectionId: string;
      readonly story: 'header' | 'footer';
      readonly type: 'default' | 'first' | 'even';
    }>
  | Readonly<{
      readonly kind: 'word.insertNote';
      noteId?:string;brackets?:boolean;customMark?:string;
      readonly noteType: 'footnote' | 'endnote';
      readonly paragraphId: string;
      readonly offset: number;
      readonly text: string;
    }>
  | Readonly<{
      readonly kind: 'word.updateNote';
      readonly noteType: 'footnote' | 'endnote';
      readonly noteId: string;
      readonly moveTo?: { paragraphId: string; offset: number };
      readonly fromParagraphId?: string;
      readonly text?: string;
    }>
  | Readonly<{
      readonly kind: 'word.updateNoteSpecialStory';
      readonly noteType: 'footnote' | 'endnote';
      readonly storyKind: 'separator' | 'continuation-separator' | 'continuation-notice';
      readonly text: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteNote';
      readonly noteType: 'footnote' | 'endnote';
      readonly noteId: string;
    }>
  | Readonly<{
      readonly kind: 'word.splitParagraph';
      newParagraphId?:string;
      readonly paragraphId: string;
      readonly beforeRuns: readonly WordTextRunEdit[];
      readonly afterRuns: readonly WordTextRunEdit[];
      readonly paragraphFormat?: WordParagraphFormatEdit;
    }>
  | Readonly<{
      readonly kind: 'word.mergeParagraph';
      readonly firstParagraphId: string;
      readonly secondParagraphId: string;
      readonly runs: readonly WordTextRunEdit[];
    }>
  | Readonly<PictureGeometry & {
      readonly kind: 'word.insertImage';
      readonly placement?:'inline'|'floating'; readonly horizontalOffset?:number; readonly verticalOffset?:number;
      paragraphId?:string;offset?:number;svgBase64?:string;vectorTheme?:{name:string;color:string};
      readonly afterParagraphId?: string;
      readonly base64: string;
      readonly mimeType: 'image/png' | 'image/jpeg' | 'image/gif';
      readonly fileName?: string;
      readonly alt?: string;
      readonly width?: number;
      readonly height?: number;
    }>
  | Readonly<PictureAppearance & {
      readonly kind: 'word.setImageProperties';
      storyId?:string;partPath?:string;
      readonly drawingId: string;
      readonly alt?: string;
      readonly width?: number;
      readonly height?: number;
      readonly placement?: 'inline' | 'floating';
      readonly wrap?: 'none' | 'square' | 'tight' | 'through' | 'top-bottom';
      readonly horizontalOffset?: number;
      readonly verticalOffset?: number;
      readonly rotation?: number;
    }>
  | Readonly<{
      readonly kind: 'word.insertInk';
      placement?:string;
      readonly afterParagraphId?: string;
      readonly name?: string;
      readonly alt?: string;
      readonly width?: number;
      readonly height?: number;
      readonly brush: WordInkBrushEdit;
      readonly traces: readonly WordInkTraceEdit[];
    }>
  | Readonly<{ kind: 'word.updateInk'; drawingId: string } & (
      | { removeRecognition: import('./wordInkRecognition.js').Recognition; traceId?:undefined; points?:undefined; brush?:undefined; traces?:undefined }
      | { traceId: string; points: WordInkPointEdit[]; removeRecognition?:undefined; brush?:undefined; traces?:undefined }
      | { brush: WordInkBrushEdit; traces: readonly WordInkTraceEdit[]; traceId?:undefined; points?:undefined; removeRecognition?:undefined }
    )>
  | Readonly<{
      readonly kind: 'word.updateChart';
      readonly [selectedChartRelationship]?: string;
      chartType?:string;repairAxisIds?:boolean;formatOptions?:ChartOption[];drawingOptions?:ChartOption[];
      userShape?:import('./wordChartDrawing.js').Change;
      removeExtension?:{key:string;signature:string};
      restoreFilter?:{kind:'point';key:string;signature:string}|{plotIndex:number;index:number;kind:'series'|'categories'|'title'};
      plotSpacing?:{plotIndex:number;gapWidth?:number;gapDepth?:number;overlap?:number};axisLabelOffset?:{axisId:string;percent:number};
      embeddedSeries?:Omit<WordChartSeriesEdit,'values'> & {
        values?: readonly (number|null)[]; valueFormula?:string;
        categoryLevel?:{levelIndex:number; pointIndex:number; expected:string; value:string};
      };
      readonly drawingId: string;
      readonly title?: string;
      readonly legend?: Readonly<{
        readonly position?: 'bottom' | 'left' | 'right' | 'top' | 'top-right';
        readonly overlay?: boolean;
      }>;
      readonly plotVisibleOnly?: boolean;
      readonly displayBlanksAs?: 'gap' | 'span' | 'zero';
      readonly series?: readonly WordChartSeriesEdit[];
    }>
  | Readonly<{
      readonly kind: 'word.updateDiagram';
      definition?:{part:string;options:ChartOption[]};
      readonly drawingId: string;
      readonly nodes: readonly Readonly<{
        readonly id: string;
        readonly text: string;
      }>[];
    }>
  | Readonly<PictureAppearance & {
      readonly kind: 'word.updateDrawing';
      readonly drawingId: string;
      readonly name?: string;
      readonly text?: string;
      readonly width?: number;
      readonly height?: number;
      readonly placement?: 'inline' | 'floating';
      readonly wrap?: 'none' | 'square' | 'tight' | 'through' | 'top-bottom';
      readonly horizontalOffset?: number;
      readonly verticalOffset?: number;
      readonly rotation?: number;
      readonly zIndex?: number;
      readonly fillColor?: string;
      readonly strokeColor?: string;
      readonly strokeWidth?: number;
      readonly flipHorizontal?: boolean;
      readonly flipVertical?: boolean;
      readonly verticalTextAlignment?: 'bottom' | 'middle' | 'top';
      readonly textDirection?: 'horizontal' | 'vertical' | 'vertical-270' | 'stacked';
      readonly textInsets?: Readonly<{
        readonly left: number;
        readonly top: number;
        readonly right: number;
        readonly bottom: number;
      }>;
      readonly programId?: string;
      readonly objectType?: 'embed' | 'link';
      readonly linkTarget?: string;
      readonly drawAspect?: 'content' | 'icon';
      readonly objectFile?: Readonly<{
        readonly base64: string;
        readonly mimeType: string;
        readonly fileName: string;
      }>;
      readonly previewImage?: Readonly<{
        readonly base64: string;
        readonly mimeType: 'image/png' | 'image/jpeg' | 'image/gif';
        readonly fileName: string;
      }>;
    }>
  | Readonly<{
      readonly kind: 'word.deleteDrawing';
      storyId?:string;partPath?:string;
      readonly drawingId: string;
    }>
  | Readonly<{
      readonly kind: 'word.materializeAltChunk';
      partPath?:string;materialized?:WordAltChunkMaterializedBlock[];
      readonly altChunkId: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteAltChunk';
      readonly altChunkId: string;
    }>
  | Readonly<{
      readonly kind: 'word.updateContentControl';
      range?:{text?:string;startOffset:number;endOffset:number;formatOnly?:boolean;runs?:WordTextRunEdit[];
        newParagraphId?:string;styleMode?:string;format?:import('./wordCommandInputs.js').WordRunPatch;paragraph?:number};
      emptyPrompt?:string;newPlaceholder?:string;
      readonly contentControlId: string;
      readonly value?: string;
      readonly checked?: boolean;
    }>
  | Readonly<{
      readonly kind: 'word.insertRepeatingSectionItem';
      copy?:boolean;
      readonly contentControlId: string;
      readonly itemIndex: number;
      readonly position: 'before' | 'after';
    }>
  | Readonly<{
      readonly kind: 'word.deleteRepeatingSectionItem';
      readonly contentControlId: string;
      readonly itemIndex: number;
    }>
  | Readonly<{
      readonly kind: 'word.insertField';
      readonly marker?:boolean;
      readonly paragraphId: string;
      readonly offset: number;
      readonly representation: 'simple' | 'complex';
      readonly instruction: string;
      readonly result: string;
      readonly locked?: boolean;
      readonly dirty?: boolean;
    }>
  | Readonly<{
      readonly kind: 'word.updateField';
      keepResult?:boolean;
      readonly fieldId: string;
      readonly instruction?: string;
      readonly result?: string;
      readonly locked?: boolean;
      readonly dirty?: boolean;
    }>
  | Readonly<{
      readonly kind: 'word.deleteField';
      keepResult?:boolean;
      readonly fieldId: string;
    }>
  | Readonly<{
      readonly kind: 'word.insertSymbol';
      readonly paragraphId: string;
      readonly offset: number;
      readonly codePoint: number;
      readonly fontFamily?: string;
    }>
  | Readonly<{
      readonly kind: 'word.updateSymbol';
      readonly paragraphId: string;
      readonly offset: number;
      readonly codePoint: number;
      readonly fontFamily?: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteSymbol';
      readonly paragraphId: string;
      readonly offset: number;
    }>
  | Readonly<{
      readonly kind: 'word.insertMath';
      readonly paragraphId: string;
      readonly offset: number;
      readonly expression: WordMathExpressionEdit;
    }>
  | Readonly<{
      readonly kind: 'word.updateMath';
      readonly mathId: string;
      readonly expression: WordMathExpressionEdit;
    }>
  | Readonly<{
      readonly kind: 'word.deleteMath';
      readonly mathId: string;
    }>
  | Readonly<{
      readonly kind: 'word.resolveRevision';
      readonly revisionId: string;
      readonly resolution: 'accept' | 'reject';
    }>
  | Readonly<{
      readonly kind: 'word.setTrackChanges';
      readonly enabled: boolean;
    }>
  | Readonly<{
      readonly kind: 'word.addComment';
      readonly startParagraphId: string;
      readonly startOffset: number;
      readonly endParagraphId: string;
      readonly endOffset: number;
      readonly text: string;
      readonly author: string;
      readonly initials?: string;
      readonly date?: string;
    }>
  | Readonly<{
      readonly kind: 'word.deleteComment';
      readonly commentId: string;
    }>
  | Readonly<{
      readonly kind: 'word.replyComment';
      readonly commentId: string;
      readonly text: string;
      readonly author: string;
      readonly initials?: string;
      readonly date?: string;
    }>
  | Readonly<{
      readonly kind: 'word.setCommentResolved';
      readonly commentId: string;
      readonly resolved: boolean;
    }>
  | Readonly<{
      readonly kind: 'word.createCommentTask';
      readonly commentId: string;
      readonly title?: string;
      readonly assignees?: readonly WordCommentTaskUserEdit[];
      readonly startDate?: string;
      readonly dueDate?: string;
      readonly priority?: number;
      readonly actor: WordCommentTaskUserEdit;
      readonly time?: string;
    }>
  | Readonly<{
      readonly kind: 'word.updateCommentTask';
      readonly taskId: string;
      readonly title?: string;
      readonly assignees?: readonly WordCommentTaskUserEdit[];
      readonly startDate?: string | null;
      readonly dueDate?: string | null;
      readonly percentComplete?: number;
      readonly priority?: number;
      readonly deleted?: boolean;
      readonly actor: WordCommentTaskUserEdit;
      readonly time?: string;
    }>
  | Readonly<{
      readonly kind: 'word.undoCommentTaskEvent';
      readonly taskId: string;
      readonly eventId: string;
      readonly actor: WordCommentTaskUserEdit;
      readonly time?: string;
    }>
  | Readonly<{
      readonly kind: 'word.replaceText';
      readonly search: string;
      readonly replacement: string;
      readonly all?: boolean;
      readonly matchCase?: boolean;
      readonly wholeWord?: boolean;
    }>
  | Readonly<{
      readonly kind: 'word.setLastRenderedPageBreaks';
      readonly breaks: readonly Readonly<{
        readonly paragraphId: string;
        readonly offset: number;
      }>[];
    }>
  | Readonly<{
      readonly kind: 'word.setSectionLayout';
      mirrorMargins?:boolean;gutterAtTop?:boolean;bordersDoNotSurroundHeader?:boolean;
      bordersDoNotSurroundFooter?:boolean;alignBordersAndEdges?:boolean;textDirection?:string;
      noteNumbering?:{noteType:'footnote'|'endnote';position:string;format:string;start:number;restart:string};
      pageNumberStart?:number|null;pageNumberFormat?:string|null;pageChapterStyle?:number|null;
      pageChapterSeparator?:string|null;verticalAlignment?:string|null;
      grid?:import('./ast/wordFormatting.js').WordPageLayout['grid']|null;
      readonly sectionId?: string;
      readonly orientation?: 'portrait' | 'landscape';
      readonly pageWidth?: number;
      readonly pageHeight?: number;
      readonly margins?: Readonly<{
        readonly top?: number;
        readonly right?: number;
        readonly bottom?: number;
        readonly left?: number;
      }>;
      readonly gutter?: number;
      readonly headerDistance?: number;
      readonly footerDistance?: number;
      readonly columns?: Readonly<{
        readonly count: number;
        readonly spacing: number;
        readonly separator: boolean;
        readonly items?:{width:number;spacing?:number}[];
      }>;
      readonly sectionStart?: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage';
    }>;

export interface WordTextRunEdit extends RunProperties {
  readonly format?: import('./wordCommandInputs.js').WordRunPatch;
  readonly text: string;
  readonly lastRenderedPageBreak?: true;
  readonly dynamicBlock?: Readonly<{
    readonly kind: 'day-short' | 'day-long' | 'month-short' | 'month-long'
      | 'year-short' | 'year-long' | 'page-number';
  }>;
  readonly hyphen?: Readonly<{ readonly kind: 'non-breaking' | 'optional' }>;
  readonly positionalTab?: Readonly<{
    readonly alignment: 'left' | 'center' | 'right';
    readonly relativeTo: 'margin' | 'indent';
    readonly leader: 'none' | 'dot' | 'hyphen' | 'underscore' | 'middleDot';
  }>;
  readonly ruby?: Readonly<{
    readonly alignment: 'center' | 'distributeLetter' | 'distributeSpace' | 'left' | 'right' | 'rightVertical';
    readonly fontSize: number;
    readonly raise: number;
    readonly baseFontSize: number;
    readonly language: string;
    readonly dirty?: boolean;
    readonly annotationRuns: readonly WordTextRunEdit[];
    readonly baseRuns: readonly WordTextRunEdit[];
  }>;
  readonly noteReference?: Readonly<{
    readonly noteType: 'footnote' | 'endnote';
    readonly noteId: string;
  }>;
  readonly storyReferenceMark?: Readonly<{
    readonly kind: 'annotation' | 'footnote' | 'endnote';
  }>;
  readonly noteSeparatorMark?: Readonly<{
    readonly kind: 'separator' | 'continuation-separator';
  }>;
  readonly break?: Readonly<{
    readonly kind: 'line' | 'page' | 'column';
    readonly source: 'br' | 'cr';
    readonly clear?: 'none' | 'left' | 'right' | 'all';
  }>;
  readonly ligatures?: string;
  readonly symbol?: Readonly<{
    readonly extended?: boolean;
    readonly codePoint: number;
    readonly fontFamily?: string;
  }>;
  readonly styleId?: string;
  readonly math?: WordMathAstExpressionEdit;
  readonly href?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly fontFamily?: string;
  readonly fontSize?: number;
  readonly rightToLeft?: boolean;
  readonly complexScript?: boolean;
  readonly eastAsianLayout?: Readonly<{
    readonly id?: number;
    readonly combine?: boolean;
    readonly combineBrackets?: 'none' | 'round' | 'square' | 'angle' | 'curly';
    readonly vertical?: boolean;
    readonly verticalCompress?: boolean;
  }>;
  readonly color?: string;
  linkTip?: string;
  linkHistory?: boolean;
  highAnsiFont?: string;
  asciiFont?: string;
}

export interface WordMathAstExpressionEdit {
  readonly display: 'inline' | 'block';
  readonly ast: WordMathAstElementEdit;
}

export interface WordMathAstElementEdit {
  readonly kind: 'element';
  readonly name: string;
  readonly namespaceUri: string;
  readonly attributes: readonly Readonly<{
    readonly name: string;
    readonly namespaceUri: string;
    readonly value: string;
  }>[];
  readonly children: readonly WordMathAstNodeEdit[];
}

export type WordMathAstNodeEdit = WordMathAstElementEdit | WordMathAstTextEdit;

export interface WordMathAstTextEdit {
  readonly kind: 'text';
  readonly text: string;
}

export interface WordParagraphFormatEdit {
  readonly keepNext?: boolean;
  readonly styleId?: string | null;
  readonly alignment?: 'left' | 'center' | 'right' | 'justify' | 'distribute' | 'start' | 'end' | null;
  readonly lineSpacing?: number | null;
  readonly lineRule?: 'auto' | 'exact' | 'atLeast' | null;
  readonly spaceBefore?: number | null;
  readonly spaceAfter?: number | null;
  readonly leftIndent?: number | null;
  readonly rightIndent?: number | null;
  readonly firstLineIndent?: number | null;
  readonly hangingIndent?: number | null;
  readonly keepWithNext?: boolean | null;
  readonly keepLines?: boolean | null;
  readonly widowControl?: boolean | null;
  readonly pageBreakBefore?: boolean | null;
  readonly bidi?: boolean | null;
  readonly textDirection?: 'lr' | 'lrTb' | 'lrTbV' | 'lrV' | 'rl' | 'rlV' | 'tb' | 'tbLrV' | 'tbRl' | 'tbRlV' | 'tbV' | 'btLr' | null;
  readonly kinsoku?: boolean | null;
  readonly wordWrap?: boolean | null;
  readonly overflowPunctuation?: boolean | null;
  readonly topLinePunctuation?: boolean | null;
  readonly autoSpaceEastAsianLatin?: boolean | null;
  readonly autoSpaceEastAsianNumber?: boolean | null;
  readonly snapToGrid?: boolean | null;
  readonly adjustRightIndent?: boolean | null;
  readonly tabStops?: readonly WordTabStopEdit[] | null;
  readonly listType?: 'none' | 'bullet' | 'number';
  readonly numberingLevel?: number;
  readonly listDefinition?: WordListDefinitionEdit;
  outlineLevel?: number;
  contextualSpacing?: boolean;
  spaceBeforeAuto?: boolean | null;
  spaceBeforeLines?: number;
  spaceAfterAuto?: boolean | null;
  spaceAfterLines?: number;
  startIndent?: number | null;
  endIndent?: number | null;
  leftChars?: number;
  rightChars?: number;
  startChars?: number;
  endChars?: number;
  firstLineChars?: number;
  hangingChars?: number;
  textAlignment?: string;
  suppressLineNumbers?: boolean;
  suppressAutoHyphens?: boolean;
  borders?: Partial<Record<'top'|'left'|'bottom'|'right'|'between'|'bar',WordTableBorderEdit|null>> | null;
  shading?: WordShadingEdit;
}

export interface WordTabStopEdit {
  readonly position: number;
  readonly alignment: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear' | 'start' | 'end' | 'num';
  readonly leader?: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
}

export type WordListDefinitionEdit =
  | Readonly<{
      readonly kind: 'bullet' | 'number';
      readonly numberFormat?: string;
      readonly customNumberFormat?: string;
      readonly levelText?: string;
      readonly start?: number;
      readonly restartAfterLevel?: number | null;
    }>
  | Readonly<{
      readonly kind: 'picture';
      readonly levelText?: string;
      readonly picture: Readonly<{
        readonly base64: string;
        readonly mimeType: 'image/png' | 'image/jpeg' | 'image/gif';
        readonly fileName?: string;
        readonly width?: number;
        readonly height?: number;
      }>;
    }>;

export interface WordTablePropertiesEdit {
  readonly styleId?: string | null;
  readonly width?: WordTableWidthEdit | null;
  readonly alignment?: 'left' | 'center' | 'right' | null;
  readonly layout?: 'autofit' | 'fixed' | null;
  readonly indent?: number | null;
  readonly cellSpacing?: number | null;
  readonly shading?: WordShadingEdit | null;
  readonly borders?: WordTableBordersEdit | null;
  look?: Record<'firstRow'|'lastRow'|'firstColumn'|'lastColumn'|'horizontalBanding'|'verticalBanding',boolean>;
  caption?: string;
  description?: string;
  cellMargins?: WordTableCellMarginsEdit;
}

export interface WordTableWidthEdit {
  readonly type: 'auto' | 'points' | 'percent';
  readonly value?: number;
}

export interface WordShadingEdit {
  readonly pattern?: string;
  readonly color?: string;
  readonly fill?: string;
  themeFill?: string;
  themeFillTint?: string;
  themeFillShade?: string;
}

export interface WordTableBordersEdit {
  readonly top?: WordTableBorderEdit;
  readonly right?: WordTableBorderEdit;
  readonly bottom?: WordTableBorderEdit;
  readonly left?: WordTableBorderEdit;
  readonly insideHorizontal?: WordTableBorderEdit;
  readonly insideVertical?: WordTableBorderEdit;
  readonly diagonalDown?: WordTableBorderEdit;
  readonly diagonalUp?: WordTableBorderEdit;
}

export interface WordTableBorderEdit {
  readonly style: string;
  readonly color?: string;
  readonly size?: number;
  readonly space?: number;
}

export interface WordTableRowPropertiesEdit {
  readonly height?: number | null;
  readonly heightRule?: 'auto' | 'at-least' | 'exact' | null;
  readonly repeatHeader?: boolean | null;
  readonly cantSplit?: boolean | null;
}

export interface WordTableCellPropertiesEdit {
  readonly width?: WordTableWidthEdit | null;
  readonly verticalAlign?: 'top' | 'center' | 'bottom' | null;
  readonly textDirection?: string | null;
  readonly shading?: WordShadingEdit | null;
  readonly borders?: WordTableBordersEdit | null;
  readonly margins?: WordTableCellMarginsEdit | null;
  fitText?: boolean;
}

export interface WordTableCellMarginsEdit {
  readonly top?: number;
  readonly right?: number;
  readonly bottom?: number;
  readonly left?: number;
}

export interface WordInkBrushEdit {
  readonly color: string;
  readonly width: number;
  readonly height: number;
  readonly tip: 'ellipse' | 'rectangle';
}

export interface WordInkTraceEdit {
  readonly id?: string;
  readonly contextRef?: string;
  readonly brushRef?: string;
  readonly points: readonly WordInkPointEdit[];
  brush?: WordInkBrushEdit;
}

export interface WordInkPointEdit {
  readonly x: number;
  readonly y: number;
  readonly pressure?: number;
  readonly time?: number;
}

export interface WordChartSeriesEdit {
  readonly plotIndex: number;
  readonly seriesIndex: number;
  readonly name?: string;
  readonly categories?: readonly string[];
  readonly values?: readonly number[];
  readonly xValues?: readonly number[];
  readonly yValues?: readonly number[];
  readonly bubbleSizes?: readonly number[];
}

export type WordMathExpressionEdit =
  | Readonly<{ kind: 'fence'; open: string; close: string; items: readonly (string | WordMathExpressionEdit)[] }>
  | Readonly<{ kind: 'sequence'; items: readonly (string | WordMathExpressionEdit)[] }>
  | Readonly<{ kind: 'unicodeMath'; text: string }>
  | Readonly<{ readonly kind: 'text'; readonly text: string }>
  | Readonly<{ readonly kind: 'fraction'; readonly style?: 'small' | 'lin' | 'skw' | 'noBar' | 'bar'; readonly numerator: string | WordMathExpressionEdit; readonly denominator: string | WordMathExpressionEdit }>
  | Readonly<{ readonly kind: 'radical'; readonly radicand: string | WordMathExpressionEdit; readonly degree?: string }>
  | Readonly<{ readonly kind: 'superscript'; readonly base: string | WordMathExpressionEdit; readonly superscript: string | WordMathExpressionEdit }>
  | Readonly<{ readonly kind: 'subscript'; readonly base: string | WordMathExpressionEdit; readonly subscript: string | WordMathExpressionEdit }>
  | Readonly<{ readonly kind: 'matrix'; readonly rows: readonly (readonly string[])[] }>
  | Readonly<{
      readonly kind: 'nary';
      readonly placement?: 'stack'|'side';
      readonly operator: 'sum' | 'product' | 'integral' | '∑'|'∏'|'∐'|'∫'|'∬'|'∭'|'∮'|'∯'|'∰'|'⋃'|'⋂'|'⋁'|'⋀'|'⨁'|'⨂';
      readonly operand: string | WordMathExpressionEdit;
      readonly lower?: string;
      readonly upper?: string;
    }>
  | Readonly<{
      readonly kind: 'delimiter';
      readonly expression: string;
      readonly open: '(' | '[' | '{' | '|' | '‖';
      readonly close: ')' | ']' | '}' | '|' | '‖';
    }>
  | Readonly<{
      readonly kind: 'accent';
      readonly position?: 'bottom'|'top';
      readonly base: string | WordMathExpressionEdit;
      readonly accent: 'hat' | 'bar' | 'tilde' | 'dot' | 'doubleDot' | 'vector' | 'tripleDot' | 'arrow' | 'breve' | 'check' | 'acute' | 'grave' | 'left' | 'both';
    }>
  | Readonly<{ readonly kind: 'function'; readonly name: string | WordMathExpressionEdit; readonly argument: string | WordMathExpressionEdit }>
  | Readonly<{
      readonly kind: 'limit';
      readonly position: 'lower' | 'upper';
      readonly expression: string | WordMathExpressionEdit;
      readonly limit: string | WordMathExpressionEdit;
    }>
  | Readonly<{
      readonly kind: 'group';
      readonly position: 'top' | 'bottom';
      readonly character: 'brace' | 'parenthesis';
      readonly expression: string | WordMathExpressionEdit;
    }>
  | Readonly<{
      readonly kind: 'subsup';
      readonly base: string | WordMathExpressionEdit;
      readonly subscript: string | WordMathExpressionEdit;
      readonly superscript: string | WordMathExpressionEdit;
    }>
  | Readonly<{
      readonly kind: 'presubsup';
      readonly base: string | WordMathExpressionEdit;
      readonly preSubscript: string;
      readonly preSuperscript: string;
    }>
  | Readonly<{
      readonly kind: 'phantom';
      readonly expression: string;
      readonly show: boolean;
      readonly transparent: boolean;
      readonly zeroWidth: boolean;
      readonly zeroAscent: boolean;
      readonly zeroDescent: boolean;
    }>
  | Readonly<{ readonly kind: 'equationArray'; readonly rows: readonly string[] }>
  | Readonly<{ readonly kind: 'box'; readonly style: 'plain' | 'bordered'; readonly expression: string | WordMathExpressionEdit }>;

export interface WordCommentTaskUserEdit {
  readonly userId: string;
  readonly userName: string;
  readonly userProvider: string;
}

export type TextBoxWarning = {
    reason: 'text-box-alternates-preserved';
    id: string;
    selected: number | 'fallback';
    preserved: readonly (number | 'fallback')[];
};

export type WordDonor = {
  archive:ReturnType<typeof import('@mokrew/document/opc/opc/package').readOoxmlArchive>;
  ast:WordSessionSnapshot;
  key:string;
};
export interface WordPartChanges extends OoxmlPartDrafts {
  readonly tableSettings?: WordSessionSnapshot['word']['settings'];
  report(warning: TextBoxWarning): void;
  readonly documentPart: string;
  readonly numberingPart?: string;
  readonly stylePart?: string;
  readonly sourcePackage: WordSessionSnapshot['container'];
  readonly importCache: Map<string, WordDonor>;
  inspect(path: string): OoxmlXmlDocument;
  peek(path: string): OoxmlXmlDocument | undefined;
  delete(path: string): boolean;
  fork(source: string, target: string): void;
  definitionPart(role: 'numbering' | 'styles', conventional: string): string | undefined;
  boundControlIds(): string[];
  createWorkbook(path:string,series:readonly import('@mokrew/document/drawing/chart-creation').OfficeChartSeriesData[],strict:boolean):void;
  workbook(path:string):{
    sheet:ReturnType<typeof import('@mokrew/document/drawing/chart-creation').stagedOfficeChartWorksheet>;
    pending:Record<string,number|string>;
    update(changes:readonly import('./ast/chartWorkbook.js').ChartCell[]):void;
  } | undefined;
}

// Review projections edit a detached XML tree without staging package changes.
export type WordAstView = Omit<WordAstContext,'partChanges'> & {partChanges?:WordPartChanges};

export interface WordAstContext {
  partChanges: WordPartChanges;
  removedComments?: Map<string, {start:number; end:number; reference:number}>;
  removedBookmarks?: Map<string, {start:number; end:number}>;
  readonly entries: OoxmlDraftEntries;
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
  readonly body: OoxmlXmlElement;
  readonly wordNamespace: string;
  readonly wordPrefix: string;
  listNumberingIds?: Readonly<{ bullet: string; number: string }>;
}

export type WordAltChunkMaterializedBlock = WordAltChunkMaterializedParagraph | WordAltChunkMaterializedTable;

export interface WordAltChunkMaterializedParagraph {
  readonly type: 'paragraph';
  readonly runs: readonly WordAltChunkMaterializedRun[];
  readonly styleId?: string;
  readonly listType?: 'bullet' | 'number';
}

export interface WordAltChunkMaterializedRun {
  readonly text: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly href?: string;
}

export interface WordAltChunkMaterializedTable {
  readonly type: 'table';
  readonly rows: readonly (readonly (readonly WordAltChunkMaterializedRun[])[])[];
}

export interface WordAltChunkTarget {
  readonly element: OoxmlXmlElement;
  readonly parent: OoxmlXmlParent;
  readonly relationshipId: string;
  readonly partPath: string;
  shared?: boolean;
}

export interface OpenWordContentControl {
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
  readonly sdt: OoxmlXmlElement;
  readonly write: () => void;
  partPath?: string;
  changed?: boolean;
}

export interface CommentsExtendedPart {
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
}

export interface CommentsIdsPart {
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
}

export interface DocumentTasksPart {
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
}

export type WordFieldTarget =
  | (import('./wordFieldNodes.js').SimpleField & {paragraph:OoxmlXmlElement})
  | (import('./wordFieldNodes.js').ComplexField & {paragraph:OoxmlXmlElement; instructionTexts:OoxmlXmlElement[]});

export interface WordMoveRange {
  readonly kind: 'moveFrom' | 'moveTo';
  readonly name: string;
  readonly rangeId: string;
  readonly parent: OoxmlXmlParent;
  readonly start: OoxmlXmlElement;
  readonly end: OoxmlXmlElement;
  readonly revisionIds: readonly string[];
  endParent?: OoxmlXmlParent;
  members: {id:string;node:OoxmlXmlElement}[];
  startIndex: number;
  endIndex: number;
}

export interface WordSettingsPart {
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
}

export interface WordNotesPart {
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
}

export interface WordInkTarget {
  readonly contentPart: OoxmlXmlElement;
  readonly placement: OoxmlXmlElement;
  readonly relationshipId: string;
  readonly partPath: string;
}

export interface WordLegacyDrawingTarget {
  readonly shape: OoxmlXmlElement;
  readonly object?: OoxmlXmlElement;
}

export type StableStructureKind = 'table' | 'row' | 'cell';

export interface WordCustomXmlStore {
  readonly partPath: string;
  readonly propertiesPartPath?: string;
  readonly storeItemId?: string;
  readonly schemaUris: readonly string[];
  readonly rootName: string;
  readonly rootNamespaceUri: string;
  readonly document: OoxmlXmlDocument;
}

export interface WordCustomXmlStoreSummary {
  readonly partPath: string;
  readonly propertiesPartPath?: string;
  readonly storeItemId?: string;
  readonly schemaUris: readonly string[];
  readonly rootName: string;
  readonly rootNamespaceUri: string;
}

export interface ResolvedWordCustomXmlBinding {
  readonly store: WordCustomXmlStore;
  readonly selections: readonly WordCustomXmlSelection[];
}

export type WordCustomXmlSelection =
  | Readonly<{ kind: 'element'; element: OoxmlXmlElement }>
  | Readonly<{ kind: 'attribute'; element: OoxmlXmlElement; attribute: OoxmlXmlAttribute }>;

export interface XPathStep {
  readonly descendant: boolean;
  readonly test: string;
  readonly predicates: readonly string[];
}

export interface ParsedWordAltChunkSource {
  readonly contentType: string;
  readonly sourceKind: WordAltChunkSourceKind;
  readonly sourceAst: OfficeAltChunkSourceElement;
  readonly text: string;
  readonly materializable: boolean;
  readonly materialized: readonly WordAltChunkMaterializedBlock[];
  recovery?: { state: 'source-retained'; detail: string };
}

export type WordAltChunkSourceKind = 'html' | 'xhtml' | 'text' | 'rtf' | 'wordprocessingml' | 'mht' | 'binary';

export interface HtmlNode {
  readonly nodeName: string;
  readonly tagName?: string;
  readonly namespaceURI?: string;
  readonly attrs?: readonly Readonly<{ name: string; value: string; namespace?: string }> [];
  readonly childNodes?: readonly HtmlNode[];
  readonly value?: string;
}

export interface InlineFormat {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly href?: string;
}

export type StableWordNodeKind = 'table' | 'row' | 'cell';

export type WordSessionSnapshot = ReturnType<typeof import('./ast/documentAst.js').createDocxDocumentAst>;
