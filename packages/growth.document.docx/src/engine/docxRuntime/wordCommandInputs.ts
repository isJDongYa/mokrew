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
import type { WordDocumentEditCommand, WordCommand, WordTextRunEdit, WordParagraphFormatEdit, WordTableBorderEdit,
  WordMathExpressionEdit, WordTableBordersEdit } from './wordTypes.js';
import type { WordComparisonEdit } from './wordComparison.js';
import type { WordBibliographyStyle } from './wordBibliography.js';
import type { WordPageMap } from '@mokrew/docx-shared/pagination';
import type { WordRevisionScope } from '@mokrew/docx-shared/revision-selection';
import type { OfficeChartSeriesData } from '@mokrew/document/drawing/chart-creation';
import type { OfficeWordDocumentSettings } from '@mokrew/document/opc/ooxml/index';
import type { RunProperties } from './ast/wordFormatting.js';
import type { WordMailMergeSource } from './ast/mailMerge.js';

type Position='before'|'after';
type Point={paragraphId:string;offset:number};
type Range={startOffset:number;endOffset:number;expectedLength?:number;expectedText?:string};
type TextRange=Range & {paragraphId:string;endParagraphId?:string};
type Insertion={afterParagraphId?:string};
type StyleEdit={styleId:string;name?:string;styleType?:string;basedOn?:string|null;next?:string|null;link?:string|null;
  quickFormat?:boolean|null;hidden?:boolean|null;semiHidden?:boolean|null;priority?:number|null;paragraphFormat?:WordParagraphFormatEdit;runFormat?:WordRunPatch};
type NullableRunKey = 'color'|'themeColor'|'border'|'shading'|'fitWidth'|'glyphFill'|'glyphOutline';
export type WordDirectRunPatch = Omit<RunProperties, NullableRunKey> & {
  [K in NullableRunKey]?: RunProperties[K]|null;
} & {
  styleId?:string|null; clear?:boolean; latinFontTheme?:string; eastAsiaFontTheme?:string; ligatures?:string;
};
// Named styles additionally allow clearing an inherited property with null.
export type WordRunPatch = { [K in keyof WordDirectRunPatch]?: WordDirectRunPatch[K]|null };
type InlineEdit={text?:string;runs?:readonly WordTextRunEdit[];format?:WordRunPatch;formatOnly?:boolean;split?:boolean};
type TextEdit=TextRange & InlineEdit & {paragraphFormat?:WordParagraphFormatEdit;beforeInlinePictureId?:string;styleMode?:string;keepEmptyFormat?:boolean};
type PhoneticGuide={remove?:boolean;guide?:string;language?:string;alignment?:string;fontSize?:number;raise?:number;baseFontSize?:number};
type TableTarget={tableId:string};
type TableSort={headers?:'first'|'none'|'auto';separator?:string;order?:string;dataType?:string;caseSensitive?:boolean;locale?:string;
  keys?:{column:number;order?:string;dataType?:string}[]};
type MeasuredRows={rowId:string;height:number}[];
type PositionTable={x:number;y:number;horizontal:string;vertical:string;left:number;top:number;bottom:number;right:number};
type StoryTarget={canvasId?:string;storyId?:string;partPath?:string};
type PictureTarget=StoryTarget & {drawingId:string};
export type ImageData={mimeType:'image/png'|'image/jpeg'|'image/gif';base64:string;fileName?:string;alt?:string;width?:number;height?:number;svgBase64?:string;vectorTheme?:{name:string;color:string}};
export type PictureWrap={wrapSide?:string;wrapPolygon?:{x:number;y:number}[]|null;
  wrapDistances?:Partial<Record<'left'|'top'|'bottom'|'right',number>>;effectExtent?:Partial<Record<'left'|'top'|'bottom'|'right',number>>};
type Box=Insertion & {placement?:'inline'|'floating';canvasId?:string;width?:number;height?:number;name?:string;text?:string;geometry?:string;
  fill?:string;border?:string;tailEnd?:string;flipH?:boolean;flipV?:boolean;direction?:string;
  insets?:{left:number;top:number;bottom:number;right:number};horizontalOffset?:number;verticalOffset?:number};
type DiagramEdit=Insertion & {layout:'process'|'flow'|'mind';items:{text:string;depth:number;shape:string}[]};
type SectionTarget={sectionId:string};
type WordSource={sourceAddress?:string;sourceName:string;base64:string;sourceSha256?:string};
type FieldSource=WordSource & {fieldId:string;expectedInstruction?:string};
export type WordFieldCache={paragraphId:string;ordinal:number;instruction:string;revisionDate?:string;
  stamp?:ReturnType<typeof import('./fieldCache.js').fieldSourceStamp>};
export type WordPageSlice={first?:{id:string;offset?:number};stopBefore?:{id:string;offset?:number}};
export type WordPictureStyle={
  camera?:{preset:string;latitude:number;longitude:number;revolution:number}|null;
  borderWidth?:number;borderColor?:string;effect?:string;grayscale?:boolean;threshold?:number|null;
  brightness?:number;contrast?:number;transparency?:number;reflection?:number|null;softEdge?:number;
  preserveGlow?:boolean;glowRadius?:number;glowColor?:string;preserveShadow?:boolean;
  shadowBlur?:number;shadowDistance?:number;shadowAngle?:number;rotateShadow?:boolean;
  reflectionOpacity?:number;reflectionLength?:number;
};
export type PictureCrop={left:number;right:number;top:number;bottom:number};
export type PictureGeometry={crop?:PictureCrop;pictureStyle?:WordPictureStyle;lockAspect?:boolean;
  flipH?:boolean;flipV?:boolean;cropShape?:string;rotation?:number};
export type PictureAppearance=PictureGeometry & PictureWrap & {
  horizontalRelativeFrom?:string;verticalRelativeFrom?:string;horizontalAlignment?:string;verticalAlignment?:string;
  allowOverlap?:boolean;layoutInCell?:boolean;behindText?:boolean;hidden?:boolean;
  removeDrawingExtension?:import('./ast/drawingExtensions.js').Extension;
  layerTarget?:string;layerPosition?:'above'|'below';
  pictureLink?:{href:string|null;tip?:string;history?:boolean;expectedHref?:string};
  shapeAdjustment?:{handle:number;values:Record<string,number>};
  shapePathPoint?:{path:number;step:number;point:number;x?:number;y?:number;
    connection?:{end:'start'|'end'} & ({targetId:string;index:number}|{targetId:null;index?:never})};
  shapeVisibility?:{property:import('./wordHiddenAppearance.js').Property;visible:boolean};
  shapeFill?:string;shapeOutline?:{width?:number;color?:string};shapeText?:string;
};
export type ChartOption={key:string;expected:string;value:string};
type HeadingOptions={styles?:{styleId:string;level:number}[];caption?:string;entryId?:string;styleOnly?:boolean;
  hyperlinks?:boolean;pages?:boolean;leader?:string;alignRight?:boolean};
type TocEdit=Insertion & {tableId?:string;depth?:number;manual?:boolean;contentsPage?:string;
  language?:string;before?:boolean;scope?:string;contentsOptions?:HeadingOptions;pagination?:WordPageMap;referencePagination?:WordPageMap};
type IndexEdit=Point & {identifier?:string;columns?:number;sortBy?:string;entry?:string;subentry?:string;crossReference?:string};
type CitationEdit=Point & {sourceTag?:string;sourceTags?:string[];pages?:string;sources?:{tag:string;pages?:string}[]};
type Caption={paragraphId:string;objectKind:string;objectId:string;placement:string;label:string;text:string;
  omitLabel?:boolean;omitSpace?:boolean;format?:string;restartLevel?:number};
type MergeInput={mergeColumns?:string[];mergeAliases?:string[];mappings?:Record<string,string>};
type FormPrompt={fieldId:string;entryId?:string;answer?:string};
export type WordFieldUpdate=Partial<Omit<WordCommand<'word.updateField'>,'kind'>> & {answerBookmark?:string};
export type WordFieldChange={
  paragraphId:string;ordinal:number;instruction:string;result?:string;dirty?:boolean;locked?:boolean;
  changes:WordFieldUpdate;
  indexEdits?:readonly import('./wordIndexCache.js').WordIndexPatch[];
  formState?:{type:string;key:string;value:string};
  glossaryRuns?:WordTextRunEdit[];keepResult?:boolean;remove?:boolean;
};
export type WordMergeResult={paragraphId:string;ordinal:number;instruction:string;result:string};
type FieldPlan={edits:readonly WordFieldChange[];reference?:WordFieldCache};
export type PermissionRecipients={editor?:string;group?:string};
type PageStoryTarget =
  | {action:'oddEven';sectionId?:string;story?:'header'|'footer';type?:string}
  | {action:'firstPage';sectionId:string;story?:'header'|'footer';type?:string}
  | {action:'link'|'independent'|'setText'|'editRange'|'insertPageNumber'|'deletePageNumbers'|'clearStory'|'watermark'|'decorate';
    sectionId:string;story:'header'|'footer';type:string};
export type PageStory=PageStoryTarget & {confirmedScope?:string;pageInstance?:{physical:number;viewId?:string;layoutId:string;storyId:string};scope?:string;discardDetached?:boolean;copyDefault?:boolean;picture?:ImageData;alignment?:string;runs?:WordTextRunEdit[];styleMode?:string;split?:boolean;paragraph?:number;enabled?:boolean;
  text?:string;pageText?:string;slot?:number;ruleColor?:string;paragraphFormat?:WordParagraphFormatEdit;rule?:string;
  tab?:string;field?:string;dateFormat?:string;result?:string;fixed?:boolean;fieldOffset?:number;
  startOffset?:number;endOffset?:number;expectedLength?:number;format?:WordRunPatch};
export type WordFieldProfile = { name?: string; initials?: string; address?: string };
type FieldEvaluation={fieldIds?:string[];userProfile?:WordFieldProfile;report?:boolean;locale?:string;now?:string;timeZone?:string;
  pagination?:WordPageMap;changedParagraphIds?:string[]};
type MathTarget={paragraphId:string;ordinal:number};

export type WordAdditionalInputs = {
  'document.batch': {commands: WordDocumentEditCommand[]};
  'document.removeDigitalSignatures': {confirm?:boolean};
  'word.addDropCap': {paragraphId:string;fontFamily?:string;frameParagraphId?:string} & (
    {variant:'none';lines?:number;spacing?:number} | {variant:'drop'|'margin';lines:number;spacing:number}
  );
  'word.editTextSelection': TextEdit;
  'word.splitAtSelection': TextRange & {followNextStyle?:boolean;nextParagraphStyle?:string;newParagraphId?:string;beforeInlinePictureId?:string};
  'word.joinParagraphs': {paragraphId:string;nextParagraphId:string;deleteTableIds?:string[]};
  'word.transformText': TextRange & {action:string;expected?:string;unit?:string;symbol?:string;fontSize?:number};
  'word.replaceTextAsRevision': TextRange & {text:string;expected:string};
  'word.replaceFoundRanges': {ranges:(TextRange & {expected?:string;replacementCandidate?:boolean})[];replacement:string;keepEmptyFormat?:boolean};
  'word.setPhoneticGuide': TextRange & PhoneticGuide;
  'word.setRunFormat': TextRange & {format:WordRunPatch};
  'word.setHyperlinkTarget': Point & {expectedHref?:string;href:string|null};
  'word.setParagraphColumnBreak': {paragraphId:string;edge:'before'|'after';enabled:boolean};
  'word.setEditableRange': PermissionRecipients & {remove?:boolean;id?:string;range?:PermissionRecipients & {start:Point;end:Point}};
  'word.sortParagraphs': TableSort & {startParagraphId:string;endParagraphId:string};
  'word.createStyle': Omit<StyleEdit,'styleId'> & {styleId?:string;name:string};
  'word.updateStyle': StyleEdit;
  'word.deleteStyle': StyleEdit;
  'word.updateComment': {commentId:string;text:string;author?:string;initials?:string;date?:string};
  'word.renameBookmark': {bookmarkId:string;name:string};
  'word.resolveRevisions': {resolution:'accept'|'reject';scope?:WordRevisionScope|{ids:string[]};revisionIds?:string[]};
  'word.anonymizeReviewers': {confirm:boolean};
  'word.applyComparisonEdits': {edits:WordComparisonEdit[]};
  'word.editNoteRange': Range & InlineEdit & {noteId:string;noteType:'footnote'|'endnote';paragraph:number;paragraphId?:string;attached?:(WordCommand<'word.insertBookmark'>|WordCommand<'word.insertImage'> & Point)[]};
  'word.convertFootnoteToEndnote': {noteId:string};
  'word.convertEndnoteToFootnote': {noteId:string};
  'word.editPageStory': PageStory;
  'word.setSectionLineNumbers': SectionTarget & {numbering:{start:number;countBy:number;distance?:number|null;restart:string}|null};
  'word.setSectionPageBorders': SectionTarget & {borders:{edges:Partial<Record<'top'|'left'|'bottom'|'right',Required<WordTableBorderEdit>|null>>;display:string;offsetFrom:string;zOrder:string}|null};
  'word.setSectionWatermark': {sectionId?:string} & (
    | {watermark:'remove'}
    | {watermark:'text';text:string;color:string;rotation:number;opacity:number}
    | ImageData & {watermark:'picture';fileName:string;width:number;height:number;opacity:number;washout?:boolean}
  );
  'word.setPageBackground': {color:string|null;themeColor?:string;themeTint?:string;themeShade?:string;gradient?:{angle:number;endColor:string};image?:ImageData & {tile:boolean}|null};
  'word.deleteSection': SectionTarget;
  'word.insertCoverPage': {remove?:boolean;template?:string;area?:{width:number;height:number;left:number;top:number};entryName?:string;entryId?:string;ordinal?:number};
  'word.setDocumentProtection': {protection:Required<Pick<NonNullable<OfficeWordDocumentSettings['documentProtection']>, 'edit'|'enforcement'|'formatting'>>|null;editRestrictionProof?:string;password?:string};
  'word.setDocumentTheme': {drawingOptions?:ChartOption[];removeObsoleteId?:string;colorName?:string;fontName?:string;
    colors?:Record<string,string>;fonts?:Partial<Record<'major'|'minor',Partial<Record<'latin'|'ea'|'cs',string>>>>;
    effects?:'minimal'|'soft'|'raised'};
  'word.setCoreProperty': {name?:string;remove?:boolean;value?:string};
  'word.setCustomProperty': {name:string;remove?:boolean;value?:string|number|boolean|null;valueType?:string};
  'word.insertDocumentContent': WordSource & Insertion & {destination?:string};
  'word.appendPages': WordSource & {destination?:string;pages?:number[]};
  'word.extractPages': {range:WordPageSlice};
  'word.autoFitTable': TableTarget & {mode:string;measuredColumns?:number[]};
  'word.convertTableToText': TableTarget & {separator:string};
  'word.convertTextToTable': Range & {startParagraphId:string;endParagraphId:string;separator:string};
  'word.deleteTable': TableTarget & {rowId:string;cellId:string;axis?:string};
  'word.deleteLastTableBand': TableTarget & {axis:string;rowId:string;cellId:string};
  'word.distributeTableColumns': TableTarget & {startCellId:string;endCellId:string;measuredColumns?:number[]};
  'word.distributeTableRows': TableTarget & {startRowId:string;endRowId:string;measuredRows?:MeasuredRows};
  'word.moveTable': TableTarget & Insertion & {paragraphId?:string;position?:Position;floatingPosition?:{x:number;y:number}};
  'word.positionTable': TableTarget & {position:PositionTable|null};
  'word.reshapeTable': TableTarget & {action:string;cellId:string;repeatHeader?:boolean};
  'word.resizeTable': TableTarget & {measuredColumns:number[];measuredRows:MeasuredRows;widthScale:number;heightScale:number};
  'word.resizeTableColumn': TableTarget & {column:number;delta:number;measuredColumns:number[];growTable?:boolean;edge?:string};
  'word.reorderTableBand': TableTarget & {axis:string;fromId:string;toId:string;position:Position;copy?:boolean};
  'word.setTableOuterBorders': TableTarget & {border:WordTableBorderEdit};
  'word.setTableBorderEdge': TableTarget & {border:WordTableBorderEdit;edge:string};
  'word.patchTableCellBorders': TableTarget & {cellId:string;borders:WordTableBordersEdit};
  'word.sortTableRows': TableTarget & TableSort & {column:number};
  'word.splitTable': TableTarget & {rowId:string};
  'word.pasteTable': Partial<TableTarget> & Insertion & {startCellId?:string;endCellId?:string;text:string};
  'word.editTextBoxParagraph': PictureTarget & Range & InlineEdit & {paragraphIndex:number;endParagraphIndex?:number} & PhoneticGuide;
  'word.linkTextBoxes': PictureTarget & {targetDrawingId:string;unlink?:boolean};
  'word.setTextBoxText': PictureTarget & {text:string;preset?:string;color?:string};
  'word.setTextBoxDirection': PictureTarget & {direction:string};
  'word.insertShape': Box;
  'word.insertCanvas': Box;
  'word.insertTextBox': Box;
  'word.insertWordArt': Box & {text:string;preset:string;color:string;effect?:string};
  'word.groupShapes': {drawingIds:string[]};
  'word.ungroupShapes': PictureTarget;
  'word.transformGroupMembers': PictureTarget & { parentIds?: string[]; drawingIds: string[] } & (
    { operation:'move'; deltaX:number; deltaY:number } |
    { operation:'left'|'right'|'top'|'bottom'|'center'|'middle'|'distributeX'|'distributeY'|'clockwise'|'counterclockwise' }
  );
  'word.shiftImageLayer': PictureTarget & {direction:string;peerIds?:string[]};
  'word.replaceImage': PictureTarget & ImageData & {preservePhotoSource?:boolean;crop?:PictureCrop};
  'word.moveImageAnchor': PictureTarget & Point;
  'word.insertDiagram': DiagramEdit;
  'word.editLocalDiagram': DiagramEdit & PictureTarget;
  'word.refreshDiagramDrawing': PictureTarget;
  'word.deleteDiagramNode': PictureTarget & {nodeId:string};
  'word.insertChart': Insertion & {title?:string;chartType:Parameters<typeof import('@mokrew/document/drawing/chart-creation').createOfficeChartParts>[0]['chartType'];series:OfficeChartSeriesData[]};
  'word.insertContentControl': Insertion & {title:string;value:string;showingPlaceholder?:boolean;firstControlId?:string;lastControlId?:string;
    firstParagraphId?:string;lastParagraphId?:string;multiline?:boolean;checked?:boolean;emptyPrompt?:string;
    glossaryName?:string;dateFormat?:string;choices?:string[]} & (
       {controlType:'picture'} & ImageData |
       {controlType:'text'|'rich-text'|'plain-text'|'building-block'|'checkbox'|'dropdown'|'combo-box'|'combobox'|'date'|'group'|'repeating-section'});
  'word.removeContentControl': {contentControlId:string;bindingParts?:string[]};
  'word.updateContentControlOptions': {contentControlId:string;title?:string;tag?:string;contentLocked?:boolean;controlLocked?:boolean;
    options?:{value:string;displayText:string}[];selectedValue?:string};
  'word.setContentControlBinding': {contentControlId:string;storeItemId:string;xpath:string;prefixMappings?:string};
  'word.moveMath': MathTarget & {offset:number;destination:string;expression?:WordMathExpressionEdit};
  'word.editMathSlot': MathTarget & {path:number[];expected?:string;text?:string;expression?:WordMathExpressionEdit};
  'word.writeMathLinear': MathTarget & {expected:string;text:string};
  'word.toggleMathNumber': MathTarget;
  'word.setMathFont': MathTarget & {font:string};
  'word.insertHeadingContents': TocEdit;
  'word.updateHeadingContents': TocEdit;
  'word.insertCaption': Caption;
  'word.insertCaptionReference': Point & {captionFieldId:string;referencePart?:'full'|'number'|'description'|'labelNumber';hyperlink?:boolean};
  'word.writeCaption': Omit<Caption,'paragraphId'> & {number:string;instruction:string};
  'word.writeCaptionReference': Point & {sourceParagraphId:string;descriptionStart?:number;sequenceOrdinal?:number;sequenceInstruction?:string;
    includeLabel?:boolean;bookmark?:string;result:string;hyperlink?:boolean};
  'word.writeHeadingContents': Insertion & {remove?:boolean;manual?:boolean;startParagraphId?:string;previousInstruction?:string;
    instruction?:string;reference?:WordFieldCache;sequenceEdits?:WordFieldChange[];replaceTabs?:boolean;hyperlinks?:boolean;contentsPage?:string;before?:boolean;english?:boolean;leader?:string;alignRight?:boolean;tabStop?:number;
    rows?:({text:string;level:number;page?:string} & ({referenced:true}|{referenced?:false;paragraphId:string}))[]};
  'word.insertBibliography': CitationEdit;
  'word.insertCitation': CitationEdit;
  'word.insertIndex': IndexEdit;
  'word.markIndexEntry': IndexEdit;
  'word.setBibliographyStyle': {style:WordBibliographyStyle};
  'word.updateBibliographySource': {sourceTag:string;style?:WordBibliographyStyle;property:string;authorIndex?:number;value:string};
  'word.applyBibliographyStyle': FieldPlan & {style:WordBibliographyStyle;source?:{tag:string;key:string;partPath:string;value:string;authorIndex:number};stores:string[]};
  'word.refreshFields': FieldEvaluation;
  'word.refreshLinkedField': FieldSource;
  'word.refreshDatabaseField': FieldSource;
  'word.refreshReferencedContents': WordSource & TocEdit & {fieldId?:string;resultFieldId?:string;relationshipId?:string;referencePagination:WordPageMap;expectedInstruction?:string};
  'word.fillLegacyFormField': {fieldId:string;value:string;keepResult?:boolean};
  'word.answerFieldPrompt': FormPrompt;
  'word.selectAutoTextFieldEntry': FormPrompt;
  'word.applyFieldEdits': FieldPlan;
  'word.writeDatabaseCache': Omit<WordFieldCache,'paragraphId'> & {rows:string[][]};
  'word.writeLinkedFieldCache': WordFieldCache & ({picture:ImageData;runs?:never}|{runs:WordTextRunEdit[];picture?:never});
  'word.setMailMergeSource': MergeInput & {clear?:boolean;sourceName?:string;dataBase64?:string};
  'word.setMailMergeMappings': MergeInput;
  'word.setMailMergeRecipientIncluded': {ordinal:number;include:boolean};
  'word.writeMailMergeRecipientRules': {source:Extract<WordMailMergeSource,{kind:'table'}>;excluded:readonly number[]};
  'word.flattenMailMergeFields': {edits:readonly WordMergeResult[]};
  'word.setGreetingFallback': {fieldId:string;fallback:string};
};
